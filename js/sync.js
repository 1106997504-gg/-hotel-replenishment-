import { listQueuedOperations, removeQueuedOperation } from "./storage.js";

export class CloudSync {
  constructor() {
    this.client = null;
    this.config = null;
    this.channel = null;
    this.subscribedBatchKey = null;
    this.handlers = {};
    this.flushing = false;
  }

  configure(config, handlers = {}) {
    this.disconnect();
    this.config = config;
    this.handlers = handlers;

    if (!config?.url || !config?.anonKey) {
      this.client = null;
      return false;
    }

    this.client = supabase.createClient(config.url, config.anonKey, {
      auth: {
        persistSession: true,
        autoRefreshToken: true,
        detectSessionInUrl: true,
      },
      realtime: {
        params: { eventsPerSecond: 10 },
      },
    });
    return true;
  }

  isConfigured() {
    return Boolean(this.client);
  }

  async getSession() {
    if (!this.client) return null;
    const { data, error } = await this.client.auth.getSession();
    if (error) throw error;
    return data.session;
  }

  onAuthStateChange(callback) {
    if (!this.client) return () => {};
    const { data } = this.client.auth.onAuthStateChange((_event, session) => {
      callback(session);
    });
    return () => data.subscription.unsubscribe();
  }

  async signIn(email, password) {
    if (!this.client) throw new Error("尚未配置云端连接。");
    const { data, error } = await this.client.auth.signInWithPassword({
      email: email.trim(),
      password,
    });
    if (error) throw error;
    return data;
  }

  async signOut() {
    if (!this.client) return;
    this.disconnect();
    const { error } = await this.client.auth.signOut();
    if (error) throw error;
  }

  async uploadBatch(batch) {
    if (!this.client) throw new Error("云端未连接。");
    const payload = {
      batch_key: batch.id,
      batch_date: batch.batchDate,
      source_name: batch.sourceName,
      tasks: batch.tasks,
      updated_at: new Date().toISOString(),
    };
    const { data, error } = await this.client
      .from("replenishment_batches")
      .upsert(payload, { onConflict: "batch_key" })
      .select("id")
      .single();
    if (error) throw error;
    return data.id;
  }

  async fetchBatch(batchKey) {
    if (!this.client) throw new Error("云端未连接。");
    const { data, error } = await this.client
      .from("replenishment_batches")
      .select("id,batch_key,batch_date,source_name,tasks")
      .eq("batch_key", batchKey)
      .maybeSingle();
    if (error) throw error;
    return data;
  }

  async listBatches(limit = 20) {
    if (!this.client) throw new Error("云端未连接。");
    const { data, error } = await this.client
      .from("replenishment_batches")
      .select("id,batch_key,batch_date,source_name,tasks,created_at,updated_at")
      .order("batch_date", { ascending: false })
      .order("updated_at", { ascending: false })
      .limit(limit);
    if (error) throw error;
    return data ?? [];
  }

  async fetchStates(batchId) {
    if (!this.client) throw new Error("云端未连接。");
    const { data, error } = await this.client
      .from("replenishment_task_states")
      .select("batch_id,task_key,status,exception_type,note,updated_at,updated_by,device_id")
      .eq("batch_id", batchId);
    if (error) throw error;
    return data ?? [];
  }

  async uploadTask(batch, state) {
    if (!this.client) throw new Error("云端未连接。");
    if (!batch.cloudId) {
      batch.cloudId = await this.uploadBatch(batch);
    }

    const { error } = await this.client.rpc("apply_replenishment_task_state", {
      p_batch_id: batch.cloudId,
      p_task_key: state.key,
      p_status: state.status,
      p_exception_type: state.exceptionType || null,
      p_note: state.note || "",
      p_updated_at: state.updatedAt,
      p_updated_by: state.updatedBy || "未命名设备",
      p_device_id: state.deviceId || null,
    });
    if (error) throw error;
    return batch.cloudId;
  }

  async subscribeToBatch(batch, onStateChange, onStatusChange) {
    if (!this.client) return;
    if (!batch.cloudId) batch.cloudId = await this.uploadBatch(batch);
    if (this.subscribedBatchKey === batch.id && this.channel) return;

    this.disconnect();
    this.subscribedBatchKey = batch.id;
    this.channel = this.client
      .channel(`replenishment-${batch.id}`)
      .on(
        "postgres_changes",
        {
          event: "*",
          schema: "public",
          table: "replenishment_task_states",
          filter: `batch_id=eq.${batch.cloudId}`,
        },
        (payload) => {
          const row = payload.new;
          if (!row?.task_key) return;
          onStateChange?.({
            key: row.task_key,
            status: row.status,
            exceptionType: row.exception_type || "",
            note: row.note || "",
            updatedAt: row.updated_at,
            updatedBy: row.updated_by || "",
            deviceId: row.device_id || "",
          });
          onStatusChange?.("online");
        },
      )
      .subscribe((status, error) => {
        if (status === "SUBSCRIBED") {
          onStatusChange?.("online");
        } else if (["CHANNEL_ERROR", "TIMED_OUT", "CLOSED"].includes(status)) {
          onStatusChange?.(error ? "error" : "offline");
        }
      });
  }

  disconnect() {
    if (this.channel && this.client) {
      this.client.removeChannel(this.channel);
    }
    this.channel = null;
    this.subscribedBatchKey = null;
  }

  async flushOutbox(onProgress) {
    if (!this.client || this.flushing || !navigator.onLine) return 0;
    const operations = await listQueuedOperations();
    if (!operations.length) return 0;

    this.flushing = true;
    let completed = 0;
    try {
      for (const operation of operations) {
        if (operation.type === "upsert_batch") {
          await this.uploadBatch(operation.batch);
        } else if (operation.type === "upsert_task") {
          const remoteBatch = await this.fetchBatch(operation.batchKey);
          if (!remoteBatch) {
            throw new Error("待同步批次尚未上传。");
          }
          const fakeBatch = {
            ...operation.batch,
            cloudId: remoteBatch.id,
          };
          await this.uploadTask(fakeBatch, operation.state);
        }
        await removeQueuedOperation(operation.id);
        completed += 1;
        onProgress?.(completed, operations.length);
      }
    } finally {
      this.flushing = false;
    }
    return completed;
  }
}

export function mapRemoteStates(rows) {
  return Object.fromEntries(
    rows.map((row) => [
      row.task_key,
      {
        key: row.task_key,
        status: row.status,
        exceptionType: row.exception_type || "",
        note: row.note || "",
        updatedAt: row.updated_at,
        updatedBy: row.updated_by || "",
        deviceId: row.device_id || "",
      },
    ]),
  );
}
