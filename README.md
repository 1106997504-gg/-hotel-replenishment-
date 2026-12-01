# 酒店补货助手

手机优先的补货单页应用。按物料查看需要补货的房间，一次点按完成；支持异常、备注、离线缓存和多设备实时同步。

## 导入格式

第一次打开时上传 Excel 工作簿。页面会读取 `房间明细` 工作表，并按表头定位以下列：

- 必填：`房号`、`物品名称`、`单位`、`补货数量`
- 可选：`数量依据`、`上报时间`

批次日期的读取顺序是：`补货清单!F5`、`补货清单!A1`、文件名中的日期，最后使用当前日期。

## 启用多设备同步

1. 在 [Supabase](https://supabase.com/) 创建一个免费项目。
2. 打开项目的 SQL Editor，完整执行 `supabase/schema.sql`。
3. 在 Authentication 中创建一个酒店共享账号，并完成邮箱确认。所有协同手机登录同一账号。
4. 在 Project Settings > API 中复制 Project URL 和 anon public key。
5. 把两项值填入 `js/config.js`，这样所有手机打开同一网址时无需重复配置。
6. 也可以在页面内进入“批次” > “配置云端同步”临时填写。建议正式发布前写进 `js/config.js`。
7. 第一台设备导入 Excel。其他设备登录同一账号后会自动取得云端最新批次，不需要重复上传文件。

上线到 GitHub Pages 后，所有设备打开同一个网址并登录同一账号，勾选、异常和备注会通过 Supabase Realtime 实时同步。

不要把 `service_role` key 放进页面。浏览器只能使用 anon public key，数据访问由 `schema.sql` 中的行级安全策略限制为已登录用户。
建议在 Authentication 设置中关闭公开注册，仅由项目管理员创建酒店共享账号。

## 本地运行

```bash
npm install --ignore-scripts
npm run serve
```

浏览器访问 `http://localhost:4173`。

## 发布到 GitHub Pages

仓库根目录就是发布目录，无构建步骤。在 GitHub 仓库的 Settings > Pages 中选择从主分支根目录发布即可。由于页面包含 Service Worker，正式安装与离线功能需要使用 HTTPS；GitHub Pages 会自动提供 HTTPS。

## 数据与同步规则

- 待同步操作保存在浏览器 IndexedDB，恢复网络后会按操作顺序补传。
- 状态冲突采用更新时间较新的记录；服务器函数会拒绝覆盖更新时间的旧操作。
- 云端只保存房号、物料、补货状态、异常类型、备注、操作人和设备标识。
- PWA 首次加载后可离线打开和继续操作；多设备实时同步需要网络。
