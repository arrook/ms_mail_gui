# Microsoft 邮箱客户端（Tkinter）

基于 Microsoft Graph 的轻量桌面取信 / 看信工具。界面为左右两栏：左侧账户列表，右侧内容页（凭证、邮件列表、详情）；本地缓存优先展示，正文 / 链接 / HTML 均可复制。

## 界面展示

![Microsoft 邮箱客户端主界面](assets/illustration/main.view.png)

## 目录结构

```
ms_mail_gui/
├─ mail_gui.py                 程序主体（单文件）
├─ MSMailClient.spec           PyInstaller 跨平台打包配置（唯一配置来源）
├─ requirements.txt            运行依赖
├─ README.md
├─ .github/workflows/
│  ├─ ci.yml                   持续集成：语法检查 + 打包冒烟
│  └─ release.yml              自动打包 + 发布 Release
└─ assets/
   ├─ icons/                   Lucide 图标（PNG）与许可
   └─ illustration/
      └─ main.view.png         README 界面展示图
```

## 运行

```bash
# 在仓库根目录
.venv/bin/python mail_gui.py
```

依赖：Python 3.10+、tkinter（标准库组件）、`requirements.txt` 中的包。

## 本地数据

```
~/.ms_mail_gui/
├─ accounts.json               账户列表（v2：邮箱 / 密码 / 备注 / 颜色 / 来源）
├─ settings.json               当前账户 + 偏好设置
└─ cache/<id>-<folder>.json    每个账户 / 文件夹的邮件列表与详情缓存
```

- 账户 ID 创建后固定不变；`refresh_token` 轮换只更新令牌，不迁移缓存。
- 首次拉取成功后自动创建账户；启动时读取本地缓存，切换账户时先展示缓存并自动拉取邮件；切换文件夹时先读缓存。邮件列表 / 详情之间以及账户栏 / 内容页之间均可拖动分割线调整宽度。
- 账户文件按 0600 权限保存；密码按需求保存明文，请自行限制对本机账户目录的访问。

## 批量导入

菜单「文件 → 导入账户…」（⌘I / Ctrl+I）支持选择一个或多个 `*.txt`，每行：

```
email----password----client_id----refresh_token
```

- 少于 4 段 / 邮箱格式错误 / Client ID 非 UUID / 密码或令牌为空的记录会跳过，并在结束时汇总。
- 超过 4 段时只取前 4 段；同一文件内 `client_id + refresh_token` 重复的记录只处理一次。
- 默认「合并更新」：按邮箱（忽略大小写）或 `client_id + refresh_token` 匹配已有账户，保留自定义名称、备注和颜色，更新令牌 / 密码；可在设置中改为「跳过已存在账户」。
- 邮箱大小写默认保留大写写法；导入账户的默认名称使用邮箱。
- 除菜单外，也可把一个或多个 `*.txt` 账户文件直接**拖入程序窗口任意位置**导入，效果与菜单导入一致；非 `.txt` 项会被忽略（缺少拖拽组件时功能自动隐藏，不影响其他功能）。

## 功能

- 账户：左侧列表选中即切换；支持按 ID / 名称 / 邮箱 / Client ID / Refresh Token 搜索（空格分词，全部命中）。
- 账户悬浮：显示名称、邮箱、来源、备注、颜色、ID、Client ID 与创建 / 更新时间（不显示令牌和密码）。
- 账户管理：右键重命名 / 备注 / 7 色标记 / 复制信息 / 复制邮箱地址 / 删除选中；支持拖拽范围、Ctrl、Shift 多选，批量删除会同时清理缓存。
- 凭证：Client ID + Refresh Token（默认掩码，可在主界面或「偏好设置」中切换显示，状态会持久化）；首次拉取成功后自动保存账户。
- 列表：全部邮件 / 收件箱 / 垃圾邮件 / 已删除 / 已发送；每页数量可选 1 / 2 / 5 / 10 / 20 / 50 / 100，默认 5，可在「偏好设置」中调整并持久化。
- 分页：滚动到底自动加载下一页，另有「加载更多」兜底。
- 缓存：列表与详情落盘；启动与切换文件夹时直接展示历史，切换账户后自动联网更新，也可点击「拉取邮件」手动刷新。
- 详情：主题、发件人、收件人、抄送、时间、文件夹、Message-ID；正文三页（正文 / 链接 / HTML 源码）。
- 名称联动：详情请求成功后，用收件人地址补全账户邮箱；默认只替换默认名，不覆盖自定义名称，可在设置中关闭。
- 全部文本可复制：右键菜单、按钮、快捷键均可。

## 快捷键

| 操作 | macOS | Windows |
| --- | --- | --- |
| 刷新列表 | ⌘R | Ctrl+R |
| 导入账户 | ⌘I | Ctrl+I |
| 偏好设置 | ⌘, | Ctrl+, |
| 当前标签页查找 | ⌘F | Ctrl+F |
| 下一个 / 上一个匹配 | ⌘G / ⇧⌘G | Ctrl+G / Shift+Ctrl+G |
| 聚焦列表筛选 | ⌘L | Ctrl+L |
| 关闭查找栏 | Esc | Esc |

## 图标

图标来自 [Lucide](https://lucide.dev)（ISC 许可），版本与映射见 `assets/icons/SOURCES.md`。
