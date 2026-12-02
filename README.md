# Microsoft 邮箱客户端（Tkinter）

[![CI](https://github.com/arrook/ms_mail_gui/actions/workflows/ci.yml/badge.svg)](https://github.com/arrook/ms_mail_gui/actions/workflows/ci.yml)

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

依赖：Python 3.10+（开发环境 3.11）、tkinter（标准库组件）、`requirements.txt` 中的包。

## 本地数据

```
~/.ms_mail_gui/
├─ accounts.json               账户列表（v2：邮箱 / 密码 / 备注 / 颜色 / 来源）
├─ settings.json               当前账户 + 偏好设置
└─ cache/<id>-<folder>.json    每个账户 / 文件夹的邮件列表与详情缓存
```

- 账户 ID = `md5(首次创建时的 client_id + refresh_token)`（小写 32 位），创建后固定不变；`refresh_token` 轮换只更新令牌，不迁移缓存。
- 首次拉取成功后自动创建账户；启动时读取本地缓存，切换账户时先展示缓存并自动拉取邮件；切换文件夹时先读缓存。邮件列表 / 详情之间以及账户栏 / 内容页之间均可拖动分割线调整宽度。
- 测试版启动时会删除旧版 `.ms_mail_gui.json` / `.outlook_mail_gui.json`，不做迁移。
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
- 除菜单外，也可把一个或多个 `*.txt` 账户文件直接**拖入程序窗口任意位置**导入，效果与菜单导入一致；非 `.txt` 项会被忽略（拖拽依赖 `tkinterdnd2`，缺少时功能自动隐藏，不影响其他功能）。

## 功能

- 账户：左侧列表选中即切换；支持按 ID / 名称 / 邮箱 / Client ID / Refresh Token 搜索（空格分词，全部命中）。
- 账户悬浮：显示名称、邮箱、来源、备注、颜色、ID、Client ID 与创建 / 更新时间（不显示令牌和密码）。
- 账户管理：右键重命名 / 备注 / 7 色标记 / 复制信息 / 复制邮箱地址 / 删除选中；支持拖拽范围、Ctrl、Shift 多选，批量删除会同时清理缓存。
- 凭证：Client ID + Refresh Token（默认掩码，可在主界面或「偏好设置」中切换显示，状态会持久化）；首次拉取成功后自动保存账户。
- 列表：全部邮件 / 收件箱 / 垃圾邮件 / 已删除 / 已发送；每页数量可选 1 / 2 / 5 / 10 / 20 / 50 / 100，默认 5，可在「偏好设置」中调整并持久化。
- 分页：Graph 无 page 参数，映射为 `$skip=(page-1)*page_size` + `$top=page_size`；滚动到底自动加载下一页，另有「加载更多」兜底。
- 缓存：列表与详情落盘；启动与切换文件夹时直接展示历史，切换账户后自动联网更新，也可点击「拉取邮件」手动刷新。
- 详情：主题、发件人、收件人、抄送、时间、文件夹、Message-ID；正文三页（正文 / 链接 / HTML 源码）。
- 名称联动：详情请求成功后，用 `toRecipients[0].address` 补全账户邮箱；默认只替换默认名，不覆盖自定义名称，可在设置中关闭。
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

## 打包（PyInstaller）

所有平台使用同一份 spec，图标与 `.app` 外壳由 spec 内部按平台决定：

```bash
pyinstaller --noconfirm --clean MSMailClient.spec

# macOS：保留可执行权限和资源分叉
ditto -c -k --sequesterRsrc --keepParent \
  dist/MSMailClient.app dist/MSMailClient-macOS-arm64.zip

# Windows：压缩整个目录
Compress-Archive -Path dist\MSMailClient -DestinationPath MSMailClient-Windows-x64.zip
```

- `MSMailClient.spec` 已纳入版本控制，是**唯一打包配置来源**；`pyinstaller xxx.spec` 时命令行上的 `--add-data` / `--icon` / `--name` / `--collect-all` 等选项会被忽略，改配置请直接改 spec。
- spec 用 `sys.platform` 选择 `app.ico` / `app.icns`，`BUNDLE`（`.app` 外壳）只在 macOS 生成，因此 Windows / Linux 可直接复用同一文件。
- `curl_cffi` 内含 libcurl 二进制，spec 内已 `collect_all('curl_cffi')` 整体收集。
- `tkinterdnd2` 内含各平台 tkdnd 原生库，spec 内已 `collect_all('tkinterdnd2')` 整体收集。
- 图标目录随包携带，代码通过 `sys._MEIPASS` 解析路径。

## CI / CD（GitHub Actions）

| 工作流 | 触发 | 作用 |
| --- | --- | --- |
| `.github/workflows/ci.yml` | push 到 `main`、PR、手动 | 语法检查 → 图标校验 → macOS / Windows 打包冒烟测试，产物留存 7 天 |
| `.github/workflows/release.yml` | 推送 `v*` 标签、手动 | 构建 3 个平台包并发布 Release |

CI 只在文档变更时跳过（`paths-ignore: **.md`）；同一分支的新提交会取消上一次未完成的运行。

### 发布产物

| 产物 | Runner | 说明 |
| --- | --- | --- |
| `MSMailClient-macOS-arm64.zip` | `macos-15` | Apple Silicon |
| `MSMailClient-macOS-x86_64.zip` | `macos-15-intel` | Intel Mac |
| `MSMailClient-Windows-x64.zip` | `windows-latest` | 解压后运行 `MSMailClient\MSMailClient.exe` |

### 发版流程

```bash
# 1. 提交改动
git add -A && git commit -m "feat: ..."
git push

# 2. 打标签并推送（标签名即 Release 名）
git tag -a v1.1 -m "v1.1"
git push origin v1.1
```

推送标签后 Actions 会自动：语法检查 → `pyinstaller MSMailClient.spec` → `lipo` 校验架构 → 压缩 → 汇总到同一个 Release（自动生成变更说明）。

手动触发：仓库 **Actions → Build & Release → Run workflow**，填入 `v1.1`。

### 固定下载地址

Release 资产名固定，可直接用于 README 或更新检查：

```
https://github.com/arrook/ms_mail_gui/releases/latest/download/MSMailClient-macOS-arm64.zip
https://github.com/arrook/ms_mail_gui/releases/latest/download/MSMailClient-macOS-x86_64.zip
https://github.com/arrook/ms_mail_gui/releases/latest/download/MSMailClient-Windows-x64.zip
```

### 注意事项

- `.spec` 与 `build/`、`dist/` 区分清楚：spec 是可编辑的构建配置（已提交），后两者是纯产物（已忽略）。
- 构建未做代码签名 / 公证：macOS 首次打开需右键「打开」，或执行 `xattr -dr com.apple.quarantine /Applications/MSMailClient.app`；Windows 会出现 SmartScreen 提示。需要正式分发时再补 Apple Developer ID 与 Authenticode 证书，并把 `codesign_identity` / `entitlements_file` 写进 spec。
- 私有仓库的 macOS runner 按 10 倍分钟计费；公开仓库免费。若想节省额度，可把 `ci.yml` 的 `build` 任务限制为只在 `main` 推送时运行。
- 想加 Linux 包：在 `ci.yml` / `release.yml` 的矩阵里加 `ubuntu-latest`，先 `sudo apt-get install -y python3-tk`，产物为 `dist/MSMailClient/` 目录。
- 若 runner 标签变更（如 `macos-15-intel` 退役），只需改矩阵里的 `runner` 字段。

## 图标

图标来自 [Lucide](https://lucide.dev)（ISC 许可），版本与映射见 `assets/icons/SOURCES.md`。
