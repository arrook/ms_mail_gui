# 图标来源

- 图标集：Lucide（https://lucide.dev）
- 软件包：lucide-static v1.81.0
- 许可：ISC，全文见 `LICENSE-lucide.txt`
- 源地址：`https://cdn.jsdelivr.net/npm/lucide-static@1.81.0/icons/<name>.svg`

## 文件映射

| 输出 | Lucide 源文件 | 颜色 | 尺寸 |
| --- | --- | --- | --- |
| refresh.png | refresh-cw.svg | #ffffff | 18 |
| search.png | search.svg | #2563eb | 18 |
| search-muted.png | search.svg | #6b7280 | 18 |
| copy.png | copy.svg | #2563eb | 18 |
| code.png | file-code.svg | #2563eb | 18 |
| mail.png | mail.svg | #2563eb | 18 |
| up.png | chevron-up.svg | #6b7280 | 18 |
| down.png | chevron-down.svg | #6b7280 | 18 |
| close.png | x.svg | #6b7280 | 18 |
| app.png | mail.svg（蓝底圆角自绘） | #2563eb / #ffffff | 128 |
| app.icns | 同上，macOS 打包用 | — | 多尺寸 |
| app.ico | 同上，Windows 打包用 | — | 16–256 |

## 生成方式（仅构建期）

1. 将 SVG 中的 `currentColor` 替换为表中颜色，并把 `width/height` 改成较高的渲染尺寸，
   `viewBox` 外扩 1px（`-1 -1 26 26`）留出边距；
2. 用 Chrome 无头渲染（保留透明背景）：
   `--headless=new --default-background-color=00000000 --window-size=N,N --screenshot=...`
   （macOS `qlmanage` 会输出不透明白底，不使用）；
3. 用 `sips -z <目标尺寸>` 缩放；`.icns` 由 `iconutil` 生成，`.ico` 为多尺寸 PNG 条目。

运行时只读取 PNG，不依赖 Chrome / sips / iconutil。
