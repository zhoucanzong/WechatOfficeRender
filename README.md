# WechatOfficeRender

在 Mac 上把 DOCX 渲染为逐页 PNG、离线 HTML 预览和文字坐标。项目随包提供 **XFile 7179** 运行组件。把完整项目目录复制到兼容的 Mac，保留 `runtime/macos/xfile/`，即可从命令行读取本地 DOCX，无需指定微信安装路径或登录微信。

## 快速开始

准备 Python 3.10+ 和与 Mac 架构匹配的 Node.js，并确保终端能找到 `python3` 和 `node`。在项目根目录运行：

```sh
python3 render.py xfile demo/probe.docx output
open output/index.html
```

示例文档有两页。每次运行请指定一个新的输出目录。

| 输出文件 | 用途 |
| --- | --- |
| `index.html` | 在浏览器中连续查看各页 |
| `page-1.png`、`page-2.png` 等 | 保存每页的渲染结果 |
| `layout.json` | 读取页面尺寸、图像尺寸、UTF-16 文字单元和选择框坐标 |

页面宽高以 pt 表示。默认每 pt 输出 1.5 个像素。需要更高分辨率时可以调整缩放比例：

```sh
python3 render.py xfile "我的文档.docx" output-2x --scale 2
```

## 在另一台 Mac 上运行

复制整个项目目录，在目标 Mac 上运行上面的双页示例。五个原生组件均位于 `runtime/macos/xfile/`，程序优先从该目录加载。Python 和 Node.js 由目标机器提供。组件来源、版本和 SHA-256 见 [ORIGIN.json](runtime/macos/xfile/ORIGIN.json)。

已在 Apple Silicon Mac 和 Node.js 26 上验证：将交付包解压到新路径，使用空的用户目录启动后，双页示例渲染成功，五个组件均从解压目录加载。组件同时包含 arm64 和 x86_64 架构。Intel Mac 和另一台从未安装微信的 Mac 尚待实机验证。

## 渲染结果验证

在同一台 Mac 上，用微信 4.1.5 安装目录中的 XFile 7179 和项目随包组件分别打开同一批文档。两边均从空缓存开始，使用相同的缩放参数。以下比较针对引擎导出的页面和文字布局，聊天窗口的显示缩放不在测量范围内。

| 文档集 | 对照结果 |
| --- | --- |
| 14 份现有文档，包括简历、表格、乐谱和公文 | 42 张逐页 PNG、14 份布局 JSON 全部逐字节一致。[逐例结果](validation/holdout-14.csv) |
| 18 份合成文档，包括浮动图片、跨页表头、混合纸张、公式和脚注 | 共 25 页。在 `--scale 1.25` 和默认的 `1.5` 下，每一页的 PNG 和每一份布局 JSON 均逐字节一致。 |

可打开 [双页示例预览](demo/xfile/index.html)，或下载项目后浏览 [18 份特殊版式对照](validation/odd-docx/index.html)。对照页并排展示 XFile 和项目自带的 Python 排版实现，点击样例即可打开对应 DOCX。

## 其他渲染模式

| 模式 | 输入 | 输出与适用场景 |
| --- | --- | --- |
| `xfile` | DOCX | 使用随包原生组件生成 PNG 和文字选择框。需要匹配本版本 Mac 微信的页面效果时使用。 |
| `flow` | DOCX | 仅用 Python 标准库排版，输出 SVG 和字符位置。适合研究段落和表格布局；复杂分节、浮动对象和字体回退仍有偏差。 |
| `replay` | XFile 7179 页面缓存 | 根据缓存中的绘制记录生成 SVG，并导出逐字绘制位置。可以与 `flow` 的坐标逐页对照。 |

```sh
python3 render.py xfile demo/probe.docx output-native --keep-cache
python3 render.py replay output-native/cache/*/*.index output-replay --source-docx demo/probe.docx
python3 render.py flow demo/probe.docx output-flow
python3 compare.py output-replay/layout.json output-flow/layout.json
python3 -m unittest discover -s tests -v
```

`compare.py` 按页对齐字符序列，统计横纵坐标偏差均在 1 pt 内的字符数。重复字符可能产生多种对齐方式，图片和图形可通过页面预览核对。
