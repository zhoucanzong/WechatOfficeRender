# WechatOfficeRender

WechatOfficeRender 是一个独立的 DOCX 排版项目，目标是复现微信文档预览中的分页、换行、图片和文本框位置。`flow` 用 Python 标准库直接解析 OOXML，输出逐页 SVG、离线 HTML 预览和字符坐标。项目由社区独立维护。

## 快速开始

使用 Python 3.10 或更新版本，在项目根目录运行：

```sh
python3 render.py flow validation/odd-docx/docx/foldout.docx preview
```

打开 `preview/index.html` 即可看到纵向口袋地图和横向折页。每次运行请指定一个新的输出目录。`page-1.svg` 等文件可单独查看，`layout.json` 记录每页尺寸与字符基线位置，单位为 pt，坐标原点位于页面左上角。

## 已实现的排版行为

- 按节切换纸张尺寸与方向，处理多栏、显式换栏和分页。
- 拆分跨页表格，在续页绘制重复表头。
- 排列行内和锚定图片、浮动文本框，处理裁剪、旋转和文字环绕。

例如，将浮动图片内部的图形右移 20 pt、下移 10 pt，图片会跟着移动，正文仍可能沿原锚框换行。项目用只改变一个属性的成对样例检验这类细节。

## 用例与测试

[18 份可编辑的特殊版式文档](validation/odd-docx/docx)覆盖分栏、混合纸张、表头和图片等场景。另附 36 份浮动对象专项用例的生成脚本：

```sh
python3 tests/float_cases.py float-cases
python3 render.py flow float-cases/box-offset.docx preview-box
python3 -m unittest discover -s tests -v
```

运行 `python3 compare.py reference/layout.json candidate/layout.json` 可逐页对齐两份输出中的字符，统计横纵坐标偏差均不超过 1 pt 的字符数。

本地参考评测中，36 份浮动对象专项文档共 40 页，8,751 个参考字符全部达到 1 pt 标准。另有 14 份真实文档，页数逐份吻合，16,796 个参考字符中有 3,389 个达到相同的位置标准。复杂单元格内绕排、部分图形和字体度量仍有偏差。这些数字衡量字符位置，页面整体外观还需通过图像对照判断。
