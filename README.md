# Word 文档生成工具

我把常用的文档样式和组件写进 JavaScript 脚本，让标题、正文、表格和信息行保持一致，便于修改内容后重复生成 Word 文档。

## 从这里开始

| 文件或目录 | 内容 |
| --- | --- |
| [gen-docx-v2.js](gen-docx-v2.js) | 当前生成脚本 |
| [package.json](package.json) | 依赖与生成命令 |
| [GUIDE.md](GUIDE.md) | 样式与组件说明 |

## 使用方法

安装 Node.js 后，在根目录运行：

~~~sh
npm install
npm run gen
~~~

脚本会写入当前工作目录的 output.docx，重复运行会覆盖同名文件。修改正文、配色和组件组合后再生成，并用 Word 或兼容软件检查分页。

## 当前状态

当前仓库提供 v2 脚本。package.json 的 gen:v1 仍指向未收录的 gen-docx.js，请使用 npm run gen。自动排版后的页数和字体效果需要在实际阅读软件中复查。
