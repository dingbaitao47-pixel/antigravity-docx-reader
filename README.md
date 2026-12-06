# docx-reader

在内存中直接解析拖入聊天框的 `.docx` 原文件，还原段落、表格与 Word 内置公式（OMML → LaTeX），不产生任何临时文件或 PDF。

## 安装方式
将本仓库内容放入 `~/.gemini/config/plugins/docx-reader/` 即可被 Antigravity 自动识别并启用。

## 局限
- 仅支持 `.docx`（不支持旧版 `.doc` 二进制格式）。
- 无法解析嵌入的二进制 OLE 公式对象（如 MathType / Equation 3.0）及 `.wmf`/`.emf` 矢量图，会在对应位置明确标注缺失提示。
