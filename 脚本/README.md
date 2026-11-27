# 生成脚本

| 脚本 | 用途 |
|---|---|
| `svg2png.py` | 把 `图解/*.svg` 用 Edge headless 截成 2 倍白底 PNG，输出到 `图解/png/`。改图后先跑这个。 |
| `md2docx_全册.py` | `QA-GPS（发布稿）.md` → 登记用正文 docx。自动完成：图换 PNG、去日期痕迹、pandoc 转换、字体与页面排版、表格固定列宽与表头重复、封面、TOC 域、分节页码（封面目录不编号、正文从 1 起）。 |
| `简介_md2docx.py` | `发布件/江苏登记 作品简介及创作过程.md` → 登记用简介 docx。A4／宋体 12／1.5 倍行距／首行缩进 24pt。 |

## 用法

```bash
PY="C:/Users/Lenovo/.workbuddy/binaries/python/envs/default/Scripts/python.exe"
"$PY" 脚本/svg2png.py          # 图有改动时才需重跑
"$PY" 脚本/md2docx_全册.py     # 生成全册 docx
"$PY" 脚本/简介_md2docx.py     # 生成简介 docx
```

全册 docx 的目录是域，须用 Word／WPS 打开并更新域（Ctrl+A → F9）才会出现目录文字与页码。首次打开时 Word 会提示「此文档包含的域可能引用其他文件，是否更新」，选「是」即可。

## 排版规格（全册）

- 页面 A4（21×29.7cm），左右边距 3cm，上下 2.54cm
- 一级标题 黑体 18pt 居中，章前分页，下加细线
- 二级标题 黑体 14.5pt；三级 黑体 12.5pt；四级 黑体 12pt
- 正文 宋体 12pt，1.5 倍行距，首行缩进 2 字，两端对齐
- 引用块 楷体 11.5pt，左缩进 0.55cm
- 代码块 Consolas 9.5pt，浅底带框
- 表格 宋体 8–9pt，固定列宽，表头灰底跨页重复，行不跨页
- 图 宽 14.4cm 居中，图题宋体 10.5pt
- 封面与目录不编页码，正文从 1 起
