## 功能

- **上传本地表格**：支持 `.xlsx/.xls/.csv`，把表格内容生成 Shopify 商品描述用的 HTML
- **读取飞书表格**：通过飞书开放平台 API 读取「飞书电子表格（Sheets）」并生成 HTML

## 表格到 HTML 的规则（已实现）

1. **相同 `Section Type` 合并到同一个 `<section>`**，并且该 section **只生成一个 `<h2>`**
2. **每个不同的 `Section Type` 都是一个独立 `<section>`**
3. 表格中的 **图片/GIF** 生成 `<img ... loading="lazy">`
4. 每一行内容生成一个 `<article>`，其中 `title` 使用 `<h3>` 渲染
5. 支持读取飞书表格
6. 支持上传本地表格
7. 图片/GIF/视频均以链接形式填写：图片/GIF 用 `<img>`；视频支持 `iframe` HTML 或直接填 `src` 链接
8. 支持新增列 **`faq`**：任意行填写后，会汇总到输出末尾的 `FAQ` section

## 本地运行

```bash
python -m venv .venv
.\.venv\Scripts\activate
pip install -r requirements.txt
copy .env.example .env
python -m uvicorn app:app --reload
```

浏览器打开 `http://127.0.0.1:8000/`。

## 飞书参数说明

- **Spreadsheet Token**：表格链接中的 token
- **Sheet ID**：工作表 ID（通常在链接或接口里可见）
- **Range**：例如 `A1:Z200`（第一行必须是表头）

把 `FEISHU_APP_ID` / `FEISHU_APP_SECRET` 写到 `.env`（参考 `.env.example`）。

## 飞书（仅粘贴链接）

- 在页面「读取飞书表格」区域，**直接粘贴飞书电子表格链接**即可（无需再手动填 token / sheet id）。
- 如果链接里不包含 `sheet_id`，程序会自动读取该表格的工作表列表并默认选择第一个可见工作表。

