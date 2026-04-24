---
name: blog-outline-index
description: Generate a Word, Excel, Markdown, or CSV table of contents/index from Ezra's exported blog archive zip. Use when working with a blog archive containing posts.csv and posts/*.html, especially to filter posts whose titles contain parenthetical citations, group installment series named Pt1/Pt2/etc., extract h1-h4 headings, and create a human-readable outline with original blogpost hyperlinks.
---

# Blog Outline Index

## Purpose

Create a programmatic table of contents / index for Ezra's blog archive from `posts.csv` and the `posts/` HTML files.

Use the bundled script for deterministic output:

```powershell
python C:\Users\ezrab\.codex\skills\blog-outline-index\scripts\blog_outline_index.py `
  --archive <archive.zip> `
  --no-title-filter `
  --output-docx <output.docx>
```

## Archive Assumptions

- The archive is a `.zip` or extracted folder with `posts.csv` and `posts/<post_id>.html`.
- `posts.csv` contains `post_id`, `post_date`, `is_published`, and `title`.
- Blog URLs are derived from `post_id` by stripping the numeric prefix:
  - `195315811.pt4-the-eighteen-decrees-a-foundational`
  - `https://www.ezrabrand.com/p/pt4-the-eighteen-decrees-a-foundational`

## Default Rules

- Sort published posts newest first by `post_date`.
- By default, filter to posts whose `title` contains a citation-like parenthetical with a digit, e.g. `(Yerushalmi Shabbat 1:4)` or `(Avodah Zarah 28a-29a)`.
- Use `--no-title-filter` to include all published posts.
- Limit the number of matching posts with `--limit`; omit `--limit` for all matching posts.
- Extract only HTML headings `h1` through `h4`.
- Omit heading values exactly equal to `Outline` or `The Passage`.
- Group installment series whose titles start with `Pt1`, `Pt2`, etc.
- For grouped series, strip the `PtN` prefix from the main title and list parts in ascending part order.
- Add hyperlinks to original blogposts:
  - series title links to the latest part in the group
  - each `Part N` heading links to that part's post

## Output Formats

The script supports any combination of:

```powershell
--output-docx output\blog_outline_index_last50.docx
--output-xlsx output\blog_outline_index_last50.xlsx
--output-md output\blog_outline_index_last50.md
--output-csv output\blog_outline_index_last50.csv
```

Prefer `.docx` for human reading. It uses:

- Calibri typography with 12 pt index body text
- first page title: `Talmud & Tech blog index`
- first page subtitle: `v1.0 - <date>`, e.g. `v1.0 - 24-Apr-2026`
- table of contents on page 2, with `Contents` set as `Heading 1`
- actual index starting after a page break
- running page header: centered `Talmud & Tech blog index`, top-right `p. [page number]`
- dates formatted as `DD-Mon-YYYY`, e.g. `24-Apr-2026`
- compact black text
- `Heading 1` for grouped/main post titles
- `Heading 2` for installment part labels
- nested numbered outline entries for extracted headings
- original-post hyperlinks

Prefer `.xlsx` when the user wants sortable/filterable data. It uses:

- columns: `title`, `post date`, `h1`, `h2`, `h3`, `h4`
- frozen wrapped header
- all wrapped columns
- 80% zoom
- ditto mark (`"`) for repeated title/date rows

## Validation

After generation, verify at least:

```powershell
python -m py_compile C:\Users\ezrab\.codex\skills\blog-outline-index\scripts\blog_outline_index.py
```

For `.docx`, inspect with `python-docx` and the zip relationships:

- expected count of `Heading 1` groups
- expected count of `Heading 2` installment labels
- no `Outline` or `The Passage` headings
- hyperlink relationships contain `https://www.ezrabrand.com/p/`

For `.xlsx`, inspect with `openpyxl`:

- headers match exactly
- `freeze_panes` is `A2`
- `zoomScale` is `80`
- all columns wrap text
