---
name: persian-writing
description: >
  Write natural, human-sounding Persian (Farsi) and build high-quality RTL Word
  (.docx) and PDF (.pdf) documents with low token consumption using the local
  Markdown-to-DOCX/PDF middleware (default font: B Nazanin). Use for ANY task
  involving Persian text, creating Persian Word/PDF files, translating, editing,
  humanizing, SEO copywriting, or academic writing. Triggers on Persian/Arabic
  script or keywords like فارسی, Farsi, Persian, ورد, پی‌دی‌اف, Word, PDF, RTL,
  راست‌چین, نیم‌فاصله, مقاله, پایان‌نامه, ویرایش, B Nazanin, Vazirmatn.
metadata:
  version: 1.5.0-local
  default_font: B Nazanin
---

# Persian Writing & Low-Token RTL Document Middleware

## Fast Path: Creating Persian Word (`.docx`) or PDF (`.pdf`)

**NEVER write `python-docx` XML boilerplate or raw HTML/CSS from scratch for normal Persian documents.** Use the deterministic local middleware [`md_to_docs.py`](./scripts/md_to_docs.py) so you only emit compact Markdown content and save tokens:

1. **Write a clean `.md` file** (UTF-8) with optional YAML frontmatter:
   ```yaml
   ---
   title: عنوان سند
   subtitle: زیرعنوان اختیاری
   author: نام نویسنده یا واحد
   date: ۱۴۰۵/۰۹/۰۸
   header: عنوان سرصفحه
   toc: false         # true برای درج فهرست مطالب
   title_page: false  # true برای صفحه جلد مجزا
   justify: false     # true برای تراز دوطرفه
   theme: neutral     # neutral (مشکی خنثی پیش‌فرض) | navy | emerald
   ---
   ```
   Defaults already configured in `md_to_docs.py`:
   - `font: B Nazanin` (`13pt`), `latin_font: Times New Roman`, `code_font: Consolas`, `page_numbers: true` (`صفحه X از Y`).
   - Override `font: Vazirmatn` (auto-picks `11pt`) or `heading_font: B Titr` only if requested.
   - Supports headings, paragraphs, bold/italic/inline code, nested bullet & ordered lists (including `۱.`), GFM RTL tables, `> [!NOTE]` / `> [!IMPORTANT]` / `> [!WARNING]` callouts, LTR fenced code blocks, images, and `<!-- pagebreak -->`.
2. **Convert & auto-verify in one command** (where `<skill-dir>` is the directory containing this `SKILL.md`, e.g., `~/.gemini/config/plugins/persian-writing/skills/persian-writing` or `.agents/skills/persian-writing`):
   ```powershell
   # Word (.docx)
   python "<skill-dir>/scripts/md_to_docs.py" input.md -o output.docx

   # PDF (.pdf) — uses Word COM by default for 100% vector fonts & DOCX parity, or --pdf-engine edge
   python "<skill-dir>/scripts/md_to_docs.py" input.md -o output.pdf

   # Both Word + PDF + page PNG previews for visual QA
   python "<skill-dir>/scripts/md_to_docs.py" input.md -o output --format both --preview-png
   ```
   `md_to_docs.py` automatically runs Persian prose cleanup (ZWNJ, `ی/ک`, Persian digits, «گیومه», baseline `,` thousands separator for B Nazanin, LTR isolation for English/URLs/dates like `۱۴۰۵/۰۹/۰۸` so slashes never reverse), sanitizes `.docx`, and verifies RTL XML & embedded PDF fonts.
3. **Visual QA (for important deliverables):** If `--preview-png` is used, inspect the generated page PNG(s) with `read_file` before handing the file to the user.

---

## Step 0: Reference Routing (Read Only When Needed)

| Task | Read |
|---|---|
| Register detection & anti-AI prose rules | [writing-style.md](./references/writing-style.md) |
| ZWNJ, digits, punctuation, mixed BiDi rules | [orthography.md](./references/orthography.md) |
| Academic papers, theses, citations (مقاله/پایان‌نامه) | [academic.md](./references/academic.md) |
| Docs, tutorials, product pages | [content-structures.md](./references/content-structures.md) |
| SEO & copywriting | [seo-copywriting.md](./references/seo-copywriting.md) |
| Telegram / Instagram posts | [social-channels.md](./references/social-channels.md) |
| Custom OOXML surgery beyond Markdown | [docx-pdf.md](./references/docx-pdf.md) |
| PowerPoint (`.pptx`) | [pptx.md](./references/pptx.md) |
| HTML/CSS RTL | [html-css.md](./references/html-css.md) |
| Font pairings & glyph caveats | [fonts.md](./references/fonts.md) |
| Cleanup/spellcheck toolkit details | [usage-patterns.md](./references/cleanup/usage-patterns.md) |

---

## Writing & Orthography Non-Negotiables

1. **Detect register by deliverable** (not prompt casualness):
   - Reports, proposals, official docs → **formal-but-human**: written forms (`می‌شود`, not `میشه`), natural verbs (`است`, NEVER `می‌باشد`), zero bureaucratic fluff (`لازم به ذکر است`, `در راستای`, `نقش بسزایی ایفا می‌کند`).
   - Academic → [academic.md](./references/academic.md). Social/chat → colloquial (`محاوره`).
2. **Ban AI tells:** em dashes (`—`), rule-of-three filler triads, generic `در دنیای امروز` openers, `در نهایت می‌توان گفت` closers.
3. **Visual neutrality:** Default output is black text (`theme: neutral`). Only apply color (`navy`, `emerald`) when requested or matching a brand.
4. **Never start a Persian line with a Latin word:** Write `کتابخانه‌ی React…` instead of `React یک کتابخانه است.`
5. **B Nazanin glyph notes** (already handled by `md_to_docs.py`, keep in mind for manual work):
   - Installed family is `B-NAZANIN.TTF` (Regular only; Word synthesizes vector bold cleanly).
   - Lacks `•` (`U+2022`), `٬` (`U+066C`), `٪` (`U+066A`), `ٔ` (`U+0654`), `…` (`U+2026`). Use baseline `,` for thousands (`۱۲,۵۰۰,۰۰۰`), `%`, `خانه‌ی` (ye-ye ezafe), and `...`.
6. **Linting standalone prose** using [`fa_lint.py`](./scripts/fa_lint.py) and [`persian_cleanup.py`](./scripts/persian_cleanup.py):
   ```powershell
   python "<skill-dir>/scripts/fa_lint.py" --check draft.md
   python "<skill-dir>/scripts/persian_cleanup.py" --edit --spellcheck --in draft.md --out draft.md
   ```

## Installed Files

- `scripts/md_to_docs.py` — Markdown → RTL DOCX/PDF middleware (default: `B Nazanin`)
- `scripts/persian_cleanup.py` — ZWNJ, character normalization, spell-check (paknevis + davat)
- `scripts/fa_lint.py` — Style, register, and AI-tell linter
- `scripts/verify_docx.py` / `scripts/verify_pdf.py` — OOXML RTL & PDF font QA gates
- `assets/persian_words.txt` — 453K-word Persian frequency dictionary
- `assets/fonts/` — Bundled `Vazirmatn` & `Lalezar` (fallback/alternative families)
