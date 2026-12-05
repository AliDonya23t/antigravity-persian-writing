<div dir="rtl">

# افزونه Persian Writing برای Antigravity

تبدیل اسکیل **نگارش فارسی (`persian-writing`)** به یک افزونه‌ی رسمی، قابل اشتراک‌گذاری و کم‌مصرف برای **Antigravity Desktop App**، **Antigravity IDE**، **Antigravity CLI** و **VS Code**.

### چرا پلاگین به جای اسکیل ساده؟
- **مصرف صفر توکن هنگام خاموشی:** وقتی افزونه خاموش باشد، هیچ‌کدام از فایل‌ها و توضیحات اسکیل در پرامپت بارگذاری نمی‌شود.
- **روش رسمی و پایدار:** بدون دستکاری باینری‌های داخلی آنتی‌گراویتی (`app.asar`)؛ بنابراین با آپدیت‌های برنامه از بین نمی‌رود و نیاز به دسترسی ادمین ندارد.
- **مسیرهای کاملاً پورتابل:** اسکریپت‌های تبدیل Markdown به Word (`.docx`) و PDF (`.pdf`) بدون مسیرهای هاردکدشده‌ی شخصی روی سیستم هر کاربری اجرا می‌شوند.

---

### ۱. نصب روی سیستم خودتان یا دیگران (با یک دستور)

پیش‌نیاز: **Node.js 18+** (و **Python 3** در صورت نیاز به ساخت خودکار Word و PDF).

```bash
# نصب مستقیم از گیت‌هاب با یک دستور:
npx github:AliDonya23t/antigravity-persian-writing

# یا اجرای مستقیم از پوشه پروژه / npm:
npx antigravity-persian-writing
```
*(اگر پوشه را به صورت ZIP برای دیگران فرستادید، کافی است داخل پوشه این دستور را بزنند: `node bin/index.js`)*

#### دستورات سریع CLI
| دستور | کاربرد |
|---|---|
| `node bin/index.js` (یا `npx antigravity-persian-writing`) | منوی تعاملی نصب و مدیریت |
| `node bin/index.js install` | نصب پلاگین گلوبال در `~/.gemini/config/plugins/persian-writing` (پیش‌فرض **خاموش** برای صفر مصرف توکن) |
| `node bin/index.js install --migrate` | انتقال امن اسکیل قدیمی `~/.gemini/config/skills/persian-writing` به بک‌آپ تا در حالت خاموش توکن مصرف نشود |
| `node bin/index.js enable --project` | فعال‌سازی اسکیل **فقط در پروژه‌ی فعلی** (`.agents/skills/persian-writing`) |
| `node bin/index.js disable --project` | خاموش‌کردن اسکیل در پروژه‌ی فعلی (صفر توکن) |
| `node bin/index.js status` | نمایش وضعیت پلاگین گلوبال، پروژه و پایتون |

---

### ۲. روش روشن و خاموش کردن

#### الف) در Antigravity Desktop App و CLI
1. پلاگین با وضعیت پیش‌فرض **خاموش (`disabled: true`)** نصب می‌شود.
2. یک‌بار Antigravity را ری‌استارت کنید تا پلاگین شناسایی شود.
3. از منوی **Customizations → Installed → Persian Writing** کلید **On/Off** را بزنید (بدون نیاز به ری‌استارت بلافاصله اعمال می‌شود)، یا در چت بنویسید:
   - `/plugin enable persian-writing`
   - `/plugin disable persian-writing`

#### ب) در Antigravity IDE یا VS Code (دکمه Status Bar)
فایل آماده افزونه‌ی IDE در مسیر `dist/persian-writing-vscode-1.5.0.vsix` قرار دارد (یا با `node bin/index.js install --vsix` نصب می‌شود).
- از بخش **Extensions → `...` → Install from VSIX...** فایل `.vsix` را نصب کنید.
- در نوار پایین (**Status Bar**) دکمه‌ی **`Persian: OFF`** / **`Persian: ON`** ظاهر می‌شود:
  - با کلیک روی آن، اسکیل فقط در همان پروژه‌ی بازشده (`.agents/skills/persian-writing`) فعال یا حذف می‌شود.

---

### ۳. پیش‌نیازهای پایتون برای خروجی Word و PDF

برای استفاده از [`md_to_docs.py`](plugin/skills/persian-writing/scripts/md_to_docs.py):

```bash
pip install -r plugin/requirements.txt
```

</div>

---

## English Quick Start

Package structure:
- [`plugin/`](plugin/plugin.json) — Official Antigravity plugin (`disabled: true` by default; zero token usage until enabled)
- [`bin/index.js`](bin/index.js) — Zero-dependency CLI installer & per-project toggle (`npx antigravity-persian-writing`)
- [`vscode-extension/`](vscode-extension/extension.js) — Antigravity IDE / VS Code Status Bar toggle extension
- `dist/persian-writing-vscode-1.5.0.vsix` — Pre-built `.vsix` package (`npm run build` to rebuild)
