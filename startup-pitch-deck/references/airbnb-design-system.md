# Airbnb-Inspired Minimalist Design System & Persian RTL PowerPoint Guide

This reference translates the timeless visual discipline of the **Airbnb Pitch Deck** (from `DN-pitch`) into modern **16:9 Persian RTL PowerPoint** decks built with `python-pptx`.

---

## 1. Visual Philosophy (Airbnb Minimalism × Brand Warmth)

1. **Canvas & Color Discipline:**
   - **Canvas:** Soft, calm, non-pure-white background (e.g., `#F8F7FC` cool lavender tint, `#FAF9F6` warm cream, or `#F7F8FA` soft slate). Never pure `#FFFFFF` on projectors.
   - **Primary Accent:** Use the startup's main brand color (e.g., Karpardazz Violet `#6D28D9` or Airbnb Coral `#FF5A5F`) consistently for slide titles, the horizontal header rule, big hero numbers, and key emphasis words.
   - **Deep Ink:** Dark high-contrast ink (`#2D1066` or `#1F2430`) for main headlines and bold labels.
   - **Body & Muted:** Calm charcoal-slate (`#4A475A`) for body copy; quiet muted gray (`#827E94`) for sources, captions, and slide numbers.
   - **Secondary Brand Spark:** Use a vibrant secondary accent (e.g., Lime `#8ED816`) **sparingly** — tiny corner detail, active stage pill, or short underline accent. Never flood the slide.

2. **Signature Header Motif (All Content Slides):**
   - Crisp section title top-right (RTL) in `32–34pt Bold` Primary Accent.
   - **One** thin solid horizontal accent bar (`0.04 in` height) running cleanly across the slide beneath the title.
   - Quiet slide number bottom-left (`11pt` muted). No noisy kickers, no heavy footer bars.

3. **50–60% Open Whitespace:**
   - Float content directly on the soft canvas — **do NOT wrap every item in white bordered cards or heavy dark callout boxes**.
   - Keep body copy to **1–2 short lines per item** (`20–45 words` per slide).

4. **Emotional Visuals Without Clutter:**
   - **Photos:** Use real, high-resolution, borderless rounded-corner photos (anti-aliased via Pillow 2× supersampling) where they evoke emotion and domain clarity (e.g., Cover slide, Product shots). No pill badges or heavy frames around photos.
   - **Line-Art Icons:** Render crisp 2× supersampled minimalist stroke icons (`#4A475A` charcoal with 1 subtle accent detail) — matching Airbnb's Problem, Solution, Market Size, and Competitive Advantage slides.
   - **Device Mockups:** Frame real product screenshots inside clean, sleek laptop/mobile bezels (mirroring Airbnb's 2-MacBook Product slide).

---

## 2. Airbnb Slide Layout Patterns (RTL-Adapted)

| Slide Type | Airbnb Layout Pattern | Key Visual Elements |
| :--- | :--- | :--- |
| **Cover** | Calm open space + logo + signature brand square beside bold title + 1-line tagline | Optional staggered trio of borderless rounded photos on the opposite side for domain warmth |
| **Problem** | 3 floating horizontal rows on open canvas | Line-art icon (right) + bold accent phrase + calm 1-line explanation |
| **Solution** | 3 spacious centered columns (Airbnb Slide 9) | Centered line-art icon + bold accent title + 2-line caption |
| **Product** | 2 sleek MacBook Pro mockups side-by-side (Airbnb Slide 12) | Real UI screenshots + crisp pill label below each laptop + clickable demo hyperlink |
| **Market Size (TAM/SAM/SOM)** | 3 stacked horizontal rows (Airbnb Slide 14) | Minimalist icon (right) + huge bold number (`34–40pt`) + 1-line scope & source |
| **Business Model** | 1 crisp revenue formula sentence + 2–3 bold unit-economics columns (Airbnb Slide 16) | Bold figure (`34pt`) + unit label + 2-line breakdown |
| **Competition & Advantage** | Split layout (Airbnb Slide 18): 2×2 axis matrix (left) + 3–4 advantage icons (right) | Startup logo clearly positioned in top-right quadrant + crisp differentiator icons |
| **Testimonials / Evidence** | Oversized accent quotation mark `«` + bold quote + solid accent attribution pill (Airbnb Slide 22) | Name + Role + Company; bold key words in spoken delivery |
| **Team** | 3–4 clean centered columns (Airbnb Slide 24) | Rounded square portrait + bold accent name + role + 2-line relevant credential |

---

## 3. Critical Persian RTL PowerPoint Rules (`python-pptx`)

PowerPoint has notorious RTL bugs if XML attributes are omitted. Always enforce ALL of these (automated in `scripts/pptx_rtl_helpers.py`):

1. **Paragraph Direction:** Set `rtl="1"` AND explicit `algn` (`r` / `ctr` / `l`) on `paragraph._p.get_or_add_pPr()`.
2. **Run Language & Complex-Script Font:** On EVERY run's `rPr`:
   - Set `lang="fa-IR"` — **this prevents PowerPoint from mirroring parentheses `()`, colons `:`, and guillemets `«»`!**
   - Set BOTH `<a:cs typeface="Vazirmatn"/>` and `<a:latin typeface="Vazirmatn"/>`.
3. **Typography Hygiene:**
   - Font: `Vazirmatn` (verify installed on Windows; fallback to `IRANSans` / `B Yekan` / `Tahoma` only if unavailable).
   - Convert all Western digits `0-9` in Persian text to Persian digits `۰-۹` (except inside URLs like `karpardazz.ir` or English brand names).
   - Use proper half-space (`\u200c`) in Persian words (`می‌شود`, `تأمین‌کننده`, `هماهنگ‌کردن`, `سه‌بعدی`).
   - Replace Arabic `ي` / `ك` with Persian `ی` / `ک`.
4. **Visual QA Mandatory:**
   - Export `.pptx` directly via **Microsoft PowerPoint COM** (`pres.Export(outDir, "PNG", 1920, 1080)`) — never rely on guesswork or approximate renderers.
   - Visually inspect every exported slide PNG for line wrapping, punctuation direction, overlap, contrast, and breathing room.
