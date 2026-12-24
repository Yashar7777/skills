---
name: startup-pitch-deck
description: >-
  Builds investor-ready, Airbnb-inspired minimalist startup pitch decks as native editable
  PowerPoint (.pptx) and vector PDF (.pdf) files, defaulting to RTL Persian (Vazirmatn) with
  English support on request. Use whenever the user asks to create, redesign, or coach a
  startup pitch deck, investor presentation, demo-day slides, or pitch speaking script.
---

# Startup Pitch Deck Skill

Build clear, persuasive, investor-ready pitch decks that combine **TED-style narrative storytelling**, **Airbnb Pitch Deck visual minimalism**, **strict factual rigor**, and **native editable PowerPoint + PDF output** — with an interactive 2-slide approval and piece-by-piece review workflow.

> **Interaction Posture:** Be direct, honest, and grounded. Never give empty validation or flattery. If a user's requested edit weakens the pitch narrative, hurts visual clarity, introduces clutter, or drops an important investor question, push back plainly with concrete reasoning and offer a better alternative.

---

## Step 1: Discovery & Product Immersion (Before Writing Any Slide)

1. **Inspect existing context first:**
   - If working inside a project repository, read its README, architecture, docs, brand CSS (colors/fonts), and assets (`logo`, product photos).
   - If the product has a live web app or local demo server, explore it directly (including testing key flows/chatbots) and capture clean desktop screenshots for the Product slide.
2. **Ask focused, high-leverage questions** (skip trivial ones) to align on:
   - **Audience & Goal:** Investors (Pre-Seed/Seed/Series A), accelerator demo day, or B2B sales?
   - **Time Budget & Live Demo:** Total minutes (e.g., 5 min or 10 min) and how many minutes are reserved for a live product demo (and what URL/localhost link the demo CTA should open).
   - **Core Mindset & Stakeholders:** Who feels the pain, what changes for them, and who are the sides of the market?
   - **Real Evidence:** Customer interviews (exact name, company, quote), real traction numbers, pilot results, or waitlists.
   - **Team:** Founders' names and 1-line relevant credentials/roles.
   - **Language & Brand:** Default is **Persian RTL** (`Vazirmatn`) using the startup's own brand accent palette on a soft non-white canvas. Support English LTR if requested.
   - *(Optional)* Only if the user explicitly provides an external judging rubric or custom event template, adapt slide inclusion to it; otherwise always use the full investor structure below.
3. **Verify every external claim:**
   - Use web search to verify market size (TAM/SAM/SOM), competitor funding rounds, acquisitions, and industry stats.
   - **Every factual claim or number must have a real, cited source** (publication + year).
   - **Never conflate different financial metrics:** explicitly label **جذب سرمایه (Funding Round)** vs **ارزش خرید (Acquisition Price)** vs **ارزش‌گذاری (Valuation)** right beside the number.

---

## Step 2: Narrative & Slide Architecture (Default Investor Deck)

Treat the pitch as a **story, not a status report**:
`جهان تاریک (Real Pain)  →  قهرمان (Your Solution & Product)  →  چشم‌انداز روشن (Market, Business & Vision)`

Target **10–13 slides** (keep concise for 5-min pitches; leave 4–5 min if doing a live demo). **One core idea per slide.** Never repeat a sentence or concept across slides.

| # | Slide | Core Job (Investor Question Answered) | Recommended Visual Pattern |
| :-: | :--- | :--- | :--- |
| 1 | **صفحه معرفی (Cover)** | Instant clarity: brand, 1-line value prop, domain feel | Airbnb signature square + logo + tagline + 1-line domain subtitle + optional calm borderless product photos |
| 2 | **مشکل (Problem)** | Real, painful, specific problem separated from generic requests | 3 floating rows: minimalist line-art icon + bold accent lead + 1 calm line |
| 3 | **شواهد و اعتبارسنجی (Evidence / Why Now)** | Proof the pain is real + urgency right now (quotes, trends, global proof) | 2-column split: real customer quote (Airbnb Testimonial tag) + sourced big numbers |
| 4 | **راه‌حل (Solution)** | Direct answer to each pain + value for all market sides | Airbnb 3-column layout: 3 line-art icons + bold titles + 2-line captions |
| 5 | **محصول / مسیر کاربر (Product & Demo)** | Show the real MVP, key UX flow, and entry to live demo | Airbnb 2-MacBook mockup layout with real screenshots + clickable demo hyperlink |
| 6 | **بازار هدف و اندازه بازار (Market Size)** | Clear customer segment + sourced **TAM / SAM / SOM** | Airbnb big-number stack: icon + large bold figure + 1-line definition & source |
| 7 | **مدل کسب‌وکار (Business Model)** | How you make money, pricing/commission, unit economics grounded in competitors | 1 crisp revenue sentence + 2–3 bold unit-economics metrics |
| 8 | **رقبا و مزیت رقابتی (Competition)** | Honest competitor landscape + defensible moat | 2×2 positioning matrix (left) + 3–4 crisp advantage icons (right) |
| 9 | **استراتژی ورود به بازار (Go-to-Market)** | Concrete customer acquisition channels & early partnerships | 3 clean horizontal stages/channels with specific tactics (no vague "social media") |
| 10 | **پیشرفت‌ها و نظر مشتریان (Traction)** | Real metrics over time + customer testimonials | Clean milestone metric + Airbnb-style quote blocks with bolded key phrases |
| 11 | **نقشه راه (Roadmap)** | Realistic 12-month milestones (Today → Step 1 → Step 2) | 3 clean horizontal rows with subtle stage pills (highlight Today) |
| 12 | **تیم (Team)** | Why *this* team wins (roles + 1-line relevant proof) | Clean 3–4 column portrait/name/role grid (Airbnb Team layout) |
| 13 | **جمع‌بندی، درخواست و تماس (Ask & Contact)** | Memorable closing line, clear Ask (amount/timeline/use or pilot CTA) + QR | Bold closing line + QR code card + contact/team footer |

*When time is tight (e.g., 5-min pitch or 10-min pitch with 5-min live demo), merge naturally (e.g., combine Cover + Contact/Team, or Evidence + Why Now) while preserving every relevant investor question.*

---

## Step 3: Visual Design & Content Rules

Before writing code, read:
- [Airbnb Design System & RTL PowerPoint Guide](./references/airbnb-design-system.md)
- [Pitch Coaching, Language & Delivery Checklist](./references/pitch-coaching-guide.md) *(especially when refining copy or writing a speaking script)*

**Non-negotiable visual rules:**
- **Soft non-pure-white background** (e.g., `#F8F7FC` or `#FAF9F6`) — never harsh `#FFFFFF` on projectors.
- **High contrast** between dark ink text and soft canvas; large readable fonts (`≥ 14pt` body, `30–38pt` titles).
- **50–60% breathing room:** Avoid heavy bordered card grids, nested boxes, or dark full-width banners on every slide. Let icons, typography, and whitespace carry the hierarchy.
- **Purposeful visuals & emotion:** Do not make slides text-only walls, and do not strip away emotionally resonant real photos (e.g., Cover, Product mockups) when they anchor the audience's imagination. Avoid cheap cliché clipart.
- **Minimal text:** Short conceptual phrases (~20–45 words/slide), minimal bullets. The detailed explanation belongs in the speaker's voice, not printed on the slide.
- **Strict Persian RTL hygiene:** Set `rtl="1"` on every `a:pPr` AND `lang="fa-IR"` + `a:cs` / `a:latin` font on every `a:rPr` so PowerPoint never flips parentheses, colons, or guillemets. Use Persian digits (`۰۱۲۳۴۵۶۷۸۹`), proper half-space (`\u200c`), and zero Arabic `ي`/`ك`.

---

## Step 4: Two-Slide Prototype & Iterative Side-Pane Review Workflow

Never build all 12 slides blind before confirming visual taste.

1. **Prototype Slides 1 & 2 first:**
   - Generate the native editable `.pptx` using `python-pptx` and the reusable helper module [pptx_rtl_helpers.py](./scripts/pptx_rtl_helpers.py).
   - Export slides directly through **Microsoft PowerPoint COM** to `1920×1080` PNGs (so previews are 100% pixel-identical to what PowerPoint renders).
   - **Visually inspect every exported PNG** before showing the user: check for flipped punctuation, wrapped headings, tight spacing, clipped text, or clutter. Fix every flaw immediately.
2. **Present in a Side-Pane Carousel Artifact (`pitch_deck_preview.md`):**
   - Put a ````carousel` block where **each slide** shows:
     1. The PowerPoint-rendered PNG image on top, AND
     2. All editable text blocks of that slide right underneath in clean Markdown — so the user can highlight any exact sentence in the right pane and request piece-by-piece edits!
3. **Approve, then build the full deck:**
   - Once the user approves the visual direction (or after applying tweaks), build the remaining slides, export all PNGs via PowerPoint, visually inspect EVERY slide, and update the side-pane carousel artifact.
   - Add clickable hyperlinks inside the `.pptx` for any live demo CTA or website URL.

---

## Step 5: Final Delivery & Optional Speaker Prep

1. **Export both native formats** to the project root (or user-specified folder):
   - `<ProjectName>-PitchDeck.pptx` — 100% native editable PowerPoint
   - `<ProjectName>-PitchDeck.pdf` — crisp vector PDF exported via PowerPoint COM (`ppSaveAsPDF = 32`, preserves fonts & hyperlinks as projector backup)
2. **Remind about font portability:** Note that if presenting on another PC without `Vazirmatn` installed, either install the font or keep the exported PDF ready.
3. **Optional Speaker Script & Delivery Prep:** If the user asks for speaking notes, timing breakdown, or stage prep, use [pitch-coaching-guide.md](./references/pitch-coaching-guide.md) to produce a timed slide-by-slide script (targeting ~10–15 seconds under the official time limit, e.g., 4:50 for a 5:00 slot).
