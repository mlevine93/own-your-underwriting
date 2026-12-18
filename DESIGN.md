# The "Own Your" style: design guide

This is the look for Own Your Underwriting: the site (ownyourunderwriting.com, /try/, the Radix comparison page) and the app screens (self-host web app, hosted app, desktop app). It's the same family look as ownyouremail.io and ownyourpost.io, with this product's own colors: gold, black and teal. The site's rules are copied from Own Your Email's landing page (`site/landing.css` in that repo) with only the colors swapped, so the two pages should look like siblings.

Give this file to any person or AI (Claude, ChatGPT, a designer) with the line: "Follow DESIGN.md exactly. Don't invent new colors, fonts or components."

Where it lives in code:
- `site/styles.css` (site tokens, first block) and `site/try/try.css` (the try page and its review screen)
- `oyu/theme.py` (`APP_CSS`, used by `oyu/web.py` and `oyu/hosted/app.py`)
- `site/favicon.svg`, `site/favicon.ico`, `site/apple-touch-icon.png`, `packaging/windows/make_icon.py`

Change a color here first, then in those three CSS places, so they never drift apart.

## 1. The feel in one line

Plain, calm and confident. A warm off-white page, very bold tight headings with one phrase in cobalt blue, one even border on every box, chunky gold buttons with a hard black outline, a real product screenshot in a black-outlined frame right under the hero, and teal as the brand mark. Completely flat. It should feel like a sharp tool a builder made for himself, not a corporate SaaS template.

## 2. Colors

Inspired by the Jacksonville Jaguars' team colors. Colors only: never their logos, the team name, the jaguar head, or any NFL mark.

Team source values (verified Dec 15, 2026 at [teamcolorcodes.com](https://teamcolorcodes.com/jacksonville-jaguars-color-codes/)): Teal `#006778` (PMS 3155 C), Gold `#D7A22A` (PMS 7555 C), Dark Gold `#9F792C` (PMS 126 C), Black `#101820` (PMS Black 6 C).

| Token | Hex | Use |
|---|---|---|
| `--ink` | `#101820` | Body text, headings, button outlines, table headers, the one dark panel. Team black. |
| `--ink-2` | `#4a5361` | Secondary text, captions, notes |
| `--canvas` | `#f7f5ef` | Page background (warm off-white) |
| `--surface` | `#ffffff` | Cards, tables, form fields |
| `--line` | `#ddd8cc` | Every card and table border, 1px |
| `--field` | `#8f8a7d` | Form field borders (3:1 on white) |
| `--teal` | `#006778` | Logo tile, step-number circles, bullet dots, focus ring, app links. Team teal. |
| `--teal-dark` | `#004f5c` | Link and nav hover |
| `--teal-tint` | `#e2f0f1` | Light teal fill for a chosen file on /try/ |
| `--gold` | `#d7a22a` | Primary buttons (black text), text selection. Team gold. |
| `--blue` | `#0047ab` | Cobalt blue: the hero's key words (text color only, no fill). 7.7:1 on canvas. Mack's call, Dec 18, 2026 |
| `--gold-dark` | `#c4901c` | Primary button hover |
| `--gold-tint` / `--tint` | `#fbf3dc` | "Needs review" rows, picked pricing card, white-button hover, notes |
| `--ok` | `#157f3d` | OK / ties out |
| `--warn` | `#8a5a00` | Warning, CLOSE |
| `--bad` | `#b42318` | Error, CHECK |
| `--bad-bg` | `#fdecea` | Error banner fill |

Contrast (WCAG): ink on canvas 16.4:1, ink-2 on white 7.8:1, teal on white 6.5:1, black text on gold 7.8:1, warn on gold-tint 5.4:1, white text on teal 6.5:1. All pass AA for body text.

Hard rules:
- Never put white text on gold (2.3:1, fails). Gold always carries black text.
- Never use dark gold `#9F792C` for small text on white (4.0:1, fails). It's reference only.
- Never use gold text on teal (2.8:1).
- Gold means "the main action." One gold button per area; everything else is white with a black outline.
- Teal means "brand." Don't use teal for warnings or status.
- Black fills: table header rows and the small tag pill only. Black is otherwise an outline color.

## 3. Type

- Font stack: `"Inter", "Segoe UI Variable Text", "Segoe UI", system-ui, -apple-system, "Helvetica Neue", Arial, sans-serif`. No web-font downloads: the site and app load nothing from outside.
- Body: 17px / 1.6 on the site, 16px / 1.55 in the app.
- H1: weight 850, line-height 1.12, letter-spacing -0.025em, `text-wrap: balance`; site `clamp(38px, 6.6vw, 68px)`, app `clamp(24px, 3.6vw, 30px)`.
- H2: weight 800, site `clamp(28px, 4vw, 42px)`, app 24px.
- H3: weight 750, 20px.
- Hero key words: wrap the promise in `<span class="hl">`: cobalt blue `#0047ab` text, no fill, no highlight box. One per page. (Replaced the gold highlight on Dec 18, 2026.)
- Labels and buttons: weight 650 to 750. Numbers in tables and KPIs: `font-variant-numeric: tabular-nums`, right-aligned in tables.
- Sentence case everywhere. No all-caps headings (status words like OK, CLOSE, CHECK are the exception).

## 4. Shape and spacing

- Radius: 14px for cards and panels, 12px for buttons, KPIs and tables, 10px for inputs, 999px for pills.
- Borders: 1px `--line` on every box. A 1px `--ink` border marks a frame (hero screenshot, app form card, closing box); a 2px `--ink` border marks "the one that matters" (buttons, picked plan, early-access box).
- Flat. No shadows of any kind: no drop shadows, no inset or "pressed" shadows, no offset/retro shadows, and no curved "crescent" stripes made by a shadow or a thick top border on a rounded box. Mack has rejected these as AI slop.
- Page width 1080px (site), 1040px (app); 22px side padding (16px on phones).
- Section spacing 72px (38px on phones). Grid gaps 16px; card padding 20 to 22px.
- Tap targets at least 44px tall on phones.

## 5. Components

- Header: sticky, canvas at 94% opacity, 1px line under it. Logo tile + "Own Your Underwriting" (weight 800, 18px) on the left, nav links (ink-2, 15px, weight 600, underline on hover) on the right. On phones the nav is one sideways-scrolling row.
- Logo tile: 26px teal rounded square (7px radius, 1px black outline) with three bars: white, gold, white. Same drawing in the favicon and the Windows icon.
- Hero: centered. White pill, H1 with its key words in cobalt blue, lede (ink-2, about 21px, max 650px), buttons, a short trust note, then the product screenshot in a 1px black frame with a caption bar.
- Primary button: gold fill, black text, 2px black outline, 12px radius, weight 800, 15px 28px padding; hover gold-dark; press moves down 1px. Full width on phones.
- Secondary button: same shape, white fill, gold-tint on hover.
- Pill ("eyebrow"): white fill, 1px line border, ink-2 text, weight 600.
- Tag: black pill with gold text (e.g. "Proposed pricing, not final").
- Card: white, 1px line border, 14px radius.
- Numbered steps: card with a 34px teal circle (1px black outline, white number) above the title.
- KPI tile: plain card with label (ink-2, 13 to 14px) over a big tabular number (19 to 20px, weight 700). Nothing on top of it.
- Table: white, black header row with white text, 1px line between rows. On phones each row becomes a stacked card with "label: value" pairs.
- Review row (needs a human look): gold-tint background.
- Status words: OK green, CLOSE warn, CHECK red, all weight 700.
- Error banner: 2px red border, light red fill, red bold text.
- Closing call to action: white box with a 1px black outline, centered heading, gold button.
- Footer: 1px line on top, ink-2 text.
- Small header button (`.btn-sm`): the same button at 15px with 8px 16px padding, at the right end of the header (home: gold "Try it"; try page: white "Join the waitlist", "Waitlist" on phones). On phones it stays on the logo's line and the section links scroll sideways under it.
- Feature row (`.row`, `.row.flip`): text on one side, a screenshot card on the other, sides swapping row to row; stacked on phones. Tall screenshots show their top part (the link opens the whole image).
- Small card grid (`.also`): white cards with a bold title line over ink-2 text, 3 across (2 on tablets, 1 on phones).
- Two sides (`.versus` with `.side.good` / `.side.bad`): the good side gold-tint with a 1px black outline and green check marks; the other white with red crosses. Used for "Where it stands today".
- Note box (`.note-box`): white, 1px black outline, for the founder note.
- Pricing plans (`.plans`, `.plan`, `.plan.pick`): cards with a big price; the picked plan has a 2px black outline and gold-tint fill. The "Proposed pricing, not final" tag sits above them.
- Focus: 3px teal outline, 3px offset. Never remove it.

## 6. Tone of the words (the look includes the words)

- Short, plain, human. Say what it does and what it doesn't. No hype words ("revolutionary," "AI-powered"), no jargon the reader has to decode.
- Claims must be true and checkable (see CLAUDE.md: never invent a number).
- Changing the look never changes the copy or claims. Copy changes are their own PR.

## 7. Do and don't

Do:
- Reuse the tokens. If you need a new shade, add it here first with its contrast ratio.
- Keep one gold button per area and one blue phrase per page.
- Check every new color pair for 4.5:1 (text) or 3:1 (borders, icons).
- Check phone width (390px) for sideways scrolling before shipping.

Don't:
- Use Jaguars logos, the word "Jaguars," the jaguar head, the NFL shield, or team fonts anywhere public.
- Add shadows of any kind (drop, inset, pressed, offset, or curved "crescent" stripes), gradients, glassmorphism, colored page-top stripes, or emoji as decoration.
- Add decorative colors the family pages don't have. If ownyouremail.io doesn't do it, we don't either.
- Load fonts, icons or scripts from another site.
- Use the old mint green `#63e6be` (retired Dec 15, 2026).

## 8. Reference screenshots

Shots for the Dec 15, 2026 restyle are in `docs/design/`: our pages next to ownyouremail.io and ownyourpost.io (`family-*.jpg`), and before/after pairs.

## 9. The family

| Product | Accent | Notes |
|---|---|---|
| Own Your Email (ownyouremail.io) | Yellow `#ffd43b` | The site's direct sibling: same CSS rules, warm canvas, highlighted hero phrase, black-outlined buttons and screenshot |
| Own Your Post (ownyourpost.io) | Blue `#2f52f5` | Same flat, black-outlined cards and buttons; Geist font, left-aligned hero with a product card |
| Own Your Underwriting | Teal `#006778` + gold `#d7a22a` + black `#101820` | This file |

What stays the same across the family: warm off-white canvas, ink near-black text, bold tight headings, 14px radius, 1px even borders, chunky outlined buttons, no shadows, no outside fonts, plain words. What changes: the accent colors and the logo tile.
