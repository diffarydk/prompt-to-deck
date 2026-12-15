# ART DIRECTION & PRODUCTION SPEC
## "Discover Telkom University & Computer Engineering"

**Deliverable:** `output/telkom_university_computer_engineering.pptx` (5 slides, 16:9, 13.333 × 7.5 in)
**Base file:** `output/telkom_university_computer_engineering_base.pptx`
**Language:** English (all slide content)

---

## 1. NARRATIVE

**Audience:** prospective undergraduate students (and their parents) at an admission briefing.
**Purpose:** introduce Telkom University as an institution, then zoom into the Faculty of Electrical
Engineering and the S1 Computer Engineering study program, and close with real impact + career paths.
**Main argument:** *Telkom University is a research-and-entrepreneurial campus; inside its largest and
oldest faculty, Computer Engineering is the program where hardware, software and networks become one
engineering discipline — and its graduates build things that reach real communities.*

**Progression**
1. **Discover** — who the university is (identity, scale, ambition).
2. **Campus, Innovation & Future** — what it feels like to live and build there.
3. **Faculty of Electrical Engineering** — where the program sits inside the institution.
4. **Discover Computer Engineering** — what the discipline actually is (hardware ↔ software ↔ network).
5. **Build the Future** — proof it works in the real world + where graduates go + the next step.

**Takeaway:** "Computer Engineering at FTE Telkom University is where I should build my future."

**Opening strategy:** cinematic hero of the real campus landmark, oversized light-weight display type,
three scale numbers. **Closing strategy:** real project photographs + concrete CTA (admission portal).

---

## 2. VISUAL IDENTITY

### P1 — Color foundation
| Role | HEX | Usage |
|---|---|---|
| Dominant surface (dark) | `#0A1322` (INK) | Slides 1, 2, 4, 5 background |
| Secondary surface (dark) | `#14233A` | panels, diagram containers |
| Node surface (dark) | `#1E2F4A` | diagram nodes |
| Hairline on dark | `#2A3B55` | rules, connectors |
| Dominant surface (light) | `#F5F7FA` (PAPER) | Slide 3 background |
| Panel on light | `#FFFFFF` | Slide 3 diagram container |
| Hairline on light | `#D8DEE8` | rules on slide 3 |
| **Accent (one job)** | `#ED3136` | **Tel-U red — marks the Computer Engineering subject and the signal/node motif only** |
| Structural secondary | `#0075BE` | FTE blue, used only on slide 3 for the faculty structure |
| Text on dark | `#FFFFFF` / muted `#9FB0C6` | |
| Text on light | `#0A1322` / muted `#5A6B82` | |

`#ED3136` is sampled directly from the official Telkom University logo. `#0075BE` is sampled from the
official FTE logo. No other colours. No gradients as surfaces (the hero photo carries a baked cinematic
navy gradient — that is image treatment, not a background gradient).

### P2 — Typography
Exactly two families, both installed on this machine:
- **Display:** `Segoe UI Light` — slide headlines, hero numbers. Tight line spacing (0.92–1.0).
- **Emphasis / labels:** `Segoe UI Semibold` — uppercase eyebrows, node titles, the accent word in a headline.
- **Body:** `Segoe UI` — paragraphs and captions.

Size scale: Display 54 / 34 / 32 / 30 pt · Sub 20 pt · Body 12.5–14 pt · Label 10–11 pt · Caption 9.5–10 pt.
Letter-spacing: uppercase labels get `spc="200"` (2 pt) on the run properties.

### P3 — Accent job
**The red accent marks only (a) the Computer Engineering subject and (b) the moving signal node.**
Everything else is neutral. This is what makes the deck's argument visible.

### P4 — Signature motif
**The node line:** a hairline rule that starts with a solid red dot (0.09–0.22 in).
It appears on every slide, always in a different form:
- Slide 1: short red-dotted rule above the title.
- Slide 2: three vertical facet rows, each led by a red dot.
- Slide 3: the red program chip inside the faculty map (the morph subject).
- Slide 4: the red signal dot travelling the connector network.
- Slide 5: the red dot travelling the impact line under the project photographs.

### P5 — Diagram & chart treatment
No charts (the deck carries no quantitative series). Diagrams are flat, hairline-based, no shadows,
no rounded "card" grids; nodes are plain rectangles with 1 pt hairlines, labels directly on elements.

### P6 — Banned
Centred-everything · icon rows · stock gradients · drop shadows on text · bullet lists ·
uniform card grids · clip art · more than one accent · decorative animation.

---

## 3. ASSETS (already prepared, do not re-crop)

`workspace/final_assets/`
| File | Source | Use |
|---|---|---|
| `s1_hero.jpg` (2048×600) | telkomuniversity.ac.id campus photo, cinematic navy treatment | Slide 1 hero band |
| `s2_pendopo.jpg` (1450×660) | telkomuniversity.ac.id "Social Room" facility page | Slide 2 main image |
| `s2_main.jpg` (1840×1150) | telkomuniversity.ac.id "Dormitory" facility page | Slide 2 secondary image |
| `s3_fte_building.jpg` (1092×654) | telkomuniversity.ac.id FTE faculty page | Slide 3 photo |
| `s5_cctv.jpg` (1920×1440) | bce.telkomuniversity.ac.id news, AI CCTV handover | Slide 5 project A |
| `s5_iot.jpg` (1104×828) | bce.telkomuniversity.ac.id news, IoT sieve filter | Slide 5 project B |
| `s5_rfid.jpg` (1836×1374) | bce.telkomuniversity.ac.id news, RFID school library | Slide 5 project C |
| `workspace/assets/telu_logo.png` (140×52) | official Tel-U logo | Slide 1 only, on a white chip |

All photographs are official Telkom University / S1 Teknik Komputer website images. Credit them in the
speaker notes of the slide that uses them.

---

## 4. SLIDE-BY-SLIDE DESIGN

Coordinates are inches on a 13.333 × 7.5 in canvas. Left margin 0.85 in.
All shapes must be given the exact names listed. `!!MORPH_*` names are mandatory.

### SLIDE 1 — Discover Telkom University
Type: Cover · Layout: hero image band + oversized type below · Surface: INK

| Shape name | Type | Position (x, y, w, h) | Spec |
|---|---|---|---|
| `S01_BG` | rectangle, fill INK, no line | 0, 0, 13.333, 7.5 | background |
| `!!MORPH_HERO` | picture `s1_hero.jpg` | 0, 0, 13.333, 3.90 | no crop (source ratio 3.413 ≈ frame 3.418) |
| `S01_LOGOCHIP` | rectangle, fill `#FFFFFF`, no line | 11.20, 0.42, 1.60, 0.56 | white chip |
| `S01_LOGO` | picture `telu_logo.png` | 11.38, 0.53, 1.24, 0.35 | centred inside chip |
| `!!MORPH_EYEBROW` | text box | 0.85, 0.55, 7.0, 0.32 | `TELKOM UNIVERSITY · BANDUNG, INDONESIA` — Segoe UI Semibold 11 pt, `#FFFFFF`, spc 200, left |
| `S01_RULE` | group: red dot (0.12 in) + hairline | dot at 0.85, 4.06; line 1.02→2.20 at y=4.12 | `#ED3136` dot, `#2A3B55` 1 pt line |
| `S01_TITLE` | text box, 2 paragraphs | 0.85, 4.30, 7.60, 1.85 | P1 `Discover` Segoe UI Light 54 pt white · P2 `Telkom University` Segoe UI Semibold 54 pt white. Line spacing 0.95, space-before 0 |
| `S01_SUB` | text box | 0.85, 6.28, 6.90, 0.80 | `A place to learn, grow, and create the future — a research and entrepreneurial university in the heart of Bandung.` Segoe UI 14 pt `#9FB0C6`, line spacing 1.35 |
| `S01_STATS` | group | 9.05, 4.30, 3.45, 2.55 | three rows, each = number (Segoe UI Light 30 pt white) + label (Segoe UI Semibold 9.5 pt `#9FB0C6`, spc 150, uppercase), separated by 1 pt hairlines `#2A3B55`. Rows: `2013` / `ESTABLISHED IN BANDUNG` · `41,687` / `ACTIVE STUDENTS` · `87` / `STUDY PROGRAMS · 8 FACULTIES` |
| `S01_FOOT` | text box | 0.85, 7.05, 6.0, 0.25 | `UNDERGRADUATE ADMISSION BRIEFING` Segoe UI Semibold 9 pt `#5A6B82` spc 200 |

Static: everything except `S01_TITLE`, `S01_SUB`, `S01_STATS`.
Transition: **none**.

### SLIDE 2 — Campus, Innovation & Future
Type: Content / magazine spread · Layout: large image left, text column right · Surface: INK

| Shape name | Type | Position | Spec |
|---|---|---|---|
| `S02_BG` | rectangle INK | 0, 0, 13.333, 7.5 | |
| `!!MORPH_EYEBROW` | text box | 0.85, 0.55, 7.0, 0.32 | `02 — CAMPUS, INNOVATION & FUTURE` — same style as slide 1 eyebrow |
| `!!MORPH_HERO` | picture `s2_pendopo.jpg` | 0.85, 1.45, 6.35, 4.55 | **crop left/right 17.5 % each** to fill the frame (source ratio 2.197, frame ratio 1.396) |
| `S02_SMALLIMG` | picture `s2_main.jpg` | 4.85, 4.85, 2.55, 1.55 | crop to fill (source 1.6, frame 1.645 → crop top/bottom 1.4 %) |
| `S02_CAPTION` | text box | 0.85, 6.18, 6.35, 0.30 | `Campus green space and social areas — one of the social spaces spread across the campus.` Segoe UI 10 pt `#9FB0C6` |
| `S02_HEADLINE` | text box | 7.75, 1.40, 4.75, 1.65 | `A campus built for building things.` Segoe UI Light 32 pt white, line spacing 1.0 |
| `S02_BODY` | text box | 7.75, 3.20, 4.75, 0.85 | `A 55-hectare campus in Bandung where classrooms, research labs and student life sit inside one walkable ecosystem.` Segoe UI 12.5 pt `#9FB0C6`, line spacing 1.35 |
| `S02_FACETS` | group | 7.75, 4.20, 4.75, 2.10 | three rows separated by 1 pt hairlines `#2A3B55`; each row = red dot (0.10 in) + label (Segoe UI Semibold 10 pt white, spc 150, uppercase) + detail (Segoe UI 11 pt `#9FB0C6`):<br>· `LEARN` — `Open Library · 129,575 titles`<br>· `BUILD` — `36 Centers of Excellence · 3 PUI-PT · Bandung Techno Park`<br>· `LIVE` — `18 dormitory buildings · electric campus shuttle` |
| `S02_FOOT` | text box | 0.85, 7.05, 8.0, 0.25 | `TELKOM UNIVERSITY · BANDUNG` Segoe UI Semibold 9 pt `#5A6B82` spc 200 |

Static: `S02_BG`, `!!MORPH_EYEBROW`, `!!MORPH_HERO`, `S02_CAPTION`, `S02_FOOT`.
Transition: **morph, 1.2 s** (from slide 1). Morph pairs: `!!MORPH_HERO`, `!!MORPH_EYEBROW`.

### SLIDE 3 — Faculty of Electrical Engineering
Type: Content / asymmetric two-column · Surface: **PAPER (light)** — the deck's single light slide

| Shape name | Type | Position | Spec |
|---|---|---|---|
| `S03_BG` | rectangle PAPER `#F5F7FA` | 0, 0, 13.333, 7.5 | |
| `S03_EYEBROW` | text box | 0.85, 0.55, 7.0, 0.32 | `03 — FACULTY OF ELECTRICAL ENGINEERING (FTE)` Segoe UI Semibold 11 pt `#5A6B82` spc 200 |
| `S03_HEADLINE` | text box | 0.85, 1.25, 5.00, 1.85 | `The largest and oldest faculty at Telkom University.` Segoe UI Light 32 pt `#0A1322`, line spacing 1.0 |
| `S03_BODY` | text box | 0.85, 3.25, 4.85, 1.35 | `FTE develops education, research and entrepreneurship in electrical and physics engineering, built on information technology — aiming for an internationally standard faculty.` Segoe UI 12.5 pt `#33475F`, line spacing 1.35 |
| `S03_PHOTO` | picture `s3_fte_building.jpg` | 0.85, 4.85, 4.85, 2.10 | crop to fill (source 1.670, frame 2.310 → crop top/bottom 13.9 % each, biased to keep the sign: crop_top 0.10, crop_bottom 0.18) |
| `S03_MAP` | group | 6.35, 1.20, 6.15, 5.05 | see map spec below |
| `S03_CAPTION` | text box | 6.35, 6.45, 6.15, 0.50 | `From Bachelor's to Doctoral — including programs at the Jakarta and Surabaya campuses.` Segoe UI 10.5 pt `#5A6B82` |
| `S03_FOOT` | text box | 0.85, 7.05, 8.0, 0.25 | `TELKOM UNIVERSITY · FACULTY OF ELECTRICAL ENGINEERING` Segoe UI Semibold 9 pt `#9AA6B8` spc 200 |

**`S03_MAP` group contents** (all inside a `#FFFFFF` rectangle with a 1 pt `#D8DEE8` border, x 6.35, y 1.20, w 6.15, h 5.05):
- Header text at (6.65, 1.48): `STUDY PROGRAMS` Segoe UI Semibold 10 pt `#5A6B82` spc 200.
- Sub-header at (6.65, 1.80): `BACHELOR (S1)` Segoe UI Semibold 9.5 pt `#0075BE` spc 150.
- Six S1 chips, 2 columns × 3 rows, each **2.70 × 0.62 in**, column x = 6.65 and 9.55, row y = 2.10, 2.85, 3.60. Chip = rectangle, fill `#F5F7FA`, 1 pt border `#D8DEE8`, text Segoe UI 11 pt `#0A1322`, left-aligned with 0.14 in inset, vertically centred:
  1. `S1 Electrical Engineering`
  2. `S1 Telecommunication Engineering`
  3. `S1 Engineering Physics`
  4. *(slot left empty — occupied by the top-level `!!MORPH_PRODI` chip)*
  5. `S1 Biomedical Engineering`
  6. `S1 Energy Systems Engineering`
- Divider hairline at y = 4.45 from x 6.65 to 12.20.
- Sub-header at (6.65, 4.60): `MASTER (S2) & DOCTORAL (S3)` Segoe UI Semibold 9.5 pt `#0075BE` spc 150.
- Two chips at y = 4.92, x = 6.65 and 9.55, each 2.70 × 0.62: `S2 Electrical Engineering`, `S3 Electrical Engineering`.
- Bottom note at (6.65, 5.72): `Four study programs hold IABEE international accreditation.` Segoe UI 10 pt `#5A6B82`.

**`!!MORPH_PRODI`** — **top-level shape, NOT inside `S03_MAP`**: rectangle, fill `#ED3136`, no line,
x = 9.55, y = 2.85, w = 2.70, h = 0.62, text `S1 Computer Engineering` Segoe UI Semibold 11 pt `#FFFFFF`,
left-aligned with 0.14 in inset, vertically centred.

Static: everything except `S03_HEADLINE`, `S03_BODY`, `S03_PHOTO`.
Transition: **fade**.

### SLIDE 4 — Discover Computer Engineering
Type: Diagram slide · Layout: text left, architecture diagram right · Surface: INK

| Shape name | Type | Position | Spec |
|---|---|---|---|
| `S04_BG` | rectangle INK | 0, 0, 13.333, 7.5 | |
| `S04_EYEBROW` | text box | 0.85, 0.55, 8.0, 0.32 | `04 — S1 COMPUTER ENGINEERING · BACHELOR OF ENGINEERING (S.T.)` Segoe UI Semibold 11 pt `#9FB0C6` spc 200 |
| `S04_HEADLINE` | text box | 0.85, 1.20, 5.20, 1.80 | `Where hardware and software become one system.` Segoe UI Light 32 pt white, line spacing 1.0 |
| `S04_BODY` | text box | 0.85, 3.15, 5.00, 1.30 | `Graduates are prepared to design, develop, integrate and manage modern computing systems — competent in hardware, software and computer system architecture.` Segoe UI 12.5 pt `#9FB0C6`, line spacing 1.35 |
| `S04_BADGES` | group | 0.85, 4.70, 5.00, 1.45 | two rows, each = red dot (0.10 in) + title (Segoe UI Semibold 11 pt white) + detail (Segoe UI 10.5 pt `#9FB0C6`):<br>· `BAN-PT "Unggul"` — `National accreditation, study program level`<br>· `IABEE` — `General Accredited, 2025` |
| `S04_LABS` | text box | 0.85, 6.35, 5.20, 0.55 | `Research laboratories — EvConn · i-SMILE · RnEST · Seculab · SEA` Segoe UI 10.5 pt `#9FB0C6` |
| `S04_FOOT` | text box | 0.85, 7.05, 8.0, 0.25 | `TELKOM UNIVERSITY · S1 COMPUTER ENGINEERING` Segoe UI Semibold 9 pt `#5A6B82` spc 200 |
| `S04_NODE_HW` | rectangle | 6.45, 1.50, 2.55, 1.50 | fill `#14233A`, 1 pt border `#2A3B55`; title `HARDWARE` Segoe UI Semibold 11 pt white spc 150; detail `Microprocessors · Sensors · Embedded systems` Segoe UI 10 pt `#9FB0C6` |
| `S04_NODE_SW` | rectangle | 10.05, 1.50, 2.55, 1.50 | same style; `SOFTWARE` / `Algorithms · Applications · Artificial intelligence` |
| `S04_NODE_NET` | rectangle | 8.25, 5.60, 2.90, 1.20 | same style; `NETWORK & IoT` / `Computer networks · IoT · Cloud` |
| `!!MORPH_PRODI` | rectangle | 8.45, 3.50, 2.50, 1.05 | fill `#ED3136`, no line; text `S1 Computer Engineering` Segoe UI Semibold 11 pt `#FFFFFF`, centred |
| `S04_LINK_HW` | straight connector | from (7.725, 3.00) to (8.45, 3.75) | 1.25 pt `#2A3B55`, no arrowhead |
| `S04_LINK_SW` | straight connector | from (11.325, 3.00) to (10.95, 3.75) | same |
| `S04_LINK_NET` | straight connector | from (9.70, 4.55) to (9.70, 5.60) | same |
| `S04_SIGNAL` | oval | **left 7.615, top 2.890, w 0.22, h 0.22** | fill `#ED3136`, no line. Its centre is (7.725, 3.00) — this is exactly the first point of the motion path. |

Static: everything except `S04_HEADLINE`, `S04_BODY`, `S04_BADGES`, `S04_SIGNAL`.
Transition: **morph, 1.2 s** (from slide 3). Morph pair: `!!MORPH_PRODI` only.

### SLIDE 5 — Build the Future with Computer Engineering
Type: Closing · Layout: project filmstrip left, careers + CTA right · Surface: INK

| Shape name | Type | Position | Spec |
|---|---|---|---|
| `S05_BG` | rectangle INK | 0, 0, 13.333, 7.5 | |
| `S05_EYEBROW` | text box | 0.85, 0.55, 7.0, 0.32 | `05 — BUILD THE FUTURE` Segoe UI Semibold 11 pt `#9FB0C6` spc 200 |
| `S05_HEADLINE` | text box | 0.85, 1.10, 7.60, 1.25 | `Build the future with Computer Engineering.` Segoe UI Light 34 pt white, line spacing 1.0 |
| `S05_APPS` | group | 0.85, 2.65, 7.45, 3.45 | three photo + caption pairs (see below) |
| `S05_RULE` | hairline | from (0.85, 6.55) to (8.25, 6.55) | 1 pt `#2A3B55` |
| `S05_SIGNAL` | oval | **left 0.850, top 6.440, w 0.22, h 0.22** | fill `#ED3136`, no line. Centre (0.96, 6.55) = first point of the motion path |
| `S05_CAREERS` | group | 8.80, 1.10, 3.70, 3.45 | header `WHERE GRADUATES GO` Segoe UI Semibold 10 pt `#9FB0C6` spc 200; three rows separated by hairlines, each = red dot + title (Segoe UI Semibold 12 pt white) + detail (Segoe UI 10.5 pt `#9FB0C6`):<br>· `Computer engineering professionals` — `Innovative solutions to engineering problems`<br>· `Researchers & further study` — `Lifelong learners who adapt to technology`<br>· `Technopreneurs in computing` — `Building ventures around their own innovations` |
| `S05_CTA` | group | 8.80, 4.85, 3.70, 2.05 | `Your future starts here.` Segoe UI Semibold 20 pt white; `Apply through the undergraduate admission portal` Segoe UI 11 pt `#9FB0C6`; a `#ED3136` rectangle (3.70 × 0.52 in) with `smb.telkomuniversity.ac.id` Segoe UI Semibold 11.5 pt white centred; below it `bce.telkomuniversity.ac.id` Segoe UI 10.5 pt `#9FB0C6` |
| `S05_FOOT` | text box | 0.85, 7.05, 8.5, 0.25 | `COMPUTER ENGINEERING · FACULTY OF ELECTRICAL ENGINEERING · TELKOM UNIVERSITY` Segoe UI Semibold 9 pt `#5A6B82` spc 200 |

**`S05_APPS` group contents** — three photographs at y = 2.65, height 2.20, with captions beneath
(Segoe UI 10 pt `#9FB0C6`, 2 lines max, at y = 4.95):
| Photo | x | w | source | caption |
|---|---|---|---|---|
| A | 0.85 | 2.70 | `s5_cctv.jpg` (crop to fill 1.227) | `AI-powered CCTV installed for a smart mosque security system` |
| B | 3.75 | 1.95 | `s5_iot.jpg` (crop to fill 0.886) | `IoT-based automatic sieve filter for aquaculture` |
| C | 5.90 | 2.35 | `s5_rfid.jpg` (crop to fill 1.068) | `RFID-integrated digital library system for a school` |

Under the captions, at y = 5.55, one line (Segoe UI Semibold 9.5 pt `#5A6B82`, spc 150):
`COMMUNITY SERVICE PROJECTS BY S1 COMPUTER ENGINEERING, 2026`

Static: everything except `S05_HEADLINE`, `S05_APPS`, `S05_CAREERS`, `S05_CTA`, `S05_SIGNAL`.
Transition: **fade**.

---

## 5. MOTION DIRECTION

- **Slide 1** — the cover holds still; only the type arrives. `S01_TITLE` fades on click, then
  `S01_SUB` and `S01_STATS` follow. Nothing else moves. Transition: none.
- **Slide 1 → 2** — **Morph**: the campus hero band travels and re-crops into the large campus image;
  the eyebrow slides into its new position. This is the "camera move" from the landmark to the campus.
- **Slide 2** — text column builds top-down: headline → body → facets → the small overlapping image.
- **Slide 3** — light, calm, static. Only headline, body and the faculty photo fade in.
- **Slide 3 → 4** — **Morph**: the red `S1 Computer Engineering` chip lifts out of the faculty map and
  becomes the core node of the architecture diagram. This is the argument of the deck made visible.
- **Slide 4** — headline → body → badges, then **on click** the red signal dot travels a custom motion
  path: hardware → core → software → network. It is the only moving object and it carries the meaning.
- **Slide 5** — headline → project filmstrip → careers → CTA, then **on click** the red signal dot
  runs the impact line beneath the projects.

Timings: fades 0.6–0.9 s, delays 0–0.1 s, morph 1.2 s, motion paths 2.8 s (slide 4) and 1.8 s (slide 5).

---

## 6. SPEAKER NOTES (mandatory, include source URLs)

- **Slide 1** — Telkom University, Bandung; opened 2013 through the merger of Politeknik Telkom,
  Institut Teknologi Telkom and Institut Manajemen Telkom (Kepmen 270/E/O/2013). Vision: National
  Excellence Entrepreneurial University based on SAFE AI by 2028. Motto "Creating the Future".
  Figures from telkomuniversity.ac.id/fakta-dan-angka (41,687 active students, 8 faculties, 87 study
  programs). Photo: telkomuniversity.ac.id.
- **Slide 2** — Campus area 55 Ha (telkomuniversity.ac.id/tentang). Open Library 129,575 titles
  (telkomuniversity.ac.id/fasilitas-kampus). 36 Centers of Excellence, 3 PUI-PT, 20 expert groups
  (telkomuniversity.ac.id/fakta-dan-angka). Bandung Techno Park. 18 dormitory buildings. TUC electric
  campus vehicles. Photos: telkomuniversity.ac.id/fasilitas-kampus.
- **Slide 3** — FTE is the largest and oldest faculty; vision and mission from
  telkomuniversity.ac.id/fakultas-teknik-elektro. Program list from the same page; IABEE-accredited
  programs per telkomuniversity.ac.id/en/school-of-electrical-engineering. Photo: same page.
- **Slide 4** — Graduate profile and accreditation from bce.telkomuniversity.ac.id/profil-prodi/profil-lulusan
  and bce.telkomuniversity.ac.id/profil-prodi/sejarah-singkat (BAN-PT "Unggul" SK
  13474/SK/BAN-PT/Akred/S/XII/2021; IABEE General Accredited 2025). Research laboratories from
  bce.telkomuniversity.ac.id/lab-riset.
- **Slide 5** — Projects from bce.telkomuniversity.ac.id news (2026): AI CCTV at Masjid Al-Quddus;
  IoT sieve filter at Pondok Pesantren Al Aziz; RFID digital library at Sekolah Binekas. Career paths
  from bce.telkomuniversity.ac.id/profil-prodi/profil-lulusan.

---

## 7. FACTUAL GUARDRAILS

Do not invent numbers, rankings, awards or facilities. Only the figures listed above may appear.
Do not name any other university. The faculty name is **Faculty of Electrical Engineering (FTE)** and
the program is **S1 Computer Engineering** (Bachelor of Engineering, S.T.), under FTE, Telkom University.
