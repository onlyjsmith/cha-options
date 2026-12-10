# La Châtaigneraie route map: Years 10 to 13

An unofficial, parent-made guide to the options choice made in Year 9, and where it leads through Years 10–11 and 12–13, at La Châtaigneraie (Ecolint). It replaces the school's [options site](https://sites.google.com/ecolint.ch/cha-sec-options/home), which spreads the same information across 55 pages and about 60 documents, with one interactive page.

Live page: https://onlyjsmith.github.io/cha-options/

## What's on the page

- **Overview**: the one big decision (anglophone IGCSE → IB, or francophone Swiss Maturité) and the two routes side by side.
- **Route map**: a two-line "train map" from Year 9 to after school. Tap a station to see what is decided there, who decides it, and what stays open.
- **Goals & timetables**: pick a goal (Swiss university, UK, medicine, arts…) to see the school's advice and a sample Year 10–11 timetable you can change.
- **Questions & contacts**: things the site doesn't answer, and who to ask.

## Files

- `index.html`: the page, a complete standalone HTML document. Open it directly in a browser, or publish it as is.
- `scratch/` (git-ignored): the downloaded school pages and documents, extracted text, and test copies. Useful text files: `guide.txt` (Tertiary Guidance Booklet), `y9ang.txt` (anglophone brochure), `1a6Slw3el1lcKFjOtmyTLNdUmUFtyVAdY.txt` (Maturité brochure), `ibbro.txt` (IB options brochure), `y9faqs.txt` and `fr.txt` (subject FAQs). `idmap.txt` maps each document ID to the site page it came from.

## Caveats

- Compiled in December 2026 from the 2026/27 options site. Where the page and the school disagree, the school is right.
- The sample timetables are examples built from the school's guidance, not school-published timetables.
- Open questions not answered anywhere on the site: the Year 9 form deadline; whether students can switch between the Maturité and the IB later; who can take the Bilingual Maturité; whether a beginner can start German or Italian on the Maturité.

## Hosting

Published with GitHub Pages from the `main` branch root: https://onlyjsmith.github.io/cha-options/ . Every push to `main` updates the live page within a minute or two.

## Future

- **Year 11 guide (IB / Maturité choices).** Same approach as Year 9: download the school's Y11 options pages and brochures into `scratch/`, then build one standalone page. Decide between a sibling repo (e.g. `cha-options-y11`) and a subfolder here (`/y11/index.html`, with this page moving to `/y9/` and a small landing page at the root). A subfolder keeps one URL and shared styling; prefer it if the two pages end up sharing a lot.
- **University guidance.** Too open-ended for a fixed page: the questions depend on the student (country, course, grades, finances). Better as an AI chat interface grounded in the school's Tertiary Guidance Booklet (`scratch/guide.txt`) and official admissions sources, with answers that cite their source and point back to the school's university counsellors. GitHub Pages only serves static files, so this needs a backend to hold the API key (e.g. a small serverless function), or a hosted artifact with a built-in model, rather than a key in the page.
- **Keeping it current.** Each school year, re-download the options site, diff the extracted text against last year's, and update dates, subjects and contacts.
