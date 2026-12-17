NIPO GAZETTE TRANSLATOR V1.3 — GEMINI EDITION
============================================

GITHUB UPDATE
Extract the ZIP. Add/replace all six site files in your existing
gazette_translator GitHub Pages repository root:
  index.html
  style.css
  app.js
  zip.js
  legacy-doc.js
  gazette-style.js (new — required)
Commit, wait for Pages to deploy, then Ctrl+F5. Check V1.3 in the footer.
No converter launcher, Python, ChatGPT window or manual prompt copying.

USE
1. Click Get Gemini API Key (Google AI Studio), create or obtain your
   own authorized key, and paste it in the password field.
2. Check connection. This lists compatible stable models, not an actual
   generation request or confirmation of free usage. Gemini 3.8 Flash is
   the initial model; available models and free-tier quotas vary by
   account, region, and time. Never assume access means no charges.
3. Review the authorization/data-use notice and confirm only if allowed.
4. Upload the original English .doc / .docx. The tested NIPO legacy Word
   files are read directly in the browser (including mislabeled .docx).
5. Click Translate all notices. The app submits smaller structured requests,
   preserves completed fields, reuses exact same fields and lets you stop.
   If quota is exhausted, resume later. Translate selected range for
   a smaller test or retry. There is no automatic paid-model fallback.
6. Review and edit both language fields. Resolve missing translations,
   number mismatches, quoted legal wording mismatches and script warnings.
7. Acknowledge the two mandatory manual verification reminders and download
   the separate Sinhala and Tamil .docx drafts. Review every notice manually
   before publication. The individual "Mark reviewed" control is optional
   tracking; export requires basic validation and acknowledgment, not
   one click per notice. Save review progress if you need to resume later.

REFERENCE STYLE
gazette-style.js uses the supplied complete English/Sinhala/Tamil Gazette
No. 2,513 (30 October 2026), Part I, Section III, using visually read and
Unicode-normalized headings and examples from the actual published
notices (including 289108, 289149, 289150 and 289407).
It fixes the eight field labels, provides standard sign-off phrases
and deterministic month/date translations, and follows the reference
Sinhala certification-date-before-office order when the original
paragraph structure is recognized; Tamil follows the office/date order.
The AI receives the bilingual terminology and sample disclaimers,
goods/services, identifiers, colour restrictions, associated-mark
remarks and formal Sri Lankan language instructions on every request.
The current English is authoritative, not the examples. No new
Gazette number, certification date or association number is invented.
Acting designation is retained when it occurs in the English source.
This is not model fine-tuning and cannot guarantee grammatical or legal
accuracy. An approved bilingual officer must verify translations.

PRIVACY AND API KEY
This is a per-user browser-key pilot for the existing static GitHub
Pages website. The key is entered by the officer, held only in browser
memory for the tab session and sent in the API header to Google.
It is not in the ZIP, local/session storage, saved review JSON or GitHub.
Do not share keys, put them into source code, or use a shared office
secret in browser code. Browser-side API keys are inspectable by the
browser/user and therefore unsuitable for production centralized
credentials. A centrally authorized deployment needs a secure
authenticated backend and approved service-side key.
Gemini receives the selected text and already published style samples,
not the Word package or embedded images. The free tier may use input
and output for product improvement and reviewers may see content.
Never send sensitive, confidential or personal information via unpaid
Gemini services. Use anonymized, non-sensitive test examples. Obtain
office authorization and appropriate paid data handling arrangements
for unpublished operational material. Restrict the key to the API
and use quota/billing limits; clear the key when finished.
https://aistudio.google.com/apikey
https://ai.google.dev/gemini-api/terms
https://aistudio.google.com/rate-limit

TESTS AND LIMITATIONS
Original NIPO legacy samples:
  L169 English.doc: 53 notices, 53 embedded images.
  TM M(OD) 39.doc: 57 notices, 55 embedded images (source notices
  262409 and 263995 contain no embedded image).
Regression tests in a JavaScript DOM test harness used simulated
Gemini responses (not actual translated text). Verified complete
document translation flow, selected ranges, malformed/missing JSON
rejection, quota errors, stop/resume, numeric warning and export
gating, preserved exact JPEG bytes and reference date order in both
exported DOCX files. Live browser/API connectivity, quota, and Sinhala/
Tamil output quality need testing using your own authorized key.
Legacy Word is rebuilt as editable A4 text with original artwork,
not an exact layout reproduction. Unusual legacy formats, encrypted
Office files, certain complex graphics and RTF may need genuine DOCX.
No hidden mock service or fake translation is included in this ZIP.
