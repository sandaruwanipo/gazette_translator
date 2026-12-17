NIPO Gazette Translator — Version 1.0
====================================
A private/local working tool for English-to-Sinhala/Tamil trademark gazette notices.

QUICK START
1. Open index.html (or the standalone NIPO_Gazette_Translator.html) in a modern Chrome or Edge browser.
2. Legacy .doc: open in Microsoft Word, Save As > Word Document (*.docx).
3. Upload the English .docx. The webpage works on the original Word package in browser memory.
4. Select a batch. Either use ChatGPT-assisted copy/paste (copy the prompt, paste into ChatGPT if authorized, then import the returned JSON) or API mode with your own authorized OpenAI API key. API billing is separate and API availability depends on your account/model/network. Key is not persisted by the page.
5. Compare each source field with editable Sinhala and Tamil drafts. Correct any errors, check the original mark artwork in Word, and mark the notice reviewed.
6. Confirm both manual checks, then download the two editable Word documents.
7. Save Review Progress as JSON if you need to stop work. Restore it only with the same source document.

IMPORTANT
Please manually check ALL numbers and other particulars prior to publication, including mark numbers, dates, Nice classes, priority information, goods/services, names, addresses, conditions/remarks, and trademark images. Language output is a draft and not certified; Sinhala and Tamil grammar should be reviewed by qualified NIPO staff. Original images and other Word package entries are preserved; translated text can reflow, and page breaks/fonts should be checked in Word. Legacy .doc must be converted before upload. Image types such as EMF/WMF may not appear in webpage previews but remain in the Word package.

Privacy: The uploaded file stays in browser memory. ChatGPT-assisted mode does not automatically send any source text; you decide whether to share it. API mode sends the chosen fields directly to OpenAI only after your explicit confirmation. Never enter someone else's API key. Do not upload or send official files unless authorized by NIPO. Close the page to clear in-memory document and key.

GITHUB PAGES
Extract the ZIP. Upload index.html, style.css, app.js and zip.js to the repository root. Enable GitHub Pages from that branch's root. This is a static site; no build command or backend is required. If publishing a public site, do not add actual working source documents or review JSON files to the repository.

TESTING
ZIP package round-trip verified on both of the provided converted .docx documents (embedded file contents unchanged). Browser demo verified: numeric mismatch flagged; manual review required; both exported Word documents opened and retained sample mark number and receipt date. Live API and a complete batch of confidential records were not tested, as no API key or browser upload authorization was supplied.
