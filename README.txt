NIPO GAZETTE TRANSLATOR — V1.1.1
==============================
English -> Sinhala and Tamil trademark gazette drafting workbench.
V1.1.1 fixes the Word-package import error reported after V1.1 deployment.
Actual document type is detected from its binary signature, not merely its
extension. Converted .doc/.rtf files are packaged into a standard ZIP
container with every OOXML part preserved. ZIP imports tolerate extra
trailing padding, and can be normalized locally if necessary. Asset URLs
include a version parameter to refresh old browser cache. Error messages
identify the file format, input size, conversion stage and output size.
Demo and Guide remain removed.

RECOMMENDED: USE THE LOCAL WORKSPACE ON WINDOWS
------------------------------------------------
1. Extract the entire ZIP to a folder on your computer.
2. Keep Python 3 installed. Install Microsoft Word (desktop) or LibreOffice.
   No extra Python libraries are required.
3. CLOSE ANY OLD V1.1 LAUNCHER FIRST. Double-click the new Start_NIPO_Gazette.bat. It starts the local helper on
   http://127.0.0.1:54879/ and opens the workspace in your web browser.
4. Keep that command window open while using the workbench. You can upload
   .doc and .docx directly. Legacy .doc files are automatically converted
   using Microsoft Word where available, with LibreOffice as a fallback.
   No manual Save As step is required.
5. Select batches; use ChatGPT-assisted prompt/JSON or authorized API mode.
   Review every Sinhala and Tamil field and any validation warning.
6. Mark each notice reviewed, confirm both mandatory manual checks, and
   download the editable Sinhala and Tamil .docx publication drafts.
7. Close the command window or press Ctrl+C to stop the local helper.

GITHUB PAGES (OPTIONAL)
-----------------------
Replace the existing repository's four frontend files:
  index.html, style.css, app.js, zip.js
Commit/push the changes and refresh the published page.
The .docx workflow works without the helper. For .doc use the extracted
local ZIP and start Start_NIPO_Gazette.bat on the same computer.
The default GitHub origin permitted by the helper is
https://sandaruwanipo.github.io. Use "Check connection" if needed.
Browser security settings may prevent access from hosted HTTPS to local
HTTP. In that case, use "Open local workspace" after starting the launcher;
this is the same interface and works without cross-origin browser access.
Do not disable browser security settings. Do not upload actual gazette
documents, progress JSON, passwords or API keys into GitHub.

HOW THE LEGACY CONVERTER WORKS
-----------------------------
The helper listens only on 127.0.0.1 (not a LAN or Internet interface).
It accepts genuine Word 97–2003 binary .doc files or RTF-based Word files up to 30 MB, and normalizes Word ZIP packages when requested. The actual content signature determines the processing method.
Original bytes are copied into a unique temporary working directory;
the converted macro-free .docx is returned directly to the browser.
Temporary files are deleted when the conversion ends under normal
operation. The source file is never overwritten. Conversion is local:
no legacy document is sent to a remote conversion service.
Microsoft Word automation disables macros and automatic link updates; a
fresh, isolated LibreOffice profile uses very high macro security.
Use trusted official source documents only; a damaged or encrypted
document may fail with an error. Images unsupported by browser preview
(e.g. EMF/WMF) must be checked inside Word after export.
The Word engine has not been run on an actual Windows system during this
build; the screenshot does not identify the exact failing binary payload. LibreOffice conversion was tested on both supplied English .doc
files. If your IT policy blocks Word automation, use LibreOffice or
contact office IT instead of changing security settings.

TROUBLESHOOTING
---------------
- Python is missing: install Python 3 from python.org with PATH enabled.
- Word/LibreOffice missing: install an approved office suite.
- "Local converter unavailable": launch the .bat and retry in the local
  workspace. Leave the launcher window open.
- Word automation blocked or no Word installed: install LibreOffice.
  You can explicitly use it by starting:
      python converter.py --engine libreoffice
  If LibreOffice is in a nonstandard folder:
      python converter.py --engine libreoffice --soffice "C:\Program Files\LibreOffice\program\soffice.exe"
- A conversion fails: verify the document is a readable, genuine .doc,
  not password-protected. You may use the previous workflow by opening
  the file in Word and saving it as .docx.
- API translation is optional and requires your own authorized API key and
  separate API billing. ChatGPT-assisted mode can be used without a key.
- Automatic translation sends only selected notice text to your provider
  after authorization. No whole Word files, logos or API keys are sent to
  GitHub. API keys are held only in the page session.

MANDATORY BEFORE PUBLICATION
-----------------------------
Manually check ALL numbers and other particulars: trademark/associated mark
numbers, dates, Nice classes, priority details, goods/services, applicant and
agent names and addresses, legal conditions/remarks and original mark images.
Review Sinhala and Tamil wording with qualified office staff.
The export preserves the converted Word package graphics, but a legacy
conversion and longer translated text can change layout and page breaks.
Always open both exported .docx files and compare with the English original.
Language outputs are working drafts, not certified translations.

TEST STATUS
-----------
Both supplied legacy files were converted through the local HTTP helper
using LibreOffice in a Linux test environment:
  L169 English.doc: 53 notices, 45 embedded media files, 53 graphic objects.
  TM M(OD) 39.doc: 57 notices, 46 embedded media files, 55 graphic objects.
For each file, all parsed mark numbers, media hashes, and graphic object
counts matched the earlier reference .docx conversion. This is a structural
check, not a guarantee of exact page appearance. The GitHub-origin CORS
preflight, invalid file rejection, blocked unapproved origin, and restricted
local asset serving were exercised. Windows Word automation, actual
GitHub-to-loopback browser permission behaviour and live AI calls have not
been tested. V1.1.1 also passed a server normalization test comparing every
OOXML part byte with the original and a JavaScript regression test for
padded ZIP archives and renamed legacy binaries. V1.0 demonstration/Guide controls and their code were removed.
