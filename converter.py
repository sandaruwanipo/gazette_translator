#!/usr/bin/env python3
"""NIPO Gazette Translator V1.1.1 — loopback-only legacy Word converter.

Uses installed Microsoft Word (Windows) or LibreOffice. No third-party Python
dependencies, network upload, arbitrary filesystem access, or shell commands
constructed from the document contents.
"""
import argparse
import http.server
import json
import io
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import threading
import webbrowser
import zipfile

VERSION = "1.1.1"
ROOT = Path(__file__).resolve().parent
DEFAULT_PORT = 54879
MAX_INPUT = 30 * 1024 * 1024
MAX_OUTPUT = 100 * 1024 * 1024
MAX_EXPANDED = 180 * 1024 * 1024
OLE = bytes.fromhex("D0CF11E0A1B11AE1")
MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
HOSTED_ORIGIN = "https://sandaruwanipo.github.io"
CONVERSION_LOCK = threading.Lock()

class ConversionError(Exception):
    pass

def find_soffice(explicit=None):
    if explicit:
        candidate = Path(explicit).expanduser()
        return str(candidate.resolve()) if candidate.is_file() else None
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for root in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)")):
        if root:
            p = Path(root) / "LibreOffice" / "program" / "soffice.exe"
            if p.is_file():
                return str(p)
    mac = Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    if mac.is_file():
        return str(mac)
    return None

def normalize_docx(source):
    """Rewrite only the ZIP container; all uncompressed OOXML part bytes survive."""
    output = io.BytesIO()
    try:
        with zipfile.ZipFile(source) as z:
            infos = z.infolist()
            names = {i.filename for i in infos}
            if len(names) != len(infos):
                raise ConversionError("Word package contains duplicate entries.")
            if "word/document.xml" not in names or "[Content_Types].xml" not in names:
                raise ConversionError("The ZIP does not contain an editable Word document.")
            if sum(i.file_size for i in infos) > MAX_EXPANDED:
                raise ConversionError("The Word package exceeds the processing limit.")
            if any(i.file_size > MAX_OUTPUT for i in infos):
                raise ConversionError("The document contains a large embedded object.")
            if any(n.lower().endswith("vbaproject.bin") for n in names):
                raise ConversionError("The package contains macros and was not imported.")
            with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6, allowZip64=False) as new:
                for info in infos:
                    if info.flag_bits & 1:
                        raise ConversionError("The Word package is encrypted.")
                    # Reading verifies CRC for each original part. Never rewrite
                    # any XML or media content in this normalization step.
                    part = z.read(info)
                    new.writestr(info.filename, part)
            media = len([n for n in names if n.startswith("word/media/") and not n.endswith("/")])
    except (zipfile.BadZipFile, NotImplementedError, RuntimeError, zipfile.LargeZipFile) as exc:
        raise ConversionError("Word ZIP container cannot be read: " + str(exc)) from exc
    data = output.getvalue()
    if not data or len(data) > MAX_OUTPUT:
        raise ConversionError("The normalized Word file exceeds the size limit.")
    return data, media

def validate_docx(path):
    if not path.is_file() or not path.stat().st_size:
        raise ConversionError("The conversion did not produce a Word document.")
    if path.stat().st_size > MAX_OUTPUT:
        raise ConversionError("The converted document is too large. Split the English source into smaller files.")
    return normalize_docx(path)

def run_engine(name, src, dest, soffice):
    if name == "word":
        if os.name != "nt":
            raise ConversionError("Microsoft Word automation is available only on Windows.")
        powershell = shutil.which("powershell.exe")
        if not powershell:
            raise ConversionError("Windows PowerShell was not found.")
        # Run the bundled, fixed automation commands without changing
        # any execution-policy setting. File paths are supplied via environment.
        script = (ROOT / "convert_word.ps1").read_text(encoding="utf-8")
        cmd = [powershell, "-NoProfile", "-NonInteractive", "-Command", script]
    elif name == "libreoffice":
        if not soffice:
            raise ConversionError("LibreOffice was not found on this computer.")
        profile = src.parent / "lo-profile"
        user_profile = profile / "user"
        user_profile.mkdir(parents=True, exist_ok=True)
        (user_profile / "registrymodifications.xcu").write_text(
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<oor:items xmlns:oor="http://openoffice.org/2001/registry">'
            '<item oor:path="/org.openoffice.Office.Common/Security/Scripting">'
            '<prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop>'
            '</item></oor:items>', encoding="utf-8")
        cmd = [soffice, "-env:UserInstallation=" + profile.as_uri(), "--headless",
               "--nologo", "--nodefault", "--norestore", "--convert-to",
               "docx:Office Open XML Text", "--outdir", str(src.parent), str(src)]
    else:
        raise ConversionError("Unknown conversion engine.")
    try:
        result = subprocess.run(cmd, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                                stderr=subprocess.PIPE, timeout=150, check=False,
                                env={**os.environ, "NIPO_WORD_INPUT": str(src), "NIPO_WORD_OUTPUT": str(dest)},
                                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except subprocess.TimeoutExpired:
        raise ConversionError("The local converter timed out. Close any Word password or repair dialog and retry.")
    except OSError:
        raise ConversionError("The selected local Word converter could not be started.")
    if result.returncode != 0:
        raise ConversionError(("Microsoft Word" if name == "word" else "LibreOffice") +
                              " could not read or convert this legacy file. Is it protected, damaged, or unsupported?")
    return validate_docx(dest)

def convert(data, engine, soffice):
    if len(data) > MAX_INPUT:
        raise ConversionError("File exceeds the 30 MB upload limit.")
    if data.startswith(b"PK\x03\x04"):
        normalized, media = normalize_docx(io.BytesIO(data))
        return normalized, "zip-normalizer", media
    rtf = data[:64].lstrip(b"\xef\xbb\xbf \t\r\n").startswith(b"{\\rtf")
    if not data.startswith(OLE) and not rtf:
        raise ConversionError("File signature does not identify an editable Word .doc/.docx or RTF document. It may have been renamed or downloaded incorrectly.")
    choices = (["word", "libreoffice"] if os.name == "nt" else ["libreoffice"]) if engine == "auto" else [engine]
    errors = []
    with tempfile.TemporaryDirectory(prefix="nipo-gazette-") as tmp:
        root = Path(tmp)
        src, dest = root / ("source.rtf" if rtf else "source.doc"), root / "source.docx"
        src.write_bytes(data)
        for candidate in choices:
            if dest.exists():
                dest.unlink()
            try:
                normalized, media_count = run_engine(candidate, src, dest, soffice)
                return normalized, candidate, media_count
            except (ConversionError, OSError, zipfile.BadZipFile) as exc:
                errors.append(str(exc))
    raise ConversionError(" ".join(errors) + " Use a readable Word document and ensure Microsoft Word or LibreOffice is installed.")

class Server(http.server.ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = True

class Handler(http.server.BaseHTTPRequestHandler):
    server_version = "NIPO-Gazette/1.1.1"
    protocol_version = "HTTP/1.0"
    def log_message(self, fmt, *args):
        # No document names, contents, or API secrets in server logs.
        pass

    def permitted_host(self):
        port = self.server.server_port
        return self.headers.get("Host", "") in {f"127.0.0.1:{port}", f"localhost:{port}"}

    def permitted_origin(self):
        return self.headers.get("Origin", "") in self.server.origins

    def send_data(self, status, body, mime, *, extra=None, cors=False):
        self.send_response(status)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("X-Frame-Options", "DENY")
        if cors and self.permitted_origin():
            self.send_header("Access-Control-Allow-Origin", self.headers["Origin"])
            self.send_header("Vary", "Origin")
            self.send_header("Access-Control-Expose-Headers", "X-NIPO-Engine, X-NIPO-Media")
        for k, v in (extra or {}).items():
            self.send_header(k, str(v))
        self.end_headers()
        if body:
            try:
                self.wfile.write(body)
            except (BrokenPipeError, ConnectionResetError):
                pass

    def json(self, status, value, cors=False):
        self.send_data(status, json.dumps(value).encode("utf-8"),
                       "application/json; charset=utf-8", cors=cors)

    def do_OPTIONS(self):
        if (not self.permitted_host() or not self.permitted_origin() or
                self.path not in ("/api/health", "/api/convert")):
            self.json(403, {"error": "Origin not permitted"})
            return
        method = self.headers.get("Access-Control-Request-Method", "")
        if method not in ("GET", "POST"):
            self.json(405, {"error": "Method not permitted"}, True)
            return
        self.send_data(204, b"", "text/plain", cors=True, extra={
            "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
            "Access-Control-Allow-Headers": "Content-Type, X-NIPO-Converter",
            "Access-Control-Allow-Private-Network": "true",
            "Access-Control-Max-Age": "300",
        })

    def do_GET(self):
        if not self.permitted_host():
            self.json(403, {"error": "Loopback host required"})
            return
        if self.path == "/api/health":
            if self.headers.get("Origin") and not self.permitted_origin():
                self.json(403, {"error": "Origin not permitted"})
                return
            if self.server.engine == "word":
                ready = os.name == "nt"
            elif self.server.engine == "libreoffice":
                ready = bool(self.server.soffice)
            else:
                ready = os.name == "nt" or bool(self.server.soffice)
            self.json(200, {"service": "nipo-gazette-converter", "version": VERSION,
                            "ready": ready, "engine": self.server.engine,
                            "libreoffice_detected": bool(self.server.soffice),
                            "word_candidate": os.name == "nt"}, True)
            return
        # Only explicitly listed frontend assets are served; no directory listing
        # or access to uploaded documents, scripts, temporary files or backups.
        assets = {"/": ("index.html", "text/html; charset=utf-8"),
                  "/index.html": ("index.html", "text/html; charset=utf-8"),
                  "/style.css": ("style.css", "text/css; charset=utf-8"),
                  "/app.js": ("app.js", "application/javascript; charset=utf-8"),
                  "/zip.js": ("zip.js", "application/javascript; charset=utf-8")}
        asset = assets.get(self.path.split("?", 1)[0])
        if not asset:
            self.json(404, {"error": "Not found"})
            return
        self.send_data(200, (ROOT / asset[0]).read_bytes(), asset[1])

    def do_POST(self):
        if not self.permitted_host() or not self.permitted_origin():
            self.json(403, {"error": "Only the local workspace or approved GitHub origin may convert a document."})
            return
        if self.path != "/api/convert":
            self.json(404, {"error": "Not found"}, True)
            return
        if self.headers.get("X-NIPO-Converter") != VERSION or self.headers.get("Content-Type", "").split(";")[0] != "application/octet-stream":
            self.json(415, {"error": "Unexpected conversion request."}, True)
            return
        if self.headers.get("Transfer-Encoding"):
            self.json(400, {"error": "A fixed upload size is required."}, True)
            return
        try:
            length = int(self.headers.get("Content-Length", ""))
        except ValueError:
            self.json(411, {"error": "Missing upload size."}, True)
            return
        if not 0 < length <= MAX_INPUT:
            self.json(413, {"error": "File must be between 1 byte and 30 MB."}, True)
            return
        if not CONVERSION_LOCK.acquire(blocking=False):
            self.json(409, {"error": "Another document is being converted. Please wait and retry."}, True)
            return
        try:
            self.connection.settimeout(60)
            data = self.rfile.read(length)
            if len(data) != length:
                raise ConversionError("Upload was interrupted. Retry the original document.")
            output, engine, media = convert(data, self.server.engine, self.server.soffice)
            self.send_data(200, output, MIME, cors=True, extra={
                "X-NIPO-Engine": engine, "X-NIPO-Media": media,
                "Content-Disposition": 'attachment; filename="converted.docx"'})
        except ConversionError as exc:
            self.json(422, {"error": str(exc)}, True)
        except (OSError, zipfile.BadZipFile):
            self.json(422, {"error": "The conversion could not be completed. Check the input document and local converter."}, True)
        finally:
            CONVERSION_LOCK.release()

def main():
    parser = argparse.ArgumentParser(description="NIPO local Word conversion and translation workspace")
    parser.add_argument("--port", type=int, default=DEFAULT_PORT)
    parser.add_argument("--engine", choices=["auto", "word", "libreoffice"], default="auto")
    parser.add_argument("--soffice", help="Optional absolute path to installed LibreOffice executable")
    parser.add_argument("--no-browser", action="store_true")
    args = parser.parse_args()
    if not 1024 <= args.port <= 65535:
        parser.error("Port must be 1024–65535")
    try:
        server = Server(("127.0.0.1", args.port), Handler)
    except OSError:
        print("The local workspace port is already in use. Close the other converter window and retry.", file=sys.stderr)
        sys.exit(1)
    server.engine = args.engine
    server.soffice = find_soffice(args.soffice)
    url = f"http://127.0.0.1:{args.port}"
    server.origins = {url, f"http://localhost:{args.port}", HOSTED_ORIGIN}
    print("NIPO Gazette Translator V1.1.1", flush=True)
    print("Local workspace:", url)
    print("Converter:", args.engine, "| LibreOffice detected:", bool(server.soffice))
    print("Keep this window open. Press Ctrl+C to stop the local workspace.")
    if os.name != "nt" and not server.soffice:
        print("No legacy conversion engine found. Install LibreOffice or use .docx.")
    if not args.no_browser:
        threading.Timer(0.5, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()

if __name__ == "__main__":
    main()
