#!/usr/bin/env python3
"""
Studio Pdf by Ardiggs
Konverter dokumen ke PDF tanpa mengubah isi asli file.
Mendukung mode komputer lokal (Windows/Mac/Linux + akses Wi-Fi studiopdf.local untuk iOS/Android)
serta mode deployment website publik (Docker / Render / Railway).
"""

import atexit
import json
import mimetypes
import os
import platform
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import urllib.parse
import uuid
import webbrowser
import zipfile
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
SESSION_DIR = Path(tempfile.mkdtemp(prefix="studiopdf_ardiggs_"))

CONVERTED_FILES: dict[str, dict] = {}
REGISTRY_LOCK = threading.Lock()
OFFICE_LOCK = threading.Lock()
ACTIVE_PORT = 8765
MDNS_HOST = "studiopdf.local"
MDNS_STATE: dict = {"zc": None, "active": False}

WORD_EXTS = {".doc", ".docx", ".rtf", ".odt"}
PPT_EXTS = {".ppt", ".pptx", ".odp"}
EXCEL_EXTS = {".xls", ".xlsx", ".ods", ".csv"}
TEXT_EXTS = {".txt"}
IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}
PDF_EXTS = {".pdf"}

SUPPORTED_EXTS = WORD_EXTS | PPT_EXTS | EXCEL_EXTS | TEXT_EXTS | IMAGE_EXTS | PDF_EXTS
MAX_FILE_SIZE_BYTES = 150 * 1024 * 1024  # 150 MB per file


def stop_mdns_service() -> None:
    zc = MDNS_STATE.get("zc")
    if zc is not None:
        try:
            zc.unregister_all_services()
            zc.close()
        except Exception:
            pass
        MDNS_STATE["zc"] = None
        MDNS_STATE["active"] = False


def cleanup_session() -> None:
    stop_mdns_service()
    shutil.rmtree(SESSION_DIR, ignore_errors=True)


atexit.register(cleanup_session)


def get_lan_ip() -> str | None:
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        if ip and not ip.startswith("127."):
            return ip
    except Exception:
        pass
    finally:
        s.close()
    return None


def start_mdns_service(lan_ip: str | None, port: int) -> bool:
    """Menyiarkan nama studiopdf.local di jaringan Wi-Fi lokal agar bisa diakses tanpa angka IP."""
    if not lan_ip:
        return False
    try:
        from zeroconf import ServiceInfo, Zeroconf  # type: ignore

        info = ServiceInfo(
            type_="_http._tcp.local.",
            name="Studio Pdf by Ardiggs._http._tcp.local.",
            addresses=[socket.inet_aton(lan_ip)],
            port=port,
            properties={"path": "/"},
            server=f"{MDNS_HOST}.",
        )
        zc = Zeroconf()
        zc.register_service(info)
        MDNS_STATE["zc"] = zc
        MDNS_STATE["active"] = True
        return True
    except Exception:
        MDNS_STATE["active"] = False
        return False


def find_libreoffice() -> str | None:
    candidates = [
        shutil.which("soffice"),
        shutil.which("libreoffice"),
    ]
    if platform.system() == "Windows":
        program_files = [
            os.environ.get("ProgramFiles", r"C:\Program Files"),
            os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"),
        ]
        for base in program_files:
            candidates.append(str(Path(base) / "LibreOffice" / "program" / "soffice.exe"))
    elif platform.system() == "Darwin":
        candidates.append("/Applications/LibreOffice.app/Contents/MacOS/soffice")

    for path in candidates:
        if path and Path(path).exists():
            return path
    return None


def check_ms_office_available() -> dict[str, bool]:
    result = {"word": False, "powerpoint": False, "excel": False}
    if platform.system() != "Windows":
        return result
    try:
        import winreg  # type: ignore

        prog_ids = {
            "word": "Word.Application",
            "powerpoint": "PowerPoint.Application",
            "excel": "Excel.Application",
        }
        for key, prog_id in prog_ids.items():
            try:
                with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog_id):
                    result[key] = True
            except OSError:
                result[key] = False
    except Exception:
        pass
    return result


def has_pywin32() -> bool:
    if platform.system() != "Windows":
        return False
    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401

        return True
    except ImportError:
        return False


def has_module(name: str) -> bool:
    try:
        __import__(name)
        return True
    except ImportError:
        return False


def is_cloud_env() -> bool:
    return bool(
        os.environ.get("RENDER")
        or os.environ.get("RAILWAY_ENVIRONMENT")
        or os.environ.get("FLY_APP_NAME")
        or os.environ.get("STUDIOPDF_CLOUD") == "1"
    )


def get_engine_status() -> dict:
    lo_path = find_libreoffice()
    ms_apps = check_ms_office_available()
    pywin_ready = has_pywin32()
    ms_ready = pywin_ready and any(ms_apps.values())
    cloud = is_cloud_env()

    if ms_ready:
        primary = "Microsoft Office"
        if lo_path:
            detail = "Menggunakan Microsoft Office sebagai mesin utama dan LibreOffice sebagai cadangan."
        else:
            detail = "Menggunakan Microsoft Office bawaan Windows agar tata letak tetap identik."
    elif lo_path:
        primary = "LibreOffice"
        detail = "Menggunakan LibreOffice headless untuk menjaga struktur halaman dan font asli."
    else:
        primary = "Belum terdeteksi"
        detail = (
            "Microsoft Office (dengan pywin32) atau LibreOffice belum ditemukan. "
            "Konversi gambar tetap berjalan, tetapi file Word/PPTX/Excel memerlukan salah satu mesin tersebut."
        )

    lan_ip = None if cloud else get_lan_ip()
    lan_url = f"http://{lan_ip}:{ACTIVE_PORT}" if lan_ip else None
    mdns_url = f"http://{MDNS_HOST}:{ACTIVE_PORT}" if (not cloud and MDNS_STATE.get("active")) else None

    return {
        "os": platform.system(),
        "is_cloud": cloud,
        "lan_url": lan_url,
        "mdns_url": mdns_url,
        "primary_office_engine": primary,
        "detail": detail,
        "ms_office_apps": ms_apps,
        "ms_office_ready": ms_ready,
        "pywin32_installed": pywin_ready,
        "libreoffice_ready": bool(lo_path),
        "img2pdf_installed": has_module("img2pdf"),
        "pillow_installed": has_module("PIL"),
        "pypdf_installed": has_module("pypdf"),
        "supported_extensions": sorted(SUPPORTED_EXTS),
    }


def count_pdf_pages(pdf_path: Path) -> int | None:
    try:
        from pypdf import PdfReader

        reader = PdfReader(str(pdf_path))
        return len(reader.pages)
    except Exception:
        return None


def convert_with_ms_office(input_path: Path, output_pdf: Path, ext: str, excel_fit_width: bool) -> str:
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore

    with OFFICE_LOCK:
        pythoncom.CoInitialize()
        app = None
        doc = None
        try:
            abs_in = str(input_path.resolve())
            abs_out = str(output_pdf.resolve())

            if ext in WORD_EXTS:
                app = win32com.client.DispatchEx("Word.Application")
                app.Visible = False
                app.DisplayAlerts = 0
                doc = app.Documents.Open(abs_in, ReadOnly=True, AddToRecentFiles=False)
                doc.ExportAsFixedFormat(
                    OutputFileName=abs_out,
                    ExportFormat=17,
                    OpenAfterExport=False,
                    OptimizeFor=0,
                    BitmapMissingFonts=True,
                )
                return "Microsoft Word"

            if ext in PPT_EXTS:
                app = win32com.client.DispatchEx("PowerPoint.Application")
                doc = app.Presentations.Open(abs_in, ReadOnly=True, Untitled=False, WithWindow=False)
                doc.SaveAs(abs_out, 32)
                return "Microsoft PowerPoint"

            if ext in EXCEL_EXTS:
                app = win32com.client.DispatchEx("Excel.Application")
                app.Visible = False
                app.DisplayAlerts = False
                doc = app.Workbooks.Open(abs_in, ReadOnly=True)
                if excel_fit_width:
                    for sheet in doc.Worksheets:
                        try:
                            sheet.PageSetup.Zoom = False
                            sheet.PageSetup.FitToPagesWide = 1
                            sheet.PageSetup.FitToPagesTall = False
                        except Exception:
                            pass
                doc.ExportAsFixedFormat(0, abs_out)
                return "Microsoft Excel"

            raise RuntimeError(f"Format {ext} tidak ditangani oleh Microsoft Office COM.")
        finally:
            try:
                if doc is not None:
                    if ext in WORD_EXTS:
                        doc.Close(SaveChanges=0)
                    elif ext in EXCEL_EXTS:
                        doc.Close(SaveChanges=False)
                    else:
                        doc.Close()
            except Exception:
                pass
            try:
                if app is not None:
                    app.Quit()
            except Exception:
                pass
            pythoncom.CoUninitialize()


def convert_with_libreoffice(input_path: Path, output_dir: Path, ext: str) -> tuple[Path, str]:
    lo_bin = find_libreoffice()
    if not lo_bin:
        raise RuntimeError(
            "LibreOffice tidak ditemukan. Pasang LibreOffice atau Microsoft Office untuk mengonversi file dokumen."
        )

    with OFFICE_LOCK:
        with tempfile.TemporaryDirectory(prefix="lo_profile_") as profile_dir:
            profile_uri = Path(profile_dir).resolve().as_uri()
            cmd = [
                lo_bin,
                f"-env:UserInstallation={profile_uri}",
                "--headless",
                "--norestore",
                "--nodefault",
                "--nofirststartwizard",
                "--convert-to",
                "pdf",
                "--outdir",
                str(output_dir.resolve()),
                str(input_path.resolve()),
            ]
            env = os.environ.copy()
            if platform.system() != "Windows":
                env["HOME"] = "/tmp"
                env["TMPDIR"] = "/tmp"

            proc = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=90,
                env=env,
            )

            expected_pdf = output_dir / f"{input_path.stem}.pdf"
            if proc.returncode != 0 or not expected_pdf.exists() or expected_pdf.stat().st_size == 0:
                err_msg = (proc.stderr or proc.stdout or "").strip()
                raise RuntimeError(
                    f"LibreOffice gagal mengonversi {input_path.name}. Detail: {err_msg or 'kode keluar ' + str(proc.returncode)}"
                )
            return expected_pdf, "LibreOffice"


def convert_image_to_pdf(input_path: Path, output_pdf: Path) -> str:
    if has_module("img2pdf"):
        try:
            import img2pdf  # type: ignore

            with open(output_pdf, "wb") as f:
                f.write(img2pdf.convert(str(input_path)))
            if output_pdf.exists() and output_pdf.stat().st_size > 0:
                return "img2pdf (lossless)"
        except Exception:
            pass

    if not has_module("PIL"):
        raise RuntimeError(
            "Library Pillow belum terpasang. Jalankan 'pip install pillow' untuk mengonversi gambar ke PDF."
        )

    from PIL import Image, ImageOps

    with Image.open(input_path) as img:
        img = ImageOps.exif_transpose(img)
        if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
            background = Image.new("RGB", img.size, (255, 255, 255))
            rgba = img.convert("RGBA")
            background.paste(rgba, mask=rgba.split()[-1])
            final_img = background
        elif img.mode != "RGB":
            final_img = img.convert("RGB")
        else:
            final_img = img

        dpi = img.info.get("dpi", (150, 150))
        resolution = float(dpi[0]) if isinstance(dpi, tuple) and dpi and dpi[0] else 150.0
        final_img.save(output_pdf, "PDF", resolution=resolution)

    return "Pillow"


def sanitize_filename(name: str) -> str:
    base = Path(name).name.strip()
    if not base:
        return "dokumen"
    cleaned = "".join(ch for ch in base if ch not in '<>:"/\\|?*\x00')
    return cleaned.strip() or "dokumen"


def convert_single_file(raw_bytes: bytes, original_name: str, excel_fit_width: bool = False) -> dict:
    safe_name = sanitize_filename(original_name)
    ext = Path(safe_name).suffix.lower()
    if ext not in SUPPORTED_EXTS:
        raise ValueError(
            f"Format '{ext or 'tanpa ekstensi'}' belum didukung. Gunakan Word, PowerPoint, Excel, gambar, teks, atau PDF."
        )

    job_id = uuid.uuid4().hex[:12]
    job_dir = SESSION_DIR / job_id
    job_dir.mkdir(parents=True, exist_ok=True)

    in_path = job_dir / f"source{ext}"
    in_path.write_bytes(raw_bytes)

    pdf_display_name = f"{Path(safe_name).stem}.pdf"
    out_pdf = job_dir / "result.pdf"

    engine_used = ""

    if ext in PDF_EXTS:
        shutil.copy2(in_path, out_pdf)
        engine_used = "Salin langsung (sudah PDF)"
    elif ext in IMAGE_EXTS:
        engine_used = convert_image_to_pdf(in_path, out_pdf)
    elif ext in WORD_EXTS | PPT_EXTS | EXCEL_EXTS | TEXT_EXTS:
        ms_apps = check_ms_office_available()
        can_use_ms = has_pywin32() and (
            (ext in WORD_EXTS and ms_apps["word"])
            or (ext in PPT_EXTS and ms_apps["powerpoint"])
            or (ext in EXCEL_EXTS and ms_apps["excel"])
        )
        if can_use_ms:
            try:
                engine_used = convert_with_ms_office(in_path, out_pdf, ext, excel_fit_width)
            except Exception as ms_err:
                if find_libreoffice():
                    produced, engine_used = convert_with_libreoffice(in_path, job_dir, ext)
                    produced.replace(out_pdf)
                else:
                    raise RuntimeError(f"Konversi Microsoft Office gagal: {ms_err}") from ms_err
        else:
            produced, engine_used = convert_with_libreoffice(in_path, job_dir, ext)
            produced.replace(out_pdf)

    if not out_pdf.exists() or out_pdf.stat().st_size == 0:
        raise RuntimeError("File PDF gagal dibuat atau hasilnya kosong.")

    pages = count_pdf_pages(out_pdf)
    size_bytes = out_pdf.stat().st_size

    entry = {
        "id": job_id,
        "original_name": safe_name,
        "pdf_name": pdf_display_name,
        "path": out_pdf,
        "size_bytes": size_bytes,
        "pages": pages,
        "engine": engine_used,
        "created_at": time.time(),
    }
    with REGISTRY_LOCK:
        CONVERTED_FILES[job_id] = entry

    return {
        "ok": True,
        "id": job_id,
        "original_name": safe_name,
        "pdf_name": pdf_display_name,
        "size_bytes": size_bytes,
        "pages": pages,
        "engine": engine_used,
        "download_url": f"/api/download/{job_id}",
        "preview_url": f"/api/preview/{job_id}",
    }


def merge_converted_pdfs(file_ids: list[str], output_name: str) -> dict:
    if not has_module("pypdf"):
        raise RuntimeError("Library pypdf belum terpasang. Jalankan 'pip install pypdf' untuk menggabungkan PDF.")
    from pypdf import PdfWriter

    with REGISTRY_LOCK:
        entries = [CONVERTED_FILES[fid] for fid in file_ids if fid in CONVERTED_FILES]

    if len(entries) < 2:
        raise ValueError("Pilih minimal dua file yang sudah selesai dikonversi untuk digabungkan.")

    job_id = f"merge_{uuid.uuid4().hex[:10]}"
    job_dir = SESSION_DIR / job_id
    job_dir.mkdir(parents=True, exist_ok=True)
    out_pdf = job_dir / "merged.pdf"

    writer = PdfWriter()
    for item in entries:
        writer.append(str(item["path"]))
    with open(out_pdf, "wb") as f:
        writer.write(f)
    writer.close()

    clean_name = sanitize_filename(output_name)
    if not clean_name.lower().endswith(".pdf"):
        clean_name += ".pdf"

    pages = count_pdf_pages(out_pdf)
    size_bytes = out_pdf.stat().st_size
    entry = {
        "id": job_id,
        "original_name": clean_name,
        "pdf_name": clean_name,
        "path": out_pdf,
        "size_bytes": size_bytes,
        "pages": pages,
        "engine": "pypdf (gabung tanpa ubah isi)",
        "created_at": time.time(),
    }
    with REGISTRY_LOCK:
        CONVERTED_FILES[job_id] = entry

    return {
        "ok": True,
        "id": job_id,
        "pdf_name": clean_name,
        "size_bytes": size_bytes,
        "pages": pages,
        "engine": entry["engine"],
        "download_url": f"/api/download/{job_id}",
        "preview_url": f"/api/preview/{job_id}",
    }


def zip_converted_pdfs(file_ids: list[str]) -> tuple[bytes, str]:
    with REGISTRY_LOCK:
        entries = [CONVERTED_FILES[fid] for fid in file_ids if fid in CONVERTED_FILES]

    if not entries:
        raise ValueError("Tidak ada file PDF yang tersedia untuk diarsipkan.")

    tmp_zip = SESSION_DIR / f"bundle_{uuid.uuid4().hex[:8]}.zip"
    used_names: dict[str, int] = {}
    with zipfile.ZipFile(tmp_zip, "w", compression=zipfile.ZIP_STORED) as zf:
        for item in entries:
            name = item["pdf_name"]
            if name in used_names:
                used_names[name] += 1
                stem = Path(name).stem
                arcname = f"{stem}_{used_names[name]}.pdf"
            else:
                used_names[name] = 1
                arcname = name
            zf.write(item["path"], arcname=arcname)

    data = tmp_zip.read_bytes()
    tmp_zip.unlink(missing_ok=True)
    return data, "Hasil_Konversi_StudioPdf.zip"


class StudioPdfHandler(BaseHTTPRequestHandler):
    server_version = "StudioPdfByArdiggs/1.2"

    def log_message(self, format: str, *args) -> None:
        sys.stderr.write(f"[Studio Pdf] {self.address_string()} - {format % args}\n")

    def send_json(self, status: int, payload: dict) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def send_static_file(self, rel_path: str) -> None:
        target = (STATIC_DIR / rel_path.lstrip("/")).resolve()
        if not str(target).startswith(str(STATIC_DIR.resolve())) or not target.is_file():
            self.send_error(HTTPStatus.NOT_FOUND, "Berkas tidak ditemukan")
            return

        if rel_path.endswith(".webmanifest"):
            content_type = "application/manifest+json; charset=utf-8"
        else:
            mime, _ = mimetypes.guess_type(str(target))
            content_type = mime or "application/octet-stream"
            if content_type.startswith("text/") or content_type == "application/javascript":
                content_type += "; charset=utf-8"

        data = target.read_bytes()
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-cache")
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path == "/" or path == "/index.html":
            self.send_static_file("index.html")
            return
        if path in ("/styles.css", "/app.js", "/manifest.webmanifest"):
            self.send_static_file(path.lstrip("/"))
            return
        if path == "/api/status":
            self.send_json(HTTPStatus.OK, get_engine_status())
            return

        if path.startswith("/api/download/") or path.startswith("/api/preview/"):
            is_download = path.startswith("/api/download/")
            file_id = path.split("/")[-1]
            with REGISTRY_LOCK:
                entry = CONVERTED_FILES.get(file_id)
            if not entry or not Path(entry["path"]).exists():
                self.send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": "File hasil tidak ditemukan atau sudah dibersihkan."})
                return

            data = Path(entry["path"]).read_bytes()
            disposition = "attachment" if is_download else "inline"
            encoded_name = urllib.parse.quote(entry["pdf_name"])
            ascii_fallback = entry["pdf_name"].encode("ascii", "ignore").decode("ascii") or "dokumen.pdf"
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", "application/pdf")
            self.send_header("Content-Length", str(len(data)))
            self.send_header(
                "Content-Disposition",
                f'{disposition}; filename="{ascii_fallback}"; filename*=UTF-8\'\'{encoded_name}',
            )
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(data)
            return

        self.send_error(HTTPStatus.NOT_FOUND, "Halaman tidak ditemukan")

    def do_POST(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        try:
            content_length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            self.send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": "Header Content-Length tidak valid."})
            return

        if content_length <= 0:
            self.send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": "Isi permintaan kosong."})
            return

        if content_length > MAX_FILE_SIZE_BYTES:
            self.send_json(
                HTTPStatus.REQUEST_ENTITY_TOO_LARGE,
                {"ok": False, "error": "Ukuran file melebihi batas 150 MB per file."},
            )
            return

        body = self.rfile.read(content_length)

        if path == "/api/convert":
            raw_name = self.headers.get("X-Filename", "dokumen")
            original_name = urllib.parse.unquote(raw_name)
            excel_fit = self.headers.get("X-Excel-Fit", "false").lower() == "true"
            try:
                result = convert_single_file(body, original_name, excel_fit_width=excel_fit)
                self.send_json(HTTPStatus.OK, result)
            except ValueError as err:
                self.send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": str(err)})
            except subprocess.TimeoutExpired:
                self.send_json(
                    HTTPStatus.GATEWAY_TIMEOUT,
                    {"ok": False, "error": "Proses konversi melebihi batas waktu 90 detik. Coba file yang lebih ringkas."},
                )
            except Exception as err:
                self.send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"ok": False, "error": str(err)})
            return

        if path == "/api/merge":
            try:
                payload = json.loads(body.decode("utf-8"))
                file_ids = payload.get("file_ids", [])
                output_name = payload.get("output_name", "Gabungan_StudioPdf.pdf")
                result = merge_converted_pdfs(file_ids, output_name)
                self.send_json(HTTPStatus.OK, result)
            except ValueError as err:
                self.send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": str(err)})
            except Exception as err:
                self.send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"ok": False, "error": str(err)})
            return

        if path == "/api/zip":
            try:
                payload = json.loads(body.decode("utf-8"))
                file_ids = payload.get("file_ids", [])
                zip_bytes, zip_name = zip_converted_pdfs(file_ids)
                self.send_response(HTTPStatus.OK)
                self.send_header("Content-Type", "application/zip")
                self.send_header("Content-Length", str(len(zip_bytes)))
                self.send_header("Content-Disposition", f'attachment; filename="{zip_name}"')
                self.send_header("Cache-Control", "no-store")
                self.end_headers()
                self.wfile.write(zip_bytes)
            except ValueError as err:
                self.send_json(HTTPStatus.BAD_REQUEST, {"ok": False, "error": str(err)})
            except Exception as err:
                self.send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"ok": False, "error": str(err)})
            return

        if path == "/api/clear":
            with REGISTRY_LOCK:
                for entry in list(CONVERTED_FILES.values()):
                    p = Path(entry["path"]).parent
                    if p.exists() and str(p).startswith(str(SESSION_DIR)):
                        shutil.rmtree(p, ignore_errors=True)
                CONVERTED_FILES.clear()
            self.send_json(HTTPStatus.OK, {"ok": True})
            return

        self.send_json(HTTPStatus.NOT_FOUND, {"ok": False, "error": "Endpoint tidak ditemukan."})


def find_free_port(preferred: int = 8765) -> int:
    for port in (preferred, 0):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("0.0.0.0", port))
                return s.getsockname()[1]
            except OSError:
                continue
    return 8765


def main() -> None:
    global ACTIVE_PORT
    env_port = os.environ.get("PORT") or os.environ.get("STUDIOPDF_PORT")
    port = int(env_port) if env_port else find_free_port(8765)
    ACTIVE_PORT = port

    host = os.environ.get("STUDIOPDF_HOST", "0.0.0.0")
    cloud = is_cloud_env()
    no_browser = cloud or "--no-browser" in sys.argv or os.environ.get("STUDIOPDF_NO_BROWSER") == "1"

    lan_ip = None if cloud else get_lan_ip()
    if not cloud:
        start_mdns_service(lan_ip, port)

    server = ThreadingHTTPServer((host, port), StudioPdfHandler)
    local_url = f"http://127.0.0.1:{port}"
    status = get_engine_status()

    print("=" * 62)
    print("  Studio Pdf by Ardiggs")
    print(f"  Alamat komputer : {local_url}")
    if status.get("mdns_url"):
        print(f"  Alamat huruf HP : {status['mdns_url']} (Wi-Fi yang sama)")
    if status.get("lan_url"):
        print(f"  Alamat cadangan : {status['lan_url']}")
    print(f"  Mesin aktif     : {status['primary_office_engine']}")
    if not cloud:
        print("  Tekan Ctrl+C di jendela ini untuk menutup aplikasi.")
    print("=" * 62)

    if not no_browser:
        threading.Timer(0.6, lambda: webbrowser.open(local_url)).start()

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nMenutup Studio Pdf by Ardiggs...")
    finally:
        server.server_close()
        cleanup_session()


if __name__ == "__main__":
    main()
