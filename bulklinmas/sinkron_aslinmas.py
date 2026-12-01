#!/usr/bin/env python3
"""Sinkron & bulk daftar anggota Satlinmas Ponorogo ke ASLINMAS (aslinmas.id).

Alur mode `all` (default):
1) Sinkron data dari Google Drive via rclone (memanggil sinkron_semua.py sinkron)
2) Baca data anggota dari spreadsheet kecamatan
3) Cek NIK sudah terdaftar di aslinmas.id (login probe)
4) Lewati NIK yang sudah terdaftar; daftarkan NIK yang belum

Mode lain:
- koneksi  : tes koneksi ke aslinmas.id
- cek/scan : cek status terdaftar saja
- daftar   : daftar NIK belum terdaftar (tanpa rclone)

Gunakan hanya untuk data yang sah/diizinkan.
"""
from __future__ import annotations

import argparse
import csv
import html
import json
import os
import re
import subprocess
import sys
import time
from datetime import datetime, timedelta
from pathlib import Path
from urllib.parse import unquote

import requests

HERE = Path(__file__).resolve().parent
INDUK = HERE.parent
DATA_DIR = INDUK / "DATA SATLINMAS PONOROGO"
REKAP_BAWAAN = DATA_DIR / "Rekap Pendataan Satlinmas - Kabupaten Ponorogo (Utama).xlsx"
LAPORAN_DIR = HERE / "laporan_aslinmas"

BASE_URL = "https://aslinmas.id"
DAFTAR_URL = f"{BASE_URL}/anggota/daftar"
LOGIN_URL = f"{BASE_URL}/anggota/login"
EDIT_URL = f"{BASE_URL}/anggota/portal/edit"
ANGGOTA_URL = f"{BASE_URL}/anggota"
INERTIA_VERSION_FALLBACK = "fd8b341429690be2758ae98cb2dcff60"

USER_AGENT = (
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/154.0.0.0 Safari/537.36"
)

DEFAULTS = {
    "agama": "Islam",
    "provinsi": "Jawa Timur",
    "kabupaten": "KABUPATEN PONOROGO",
    "tingkat_kepengurusan": "Anggota ASLINMAS",
    "kategori_status": "SATLINMAS",
    "insentif_status": "Tidak Mendapat Insentif",
    "insentif_nominal": "",
    "keahlian": "-",
    "bpjs_ketenagakerjaan": "Tidak Ada",
    "pendidikan_terakhir": "SMA/SMK/MI",
    "profesi_sebelumnya": "-",
    "profesi_lainnya": "",
    "tanggal_expired_sk": "",
}


def log(msg: str) -> None:
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{ts}] {msg}"
    print(line, flush=True)


def muat_env(path: Path) -> None:
    if not path.is_file():
        return
    for raw in path.read_text(encoding="utf-8", errors="replace").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        k = k.strip()
        v = v.strip().strip('"').strip("'")
        if k and k not in os.environ:
            os.environ[k] = v


def norm_nik(v: object) -> str:
    return re.sub(r"\D", "", str(v or ""))


def parse_nik_dob(nik: str) -> tuple[str, str]:
    """Return (tanggal_lahir YYYY-MM-DD, password DDMMYYYY) from NIK."""
    n = norm_nik(nik)
    if len(n) != 16:
        raise ValueError(f"NIK tidak valid (harus 16 digit): {nik}")
    dd = int(n[6:8])
    mm = int(n[8:10])
    yy = int(n[10:12])
    if dd > 40:
        dd -= 40
    now_yy = datetime.now().year % 100
    year = 2000 + yy if yy <= now_yy else 1900 + yy
    dt = datetime(year, mm, dd)
    return dt.strftime("%Y-%m-%d"), dt.strftime("%d%m%Y")


def normalize_tanggal(v: object) -> str:
    s = str(v or "").strip()
    if not s:
        return ""
    if re.fullmatch(r"\d{5}(?:\.\d+)?", s):
        try:
            base = datetime(1899, 12, 30)
            return (base + timedelta(days=float(s))).strftime("%Y-%m-%d")
        except Exception:
            pass
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d", "%d %m %Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except Exception:
            pass
    m = re.search(r"(\d{4})-(\d{2})-(\d{2})", s)
    if m:
        return m.group(0)
    m = re.search(r"(\d{2})[-/](\d{2})[-/](\d{4})", s)
    if m:
        return f"{m.group(3)}-{m.group(2)}-{m.group(1)}"
    return ""


def extract_page_props(text: str) -> dict:
    m = re.search(r'data-page="([^"]+)"', text)
    if not m:
        return {}
    try:
        return json.loads(html.unescape(m.group(1))).get("props", {})
    except Exception:
        return {}


def extract_inertia_version(text: str) -> str:
    m = re.search(r'data-page="([^"]+)"', text)
    if not m:
        return INERTIA_VERSION_FALLBACK
    try:
        page = json.loads(html.unescape(m.group(1)))
        ver = str(page.get("version") or "").strip()
        return ver or INERTIA_VERSION_FALLBACK
    except Exception:
        return INERTIA_VERSION_FALLBACK


def make_session() -> requests.Session:
    s = requests.Session()
    s.headers.update(
        {
            "User-Agent": USER_AGENT,
            "Accept-Language": "en-US,en;q=0.9,id;q=0.8",
            "X-Requested-With": "XMLHttpRequest",
        }
    )
    return s


def get_xsrf(session: requests.Session) -> str:
    for url in [ANGGOTA_URL, DAFTAR_URL]:
        try:
            r = session.get(url, timeout=30)
            r.raise_for_status()
            tok = session.cookies.get("XSRF-TOKEN")
            if tok:
                return tok
        except Exception:
            continue
    return ""


def refresh_csrf(session: requests.Session, url: str = ANGGOTA_URL) -> str:
    try:
        session.get(url, timeout=30)
    except Exception:
        pass
    return session.cookies.get("XSRF-TOKEN", "")


def login_session(session: requests.Session, nik: str, password: str) -> tuple[bool, str]:
    try:
        session.cookies.clear()
        r = session.get(ANGGOTA_URL, timeout=30)
        xsrf = session.cookies.get("XSRF-TOKEN", "")
        ver = extract_inertia_version(r.text)
        if not xsrf:
            return False, "NETWORK:XSRF-TOKEN tidak ditemukan"
        resp = session.post(
            LOGIN_URL,
            json={"identifier": nik, "password": password, "remember": False},
            headers={
                "Accept": "text/html, application/xhtml+xml",
                "Content-Type": "application/json",
                "X-Inertia": "true",
                "X-Inertia-Version": ver,
                "X-XSRF-TOKEN": unquote(xsrf),
                "Origin": BASE_URL,
                "Referer": ANGGOTA_URL,
            },
            timeout=30,
            allow_redirects=True,
        )
    except requests.RequestException as e:
        return False, f"NETWORK:{e}"

    if resp.status_code == 409:
        # inertia version mismatch, retry once with version from response/page
        try:
            ver2 = resp.headers.get("X-Inertia-Version") or ""
            if ver2:
                xsrf = refresh_csrf(session, ANGGOTA_URL)
                resp = session.post(
                    LOGIN_URL,
                    json={"identifier": nik, "password": password, "remember": False},
                    headers={
                        "Accept": "text/html, application/xhtml+xml",
                        "Content-Type": "application/json",
                        "X-Inertia": "true",
                        "X-Inertia-Version": ver2,
                        "X-XSRF-TOKEN": unquote(xsrf),
                        "Origin": BASE_URL,
                        "Referer": ANGGOTA_URL,
                    },
                    timeout=30,
                    allow_redirects=True,
                )
        except requests.RequestException as e:
            return False, f"NETWORK:{e}"

    props = extract_page_props(resp.text)
    errors = props.get("errors") or {}
    if resp.status_code >= 500:
        return False, f"NETWORK:HTTP {resp.status_code}"
    if errors:
        return False, "; ".join(f"{k}:{v}" for k, v in errors.items())
    if "/login" in resp.url and resp.status_code == 200 and "portal" not in resp.text.lower():
        return False, "Login gagal (masih di halaman login)"
    if resp.status_code in (200, 302, 303):
        return True, "OK"
    return False, f"HTTP {resp.status_code}"


def check_registered(nik: str, password: str) -> tuple[bool, str]:
    s = make_session()
    return login_session(s, nik, password)


def _norm_label(s: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9 ]", " ", str(s or "").lower())).strip()


def find_local_file(folder: Path, nama: str, jenis: str) -> Path | None:
    if not folder.is_dir():
        return None
    kata = {
        "foto": ["foto profil", "foto kta", "foto"],
        "ektp": ["e-ktp", "ektp", "ktp"],
        "sk": ["sk satlinmas", "sk"],
    }.get(jenis, [])
    target = _norm_label(nama)
    cands: list[tuple[int, int, Path]] = []
    for p in folder.iterdir():
        if not p.is_file() or p.stat().st_size < 100:
            continue
        stem = p.stem
        if " - " in stem:
            n, label = stem.split(" - ", 1)
        else:
            n, label = stem, ""
        if _norm_label(n) != target:
            continue
        lnorm = _norm_label(label)
        if kata and not any(_norm_label(k) in lnorm for k in kata):
            continue
        prior = 0 if kata and lnorm.startswith(_norm_label(kata[0])) else 1
        cands.append((prior, len(lnorm), p))
    cands.sort(key=lambda x: (x[0], x[1]))
    return cands[0][2] if cands else None


def guess_mime(path: Path) -> str:
    ext = path.suffix.lower()
    return {
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
        ".png": "image/png",
        ".pdf": "application/pdf",
        ".webp": "image/webp",
    }.get(ext, "application/octet-stream")


def build_data(row: dict) -> dict:
    nik = norm_nik(row.get("nik") or "")
    dob_iso, _ = parse_nik_dob(nik)
    tgl = normalize_tanggal(row.get("tanggal_lahir") or "") or dob_iso
    jk = str(row.get("jenis_kelamin") or row.get("jk") or "Laki-laki").strip()
    jk_u = jk.upper()
    if "LAKI" in jk_u or jk_u == "L":
        jk = "Laki-laki"
    elif "PEREMPUAN" in jk_u or jk_u == "P":
        jk = "Perempuan"

    hp = re.sub(r"\D", "", str(row.get("no_hp") or row.get("hp") or ""))
    if hp.startswith("0"):
        hp = "62" + hp[1:]
    elif hp.startswith("8"):
        hp = "62" + hp
    if not hp.startswith("62"):
        hp = "62" + hp
    if len(hp) < 10:
        hp = "628" + nik[-9:] if len(nik) >= 9 else "628000000000"

    data = {
        "nama_lengkap": str(row.get("nama_lengkap") or row.get("nama") or "").strip(),
        "nik": nik,
        "tanggal_lahir": tgl,
        "birth_place": str(row.get("birth_place") or row.get("tempat_lahir") or "").strip() or "-",
        "jenis_kelamin": jk,
        "agama": str(row.get("agama") or DEFAULTS["agama"]).strip() or DEFAULTS["agama"],
        "no_hp": hp,
        "email": str(row.get("email") or "").strip(),
        "provinsi": str(row.get("provinsi") or DEFAULTS["provinsi"]).strip(),
        "kabupaten": str(row.get("kabupaten") or DEFAULTS["kabupaten"]).strip(),
        "kecamatan": str(row.get("kecamatan") or "").strip(),
        "kelurahan": str(row.get("kelurahan") or row.get("desa") or "").strip(),
        "alamat": str(row.get("alamat") or "").strip() or "-",
        "tingkat_kepengurusan": str(row.get("tingkat_kepengurusan") or DEFAULTS["tingkat_kepengurusan"]).strip(),
        "kategori_status": str(row.get("kategori_status") or DEFAULTS["kategori_status"]).strip(),
        "insentif_status": str(row.get("insentif_status") or DEFAULTS["insentif_status"]).strip(),
        "insentif_nominal": str(row.get("insentif_nominal") or DEFAULTS["insentif_nominal"]).strip(),
        "keahlian": str(row.get("keahlian") or DEFAULTS["keahlian"]).strip() or "-",
        "bpjs_ketenagakerjaan": str(row.get("bpjs_ketenagakerjaan") or DEFAULTS["bpjs_ketenagakerjaan"]).strip(),
        "pendidikan_terakhir": str(row.get("pendidikan_terakhir") or DEFAULTS["pendidikan_terakhir"]).strip(),
        "profesi_sebelumnya": str(row.get("profesi_sebelumnya") or DEFAULTS["profesi_sebelumnya"]).strip(),
        "profesi_lainnya": str(row.get("profesi_lainnya") or "").strip(),
        "jumlah_keluarga": str(row.get("jumlah_keluarga") or "1").strip() or "1",
        "tanggal_expired_sk": str(row.get("tanggal_expired_sk") or "").strip(),
    }
    return data


def scan_member(row: dict) -> dict:
    nik = norm_nik(row.get("nik") or "")
    nama = str(row.get("nama_lengkap") or row.get("nama") or "").strip()
    try:
        _, password = parse_nik_dob(nik)
    except Exception as e:
        return {"status": "gagal", "nik": nik, "nama": nama, "alasan": f"NIK/DOB invalid: {e}"}
    ok_login, detail_login = check_registered(nik, password)
    if ok_login:
        return {"status": "terdaftar", "nik": nik, "nama": nama, "alasan": "sudah terdaftar (login berhasil)"}
    if str(detail_login).startswith("NETWORK:"):
        return {"status": "gagal", "nik": nik, "nama": nama, "alasan": f"cek gagal: {detail_login}"}
    return {"status": "belum", "nik": nik, "nama": nama, "alasan": f"belum terdaftar: {detail_login}"}


def _post_with_files(session: requests.Session, url: str, data: dict, files_map: dict[str, Path | None], headers: dict) -> requests.Response:
    files = {}
    opened = []
    try:
        for field, path in files_map.items():
            if path and path.is_file() and path.stat().st_size >= 100:
                f = path.open("rb")
                opened.append(f)
                files[field] = (path.name, f, guess_mime(path))
        return session.post(url, data=data, files=files if files else None, headers=headers, timeout=60, allow_redirects=True)
    finally:
        for f in opened:
            try:
                f.close()
            except Exception:
                pass


def register_member(row: dict, foto: Path | None, ktp: Path | None, skip_probe: bool = False) -> dict:
    data = build_data(row)
    nik = data["nik"]
    nama = data["nama_lengkap"]
    _, password = parse_nik_dob(nik)

    if not skip_probe:
        ok_login, detail_login = check_registered(nik, password)
        if ok_login:
            return {"status": "skip", "nik": nik, "nama": nama, "alasan": "sudah terdaftar (login berhasil)"}
        if str(detail_login).startswith("NETWORK:"):
            return {"status": "gagal", "nik": nik, "nama": nama, "alasan": f"cek terdaftar gagal: {detail_login}"}

    try:
        session = make_session()
        session.get(DAFTAR_URL, timeout=30)
        xsrf = session.cookies.get("XSRF-TOKEN", "")
        headers = {
            "Accept": "application/json, text/html, */*",
            "Referer": DAFTAR_URL,
            "X-Requested-With": "XMLHttpRequest",
        }
        if xsrf:
            headers["X-XSRF-TOKEN"] = unquote(xsrf)
        resp = _post_with_files(session, DAFTAR_URL, data, {"foto_profil": foto, "foto_ktp": ktp}, headers)
    except requests.RequestException as e:
        return {"status": "gagal", "nik": nik, "nama": nama, "alasan": f"NETWORK:{e}"}

    props = extract_page_props(resp.text)
    errors = props.get("errors") or {}
    flash = props.get("flash") or {}

    if errors:
        msg = "; ".join(f"{k}:{v}" for k, v in errors.items())
        low = msg.lower()
        if "sudah" in low or "terdaftar" in low or "duplicate" in low:
            return {"status": "skip", "nik": nik, "nama": nama, "alasan": msg}
        return {"status": "gagal", "nik": nik, "nama": nama, "alasan": msg}

    if flash.get("success"):
        return {"status": "ok", "nik": nik, "nama": nama, "alasan": str(flash.get("success"))}

    ok2, detail2 = check_registered(nik, password)
    if ok2:
        return {"status": "ok", "nik": nik, "nama": nama, "alasan": "terdaftar (terverifikasi login)"}
    if str(detail2).startswith("NETWORK:"):
        return {"status": "gagal", "nik": nik, "nama": nama, "alasan": f"verifikasi pasca-daftar gagal: {detail2}"}
    return {"status": "gagal", "nik": nik, "nama": nama, "alasan": f"HTTP {resp.status_code} respons tidak jelas; verifikasi: {detail2}"}


def load_rows_from_xlsx(data_dir: Path, rekap_path: Path) -> list[dict]:
    try:
        import openpyxl
    except Exception as e:
        raise RuntimeError("openpyxl diperlukan: pip install openpyxl") from e

    if not rekap_path.is_file():
        raise RuntimeError(f"Rekap tidak ditemukan: {rekap_path}")

    wb = openpyxl.load_workbook(rekap_path, read_only=True, data_only=True)
    try:
        ws = wb["Rekap"] if "Rekap" in wb.sheetnames else wb[wb.sheetnames[0]]
        rows_iter = ws.iter_rows(values_only=True)
        header = [str(x or "").strip() for x in next(rows_iter, [])]
        def norm_h(s: str) -> str:
            return re.sub(r"\s+", " ", str(s or "").strip().lower())

        def idx(*names: str) -> int:
            wanted = {norm_h(n) for n in names}
            for i, h in enumerate(header):
                if norm_h(h) in wanted:
                    return i
            # fallback: contains spreadsheet
            for i, h in enumerate(header):
                nh = norm_h(h)
                if "spreadsheet" in nh and ("id" in nh or "data" in nh or "kecamatan" in nh):
                    return i
            return -1

        i_kec = idx("Kecamatan")
        i_ss = idx("ID Spreadsheet", "Spreadsheet Data Kecamatan", "ID Spreadsheet Data Kecamatan")
        if i_kec < 0 or i_ss < 0:
            raise RuntimeError(f"Rekap harus punya kolom Kecamatan dan ID Spreadsheet/Spreadsheet Data Kecamatan. Header: {header}")

        def ambil_ssid(v: object) -> str:
            s = str(v or "").strip()
            m = re.search(r"/spreadsheets/d/([A-Za-z0-9_-]+)", s)
            if m:
                return m.group(1)
            m = re.search(r"[?&]id=([A-Za-z0-9_-]+)", s)
            if m:
                return m.group(1)
            return s

        rekap = []
        for r in rows_iter:
            kec = str(r[i_kec] or "").strip() if len(r) > i_kec else ""
            ss_raw = str(r[i_ss] or "").strip() if len(r) > i_ss else ""
            ss = ambil_ssid(ss_raw)
            if kec and ss:
                rekap.append((kec, ss))
    finally:
        wb.close()

    out: list[dict] = []
    for kec, _ in rekap:
        kec_folder = None
        if data_dir.is_dir():
            for p in data_dir.iterdir():
                if p.is_dir() and p.name.strip().lower() == kec.strip().lower():
                    kec_folder = p
                    break
        if not kec_folder:
            continue
        xlsx = kec_folder / f"Data Satlinmas - Kecamatan {kec}.xlsx"
        if not xlsx.is_file():
            cands = list(kec_folder.glob("Data Satlinmas - Kecamatan *.xlsx"))
            xlsx = cands[0] if cands else None
        if not xlsx or not Path(xlsx).is_file():
            continue
        try:
            wb2 = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
            try:
                ws2 = wb2["Data"] if "Data" in wb2.sheetnames else wb2[wb2.sheetnames[0]]
                it = ws2.iter_rows(values_only=True)
                hdr = [str(x or "").strip() for x in next(it, [])]
                pos = {h: i for i, h in enumerate(hdr) if h}

                def get(r: tuple, *names: str) -> str:
                    for n in names:
                        i = pos.get(n)
                        if i is not None and i < len(r):
                            v = r[i]
                            if v is not None and str(v).strip() != "":
                                return str(v).strip()
                    return ""

                for r in it:
                    if not r or all(v is None or str(v).strip() == "" for v in r):
                        continue
                    nama = get(r, "Nama Lengkap")
                    nik = norm_nik(get(r, "NIK KTP", "NIK"))
                    if not nama or len(nik) != 16:
                        continue
                    desa = get(r, "Desa / Kelurahan") or "-"
                    jk = get(r, "Jenis Kelamin") or "Laki-laki"
                    row = {
                        "nama_lengkap": nama,
                        "nik": nik,
                        "tempat_lahir": get(r, "Tempat Lahir") or "-",
                        "tanggal_lahir": get(r, "Tanggal Lahir"),
                        "jenis_kelamin": jk,
                        "agama": get(r, "Agama") or DEFAULTS["agama"],
                        "no_hp": get(r, "No. WhatsApp", "No HP", "No. HP"),
                        "email": get(r, "Email"),
                        "provinsi": get(r, "Provinsi") or DEFAULTS["provinsi"],
                        "kabupaten": get(r, "Kab/Kota", "Kabupaten") or DEFAULTS["kabupaten"],
                        "kecamatan": kec,
                        "kelurahan": desa,
                        "desa": desa,
                        "alamat": get(r, "Alamat Lengkap", "Alamat") or "-",
                        "jumlah_keluarga": get(r, "Jumlah Anggota Keluarga", "Jumlah Keluarga") or "1",
                        "pendidikan_terakhir": get(r, "Pendidikan Terakhir") or DEFAULTS["pendidikan_terakhir"],
                        "keahlian": get(r, "Keahlian") or "-",
                        "bpjs_ketenagakerjaan": get(r, "BPJS Ketenagakerjaan") or DEFAULTS["bpjs_ketenagakerjaan"],
                        "profesi_sebelumnya": get(r, "Profesi Sebelumnya") or "-",
                        "kategori_status": get(r, "Kategori Status") or DEFAULTS["kategori_status"],
                        "tingkat_kepengurusan": get(r, "Tingkat Kepengurusan") or DEFAULTS["tingkat_kepengurusan"],
                    }

                    folder_desa = None
                    if kec_folder.is_dir():
                        for p in kec_folder.iterdir():
                            if p.is_dir() and p.name.strip().lower() == desa.strip().lower():
                                folder_desa = p
                                break
                    if folder_desa:
                        row["foto_path"] = str(find_local_file(folder_desa, nama, "foto") or "")
                        row["ktp_path"] = str(find_local_file(folder_desa, nama, "ektp") or "")
                    else:
                        row["foto_path"] = ""
                        row["ktp_path"] = ""
                    out.append(row)
            finally:
                wb2.close()
        except Exception as e:
            log(f"WARN gagal baca {xlsx}: {e}")
    return out


def prepare_rows(rows: list[dict]) -> list[dict]:
    out = []
    seen = set()
    for r in rows:
        nik = norm_nik(r.get("nik") or "")
        if len(nik) != 16 or nik in seen:
            continue
        try:
            dob_iso, _ = parse_nik_dob(nik)
        except Exception:
            continue
        seen.add(nik)
        rr = dict(r)
        rr["tanggal_lahir"] = normalize_tanggal(rr.get("tanggal_lahir") or "") or dob_iso
        out.append(rr)
    return out


def tulis_sheet_aslinmas_user(rows: list[dict], out_dir: Path, ts: str) -> Path:
    try:
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment
    except Exception as e:
        raise RuntimeError("openpyxl diperlukan untuk membuat sheet ASLINMAS user") from e

    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / f"aslinmas_user_{ts}.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "aslinmas user"

    headers = ["Nama", "NIK", "Kecamatan", "Desa", "Pass", "Status"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E79")
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r in rows:
        nik = norm_nik(r.get("nik") or "")
        try:
            _, pwd = parse_nik_dob(nik)
        except Exception:
            pwd = ""
        ws.append([
            str(r.get("nama_lengkap") or r.get("nama") or "").strip(),
            nik,
            str(r.get("kecamatan") or "").strip(),
            str(r.get("kelurahan") or r.get("desa") or "").strip(),
            pwd,
            str(r.get("status_aslinmas") or r.get("status") or "").strip(),
        ])

    widths = {"A": 34, "B": 20, "C": 18, "D": 20, "E": 14, "F": 24}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:F{max(1, ws.max_row)}"
    wb.save(path)
    return path


def save_report(report: dict, out_dir: Path) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    base = out_dir / f"aslinmas_report_{ts}"
    p_json = base.with_suffix(".json")
    p_csv = base.with_suffix(".csv")
    p_txt = base.with_suffix(".txt")

    rows = report.get("results") or []
    # sheet aslinmas user (Nama, NIK, Kecamatan, Desa, Pass, Status)
    try:
        p_user = tulis_sheet_aslinmas_user(rows, out_dir, ts)
        report["aslinmas_user_sheet"] = str(p_user)
    except Exception as e:
        log(f"WARN gagal membuat sheet aslinmas user: {e}")
        report["aslinmas_user_sheet"] = ""

    p_json.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    with p_csv.open("w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["status", "nik", "nama", "kecamatan", "desa", "alasan"])
        w.writeheader()
        for r in rows:
            w.writerow({
                "status": r.get("status", ""),
                "nik": r.get("nik", ""),
                "nama": r.get("nama", ""),
                "kecamatan": r.get("kecamatan", ""),
                "desa": r.get("desa") or r.get("kelurahan", ""),
                "alasan": r.get("alasan", ""),
            })

    ss = report.get("scan_summary") or {}
    total_terdaftar = int(ss.get("terdaftar", 0)) if ss else 0
    lines = [
        f"ASLINMAS REPORT {report.get('waktu', '')}",
        f"Mode              : {report.get('mode', '')}",
        f"Total data        : {report.get('total', 0)}",
        f"Total terdaftar   : {total_terdaftar}",
        f"OK                : {report.get('ok', 0)}",
        f"Skip              : {report.get('skip', 0)}",
        f"Gagal             : {report.get('gagal', 0)}",
    ]
    if report.get("aslinmas_user_sheet"):
        lines.append(f"Sheet ASLINMAS    : {report.get('aslinmas_user_sheet')}")
    if ss:
        lines += [
            "",
            "== SCAN STATUS ==",
            f"Terdaftar : {ss.get('terdaftar', 0)}",
            f"Belum     : {ss.get('belum', 0)}",
            f"Gagal cek : {ss.get('gagal_cek', 0)}",
        ]
    lines += ["", "== GAGAL =="]
    gagal_rows = [r for r in rows if r.get("status") == "gagal"]
    if gagal_rows:
        for r in gagal_rows:
            lines.append(f"- {r.get('nik','')} {r.get('nama','')}: {r.get('alasan','')}")
    else:
        lines.append("- (tidak ada)")
    lines += ["", "== SKIP / SUDAH TERDAFTAR =="]
    skip_rows = [r for r in rows if r.get("status") == "skip"]
    if skip_rows:
        for r in skip_rows[:300]:
            lines.append(f"- {r.get('nik','')} {r.get('nama','')}: {r.get('alasan','')}")
        if len(skip_rows) > 300:
            lines.append(f"- ... {len(skip_rows)-300} skip lainnya")
    else:
        lines.append("- (tidak ada)")
    p_txt.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return p_json


def jalankan_rclone_sinkron() -> None:
    script = HERE / "sinkron_semua.py"
    if not script.is_file():
        log(f"WARN sinkron_semua.py tidak ditemukan: {script}; lewati rclone/sinkron data")
        return
    cmd = [sys.executable, "-u", str(script), "sinkron"]
    log(f"Menjalankan sinkron data: {' '.join(cmd)}")
    env = os.environ.copy()
    env.setdefault("PYTHONUNBUFFERED", "1")
    try:
        proc = subprocess.run(cmd, cwd=str(HERE), env=env, text=True)
    except Exception as e:
        log(f"WARN gagal menjalankan sinkron data: {e}")
        return
    if proc.returncode == 0:
        log("Sinkron data (rclone) selesai OK")
    else:
        log(f"WARN sinkron data selesai dengan kode {proc.returncode}; lanjut proses ASLINMAS jika data lokal tersedia")


def with_retry(fn, *, percobaan: int = 3, jeda: float = 2.0, nama: str = "operasi"):
    last = None
    for i in range(1, percobaan + 1):
        try:
            return fn()
        except Exception as e:
            last = e
            if i < percobaan:
                log(f"  WARN {nama} percobaan {i}/{percobaan} gagal: {e}; retry {jeda:.1f}s")
                time.sleep(jeda)
                jeda *= 1.7
    raise last


def proses_daftar(rows: list[dict], delay: float) -> tuple[list[dict], dict]:
    results: list[dict] = []
    log(f"== SCAN STATUS TERDAFTAR ({len(rows)} NIK) ==")
    scan_rows = []
    terdaftar = belum = cek_gagal = 0
    for i, r in enumerate(rows, 1):
        nik = r["nik"]
        nama = r["nama_lengkap"]
        log(f"[SCAN {i}/{len(rows)}] {nik} {nama}")
        try:
            s = with_retry(lambda r=r: scan_member(r), percobaan=3, jeda=2.0, nama=f"scan {nik}")
        except Exception as e:
            s = {"status": "gagal", "nik": nik, "nama": nama, "alasan": str(e)}
        scan_rows.append((r, s))
        if s["status"] == "terdaftar":
            terdaftar += 1
            log(f"  TERDAFTAR: {s.get('alasan','')}")
        elif s["status"] == "belum":
            belum += 1
            log(f"  BELUM: {s.get('alasan','')}")
        else:
            cek_gagal += 1
            log(f"  GAGAL CEK: {s.get('alasan','')}")
        if delay > 0 and i < len(rows):
            time.sleep(delay)

    scan_summary = {"total": len(rows), "terdaftar": terdaftar, "belum": belum, "gagal_cek": cek_gagal}
    log(f"== HASIL SCAN: terdaftar={terdaftar} belum={belum} gagal_cek={cek_gagal} total={len(rows)} ==")

    # record scan outcomes for terdaftar/gagal cek
    for r, s in scan_rows:
        base = {
            "nik": s["nik"], "nama": s["nama"],
            "kecamatan": r.get("kecamatan", ""),
            "desa": r.get("desa") or r.get("kelurahan", ""),
        }
        if s["status"] == "terdaftar":
            results.append({**base, "status": "skip", "alasan": s.get("alasan", "sudah terdaftar")})
        elif s["status"] == "gagal":
            results.append({**base, "status": "gagal", "alasan": f"scan: {s.get('alasan','')}"})

    to_register = [(r, s) for r, s in scan_rows if s["status"] == "belum"]
    log(f"== DAFTAR {len(to_register)} NIK BELUM TERDAFTAR ==")
    for i, (r, _) in enumerate(to_register, 1):
        nik = r["nik"]
        nama = r["nama_lengkap"]
        foto = Path(r["foto_path"]) if r.get("foto_path") else None
        ktp = Path(r["ktp_path"]) if r.get("ktp_path") else None
        log(f"[DAFTAR {i}/{len(to_register)}] {nik} {nama} foto={'Y' if foto and foto.exists() else 'N'} ktp={'Y' if ktp and ktp.exists() else 'N'}")
        try:
            res = with_retry(lambda r=r, foto=foto, ktp=ktp: register_member(r, foto, ktp, skip_probe=True), percobaan=3, jeda=2.0, nama=f"daftar {nik}")
        except Exception as e:
            res = {"status": "gagal", "nik": nik, "nama": nama, "alasan": str(e)}
        res.setdefault("kecamatan", r.get("kecamatan", ""))
        res.setdefault("desa", r.get("desa") or r.get("kelurahan", ""))
        if res["status"] == "ok":
            log(f"  OK: {res.get('alasan','')}")
        elif res["status"] == "skip":
            log(f"  SKIP: {res.get('alasan','')}")
        else:
            log(f"  GAGAL: {res.get('alasan','')}")
        results.append(res)
        if delay > 0 and i < len(to_register):
            time.sleep(delay)

    return results, scan_summary


def tulis_ringkasan(report: dict, path: Path) -> None:
    ss = report.get("scan_summary") or {}
    total_terdaftar = int(ss.get("terdaftar", 0)) if ss else 0
    lines = [
        "## Sinkron ASLINMAS",
        "",
        f"- Waktu: **{report.get('waktu','')}**",
        f"- Mode: **{report.get('mode','')}**",
        f"- Total data: **{report.get('total',0)}**",
        f"- **Total sudah terdaftar: {total_terdaftar}**",
        f"- OK (baru terdaftar/berhasil diproses): **{report.get('ok',0)}**",
        f"- Skip/sudah terdaftar: **{report.get('skip',0)}**",
        f"- Gagal: **{report.get('gagal',0)}**",
    ]
    if ss:
        lines += [
            f"- Scan terdaftar: **{ss.get('terdaftar',0)}**",
            f"- Scan belum: **{ss.get('belum',0)}**",
            f"- Scan gagal cek: **{ss.get('gagal_cek',0)}**",
        ]
    if report.get("aslinmas_user_sheet"):
        lines.append(f"- Sheet ASLINMAS user: `{report.get('aslinmas_user_sheet')}`")
    gagal_rows = [r for r in (report.get("results") or []) if r.get("status") == "gagal"]
    if gagal_rows:
        lines += ["", "### Gagal", ""]
        for r in gagal_rows[:50]:
            lines.append(f"- `{r.get('nik','')}` {r.get('nama','')}: {r.get('alasan','')}")
        if len(gagal_rows) > 50:
            lines.append(f"- ... {len(gagal_rows)-50} lainnya")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def build_argparser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(description="Sinkron & bulk daftar ASLINMAS Satlinmas Ponorogo")
    ap.add_argument("mode", nargs="?", default="all", choices=["all", "daftar", "cek", "scan", "koneksi"], help="all=rclone+daftar, daftar=tanpa rclone, cek/scan=cek status saja, koneksi=tes koneksi")
    ap.add_argument("--data-dir", default=str(DATA_DIR), help="Folder DATA SATLINMAS PONOROGO")
    ap.add_argument("--rekap", default=str(REKAP_BAWAAN), help="Path rekap utama xlsx")
    ap.add_argument("--limit", type=int, default=0, help="Batas jumlah diproses (0=semua)")
    ap.add_argument("--delay", type=float, default=1.0, help="Delay antar request detik")
    ap.add_argument("--start", type=int, default=0, help="Lewati N data pertama setelah filter")
    ap.add_argument("--nik", action="append", default=[], help="Proses NIK tertentu (bisa diulang)")
    ap.add_argument("--report-dir", default=str(LAPORAN_DIR), help="Folder output laporan")
    ap.add_argument("--dry-run", action="store_true", help="Hanya tampilkan yang akan diproses")
    ap.add_argument("--no-rclone", action="store_true", help="Lewati sinkron rclone pada mode all")
    return ap


def main() -> int:
    muat_env(HERE / ".env")
    muat_env(HERE.parent / ".env")

    args = build_argparser().parse_args()
    mode = "cek" if args.mode == "scan" else args.mode

    if mode == "koneksi":
        try:
            s = make_session()
            r = s.get(ANGGOTA_URL, timeout=30)
            xsrf = s.cookies.get("XSRF-TOKEN", "")
            ok = r.status_code < 400 and bool(xsrf)
            if ok:
                log(f"OK koneksi ASLINMAS: {ANGGOTA_URL} status={r.status_code} xsrf=ada")
                return 0
            log(f"ERR koneksi ASLINMAS: status={r.status_code} xsrf={'ada' if xsrf else 'tidak ada'}")
            return 1
        except Exception as e:
            log(f"ERR koneksi ASLINMAS: {e}")
            return 1

    if mode == "all" and not args.no_rclone:
        jalankan_rclone_sinkron()

    data_dir = Path(args.data_dir)
    rekap = Path(args.rekap)
    report_dir = Path(args.report_dir)

    if not rekap.is_file():
        log(f"ERR rekap tidak ditemukan: {rekap}")
        return 2

    log(f"Load data dari: {rekap}")
    rows = load_rows_from_xlsx(data_dir, rekap)
    rows = prepare_rows(rows)
    log(f"Data valid (NIK 16 digit unik): {len(rows)}")

    if args.nik:
        wanted = {norm_nik(x) for x in args.nik}
        rows = [r for r in rows if r["nik"] in wanted]
        log(f"Filter NIK: {len(rows)}")

    if args.start > 0:
        rows = rows[args.start:]
        log(f"Skip start {args.start}, sisa {len(rows)}")

    if args.limit and args.limit > 0:
        rows = rows[: args.limit]
        log(f"Limit: {len(rows)}")

    if args.dry_run:
        for r in rows[:80]:
            log(f"DRY {r['nik']} {r['nama_lengkap']} {r.get('kecamatan','')}/{r.get('desa','')} foto={'Y' if r.get('foto_path') else 'N'} ktp={'Y' if r.get('ktp_path') else 'N'}")
        if len(rows) > 80:
            log(f"... {len(rows)-80} lagi")
        return 0

    results: list[dict] = []
    scan_summary = None

    if mode in ("all", "daftar"):
        results, scan_summary = proses_daftar(rows, args.delay)
    else:  # cek
        log(f"== CEK STATUS TERDAFTAR ({len(rows)} NIK) ==")
        terdaftar = belum = cek_gagal = 0
        for i, r in enumerate(rows, 1):
            nik = r["nik"]
            nama = r["nama_lengkap"]
            log(f"[CEK {i}/{len(rows)}] {nik} {nama}")
            try:
                s = with_retry(lambda r=r: scan_member(r), percobaan=3, jeda=2.0, nama=f"cek {nik}")
            except Exception as e:
                s = {"status": "gagal", "nik": nik, "nama": nama, "alasan": str(e)}
            base = {"nik": nik, "nama": nama, "kecamatan": r.get("kecamatan",""), "desa": r.get("desa") or r.get("kelurahan","")}
            if s["status"] == "terdaftar":
                terdaftar += 1
                results.append({**base, "status": "ok", "alasan": s.get("alasan", "terdaftar")})
                log(f"  TERDAFTAR: {s.get('alasan','')}")
            elif s["status"] == "belum":
                belum += 1
                results.append({**base, "status": "skip", "alasan": s.get("alasan", "belum terdaftar")})
                log(f"  BELUM: {s.get('alasan','')}")
            else:
                cek_gagal += 1
                results.append({**base, "status": "gagal", "alasan": s.get("alasan", "cek gagal")})
                log(f"  GAGAL CEK: {s.get('alasan','')}")
            if args.delay > 0 and i < len(rows):
                time.sleep(args.delay)
        scan_summary = {"total": len(rows), "terdaftar": terdaftar, "belum": belum, "gagal_cek": cek_gagal}

    ok = sum(1 for r in results if r.get("status") == "ok")
    skip = sum(1 for r in results if r.get("status") == "skip")
    gagal = sum(1 for r in results if r.get("status") == "gagal")

    report = {
        "waktu": datetime.now().isoformat(timespec="seconds"),
        "mode": args.mode,
        "total": len(rows),
        "ok": ok,
        "skip": skip,
        "gagal": gagal,
        "total_sudah_terdaftar": int((scan_summary or {}).get("terdaftar", 0)),
        "scan_summary": scan_summary,
        "results": results,
    }

    rp = save_report(report, report_dir)
    log(f"Laporan JSON: {rp}")
    log(f"Laporan CSV : {rp.with_suffix('.csv')}")
    log(f"Laporan TXT : {rp.with_suffix('.txt')}")
    if report.get("aslinmas_user_sheet"):
        log(f"Sheet user  : {report.get('aslinmas_user_sheet')}")

    ringkasan_md = HERE / "ringkasan_aslinmas.md"
    tulis_ringkasan(report, ringkasan_md)
    log(f"Ringkasan MD: {ringkasan_md}")

    if scan_summary:
        log(f"Scan: terdaftar={scan_summary['terdaftar']} belum={scan_summary['belum']} gagal_cek={scan_summary['gagal_cek']}")
    log(f"Ringkasan: ok={ok} skip={skip} gagal={gagal} total={len(rows)}")

    return 0 if gagal == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
