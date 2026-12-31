"""Tuning GoogleMapsScraper untuk workbook "3175 Data Tambahan Kategori F.xlsx".

Skrip ini:
- Membaca sheet "Data" dengan openpyxl (format, merge, komentar, validasi,
  conditional formatting, dan formula Rekap tetap utuh).
- Memproses HANYA baris yang kolom W (Status Keberadaan Usaha) masih kosong.
- Membangun keyword dari nama_usaha, alamat_usaha, desa_l, kec_l, kab_l.
- Menjalankan job batch ke API gosom/google-maps-scraper (localhost:8080).
- Mencocokkan hasil Google Maps ke nama usaha + lokasi Jakarta Utara.
- Menulis W ("Ditemukan"/"Tidak Ditemukan"), X ("Ditambahkan"), dan Z
  mengikuti pola baris yang sudah terisi.
- Menyimpan workbook secara inkremental (atomic replace) setiap batch berubah.

Mode:
- normal : scraping via backend lalu tulis hasil.
- --dry-run : tampilkan rencana (jumlah baris, keyword) tanpa mengubah file
  dan tanpa memanggil backend.
- --limit / --rows : batasi baris untuk uji coba.

Jika backend tidak dapat dihubungi, baris yang belum sempat diproses
DITINGGALKAN kosong (tidak ditandai "Tidak Ditemukan") agar aman diulang.
"""

import argparse
import datetime
import io
import json
import os
import re
import sys
import time
from collections import defaultdict

import openpyxl
import pandas as pd
import requests
from fuzzywuzzy import fuzz

DEFAULT_FILE = "3175 Data Tambahan Kategori F.xlsx"
DEFAULT_SHEET = "Data"
DEFAULT_BASE_URL = "http://localhost:8080/api/v1"

COL_W = "Status Keberadaan Usaha"
COL_X = "Rekomendasi"
COL_Y = "Catatan"
COL_Z = "cek"

STATUS_FOUND = "Ditemukan"
STATUS_NOT_FOUND = "Tidak Ditemukan"
REKOMENDASI_DEFAULT = "Ditambahkan"
Z_NOT_FOUND = "Tidak ditemukan di survei rutin dan pencarian google"

LEGAL_TOKENS = {
    "PT",
    "CV",
    "TBK",
    "PERSERO",
    "PERSEROAN",
    "TERBATAS",
    "CO",
    "LTD",
    "LIMITED",
    "INC",
}
GENERIC_EXTRA_TOKENS = {
    "INDONESIA",
    "JAKARTA",
    "OFFICE",
    "KANTOR",
    "GROUP",
    "GENERAL",
    "DEVELOPMENT",
    "YARD",
    "JASA",
    "CREC",
}


class BackendUnavailable(RuntimeError):
    pass


def log(msg):
    print(f"[{datetime.datetime.now().strftime('%H:%M:%S')}] {msg}", flush=True)


def safe_str(value):
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    return str(value).strip()


def clean_region(value):
    """'[75] JAKARTA UTARA' -> 'JAKARTA UTARA'; '[000] 000' -> ''."""
    s = safe_str(value)
    if not s:
        return ""
    s = re.sub(r"^\[\d+\]\s*", "", s).strip()
    if not s or set(s) <= {"0"}:
        return ""
    return s


def normalize_name(value):
    s = safe_str(value).upper()
    s = s.replace("&", " DAN ")
    s = re.sub(r"[^A-Z0-9\s]", " ", s)
    tokens = [t for t in s.split() if t not in LEGAL_TOKENS]
    return " ".join(tokens)


def normalize_address(value):
    s = safe_str(value).upper()
    s = s.replace("&", " DAN ")
    s = re.sub(r"[^A-Z0-9\s]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def legal_forms(value):
    tokens = re.findall(r"[A-Z]+", safe_str(value).upper())
    return {t for t in tokens if t in ("PT", "CV")}


def is_acronym(extra, shorter_tokens):
    if len(extra) < 2 or len(extra) > 5:
        return False
    initials = [t[0] for t in shorter_tokens if t]
    if set(extra) <= set(initials):
        return True
    idx = 0
    for ch in initials:
        if idx < len(extra) and ch == extra[idx]:
            idx += 1
    return idx == len(extra)


def name_similarity(a, b):
    """Skor 0-100; 0 berarti ditolak (beda bentuk badan hukum / token penting)."""
    forms_a, forms_b = legal_forms(a), legal_forms(b)
    if forms_a and forms_b and not (forms_a & forms_b):
        return 0

    na, nb = normalize_name(a), normalize_name(b)
    if not na or not nb:
        return 0
    if na == nb:
        return 100

    score = fuzz.token_sort_ratio(na, nb)
    ta, tb = set(na.split()), set(nb.split())
    if score >= 92:
        return score

    # Nama yang lebih pendek/panjang hanya boleh lolos jika token tambahannya
    # generik (mis. akhiran "INDONESIA"/"OFFICE"), akronim, atau varian brand.
    if ta <= tb or tb <= ta:
        shorter = ta if ta <= tb else tb
        extra = (tb - ta) if ta <= tb else (ta - tb)
        for tok in extra:
            if tok in GENERIC_EXTRA_TOKENS:
                continue
            if is_acronym(tok, shorter):
                continue
            if any(
                len(st) >= 4 and (tok.startswith(st) or st.startswith(tok))
                for st in shorter
            ):
                continue
            return 0
        return max(score, 88)
    return 0


def parse_coord(value):
    s = safe_str(value)
    if not s:
        return None
    try:
        v = float(s)
        if pd.isna(v):
            return None
        return v
    except (TypeError, ValueError):
        return None


def row_values(ws, headers, row_idx):
    return {
        name: ws.cell(row=row_idx, column=col_idx).value
        for name, col_idx in headers.items()
    }


def make_row_record(ws, headers, row_idx):
    vals = row_values(ws, headers, row_idx)
    return {
        "excel_row": row_idx,
        "nama_usaha": safe_str(vals.get("nama_usaha")),
        "nama_komersial": safe_str(vals.get("nama_komersial")),
        "alamat_usaha": safe_str(vals.get("alamat_usaha")),
        "desa_l": clean_region(vals.get("desa_l")),
        "kec_l": clean_region(vals.get("kec_l")),
        "kab_l": clean_region(vals.get("kab_l")),
        "w_value": vals.get(COL_W),
    }


def _dedup_append(parts, text, existing_upper):
    t = safe_str(text)
    if not t:
        return
    if t.upper() in existing_upper:
        return
    parts.append(t)
    existing_upper.add(t.upper())


def build_keywords(row):
    """Return (primary_keyword, fallback_keyword)."""
    name = row["nama_usaha"] or row["nama_komersial"]
    name_part = " ".join(name.split())

    # 1) Keyword utama: nama + alamat + wilayah (desa/kec/kab yang valid)
    parts = [name_part]
    seen = set()
    if row["alamat_usaha"]:
        _dedup_append(parts, row["alamat_usaha"], seen)
    for text in (row["desa_l"], row["kec_l"], row["kab_l"]):
        if text:
            _dedup_append(parts, text, seen)
    primary = " ".join(p.strip() for p in parts if safe_str(p)).strip()
    if not primary:
        primary = name_part

    # 2) Fallback: nama + wilayah valid (tanpa alamat panjang)
    fb_parts = [name_part]
    fb_seen = set()
    for text in (row["desa_l"], row["kec_l"], row["kab_l"]):
        if text:
            _dedup_append(fb_parts, text, fb_seen)
    fallback = " ".join(p.strip() for p in fb_parts if safe_str(p)).strip()
    if not fallback:
        fallback = name_part
    return primary, fallback


def is_blank(value):
    return value is None or (isinstance(value, str) and value.strip() == "")


def score_result(row, result):
    title = safe_str(result.get("title"))
    address = safe_str(result.get("address"))
    lat = parse_coord(result.get("latitude"))
    lon = parse_coord(result.get("longitude"))

    name_candidates = [row["nama_usaha"]]
    if row["nama_komersial"] and row["nama_komersial"] != row["nama_usaha"]:
        name_candidates.append(row["nama_komersial"])
    name_score = max(
        (name_similarity(n, title) for n in name_candidates if n), default=0
    )

    addr_score = (
        fuzz.token_sort_ratio(
            normalize_address(row["alamat_usaha"]), normalize_address(address)
        )
        if row["alamat_usaha"] and address
        else 0
    )
    return {
        "name_score": name_score,
        "addr_score": addr_score,
        "location_ok": True,
        "title": title,
        "address": address,
        "latitude": lat,
        "longitude": lon,
        "category": safe_str(result.get("category")),
        "website": safe_str(result.get("website")),
        "phone": safe_str(result.get("phone")),
    }


def match_batch(rows, results, threshold):
    """Cocokkan grup hasil (input_id) ke baris batch; satu grup hanya untuk satu baris."""
    groups = defaultdict(list)
    for res in results:
        gid = safe_str(res.get("input_id"))
        if not gid:
            gid = "__single_group__"
        groups[gid].append(res)

    candidates = []
    for gi, (_gid, group_results) in enumerate(groups.items()):
        for ri, row in enumerate(rows):
            best = None
            for res in group_results:
                scored = score_result(row, res)
                if not scored["location_ok"] or scored["name_score"] < threshold:
                    continue
                if best is None or (
                    scored["name_score"],
                    scored["addr_score"],
                ) > (best["name_score"], best["addr_score"]):
                    best = scored
            if best is not None:
                candidates.append(
                    (
                        best["name_score"],
                        best["addr_score"],
                        gi,
                        ri,
                        best,
                    )
                )

    candidates.sort(key=lambda x: (x[0], x[1]), reverse=True)
    assigned_groups = set()
    assigned_rows = {}
    for _ns, _as, gi, ri, best in candidates:
        if gi in assigned_groups or ri in assigned_rows:
            continue
        assigned_groups.add(gi)
        assigned_rows[ri] = best
    return assigned_rows


class MapsBackend:
    def __init__(self, base_url, timeout=900, lang="id", zoom=15, radius=1500, depth=1):
        self.base_url = base_url.rstrip("/")
        self.timeout = timeout
        self.lang = lang
        self.zoom = zoom
        self.radius = radius
        self.depth = depth
        self.session = requests.Session()

    def _delete_job(self, job_id):
        try:
            self.session.delete(f"{self.base_url}/jobs/{job_id}", timeout=15)
        except Exception:
            pass

    def scrape_keywords(self, keywords, job_name=None):
        if not keywords:
            return []
        payload = {
            "name": job_name
            or f"job3175_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}",
            "keywords": list(keywords),
            "lang": self.lang,
            "zoom": self.zoom,
            "radius": self.radius,
            "depth": self.depth,
            "fast_mode": False,
            "max_time": 3600,
        }
        try:
            res = self.session.post(
                f"{self.base_url}/jobs", json=payload, timeout=30
            )
        except requests.exceptions.ConnectionError as exc:
            raise BackendUnavailable(
                f"Backend scraper tidak dapat dihubungi di {self.base_url}: {exc}"
            ) from exc
        if res.status_code >= 400:
            raise RuntimeError(f"POST /jobs gagal {res.status_code}: {res.text[:300]}")
        job_id = res.json().get("id")
        if not job_id:
            raise RuntimeError(f"Job ID tidak ditemukan: {res.text[:300]}")

        start = time.time()
        try:
            while True:
                try:
                    poll = self.session.get(
                        f"{self.base_url}/jobs/{job_id}", timeout=30
                    )
                except requests.exceptions.ConnectionError as exc:
                    raise BackendUnavailable(
                        f"Koneksi ke backend terputus saat polling: {exc}"
                    ) from exc
                if poll.status_code >= 400:
                    raise RuntimeError(
                        f"GET /jobs/{job_id} gagal {poll.status_code}: {poll.text[:200]}"
                    )
                data = poll.json()
                status = str(
                    data.get("Status") or data.get("status") or ""
                ).strip().lower()
                if status == "ok":
                    break
                if status in ("error", "failed"):
                    raise RuntimeError(f"Job {job_id} berstatus {status}")
                if time.time() - start > self.timeout:
                    raise TimeoutError(
                        f"Job {job_id} timeout setelah {self.timeout}s (status={status})"
                    )
                time.sleep(2)

            try:
                dl = self.session.get(
                    f"{self.base_url}/jobs/{job_id}/download", timeout=60
                )
            except requests.exceptions.ConnectionError as exc:
                raise BackendUnavailable(
                    f"Koneksi ke backend terputus saat download: {exc}"
                ) from exc
            if dl.status_code != 200 or dl.text.lstrip().startswith("<!DOCTYPE"):
                raise RuntimeError(
                    f"Download CSV job {job_id} gagal/rusak (status={dl.status_code})"
                )
            if not dl.text.strip():
                return []
            try:
                df = pd.read_csv(io.StringIO(dl.text), on_bad_lines="skip")
            except Exception as exc:
                raise RuntimeError(f"CSV job {job_id} tidak bisa diparse: {exc}") from exc
            if df.empty:
                return []
            return df.where(pd.notna(df), None).to_dict("records")
        finally:
            self._delete_job(job_id)


def save_workbook_atomic(wb, path):
    tmp_path = path + ".tmp.xlsx"
    try:
        wb.calculation.fullCalcOnLoad = True
    except Exception:
        pass
    try:
        wb.save(tmp_path)
        os.replace(tmp_path, path)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass


def append_audit(path, record):
    if not path:
        return
    with open(path, "a", encoding="utf-8") as f:
        f.write(json.dumps(record, ensure_ascii=False) + "\n")


def parse_args(argv=None):
    parser = argparse.ArgumentParser(
        description="Scraper/tuner workbook 3175 Data Tambahan Kategori F"
    )
    parser.add_argument("--file", default=DEFAULT_FILE, help="Path workbook .xlsx")
    parser.add_argument("--sheet", default=DEFAULT_SHEET, help="Nama sheet data")
    parser.add_argument("--backend", default=DEFAULT_BASE_URL, help="Base URL API")
    parser.add_argument(
        "--batch-size", type=int, default=16, help="Jumlah keyword per job batch"
    )
    parser.add_argument(
        "--threshold",
        type=int,
        default=88,
        help="Ambang skor kemiripan nama (0-100)",
    )
    parser.add_argument(
        "--timeout", type=int, default=900, help="Timeout tunggu per batch (detik)"
    )
    parser.add_argument(
        "--limit", type=int, default=0, help="Proses maksimal N baris kosong (0=semua)"
    )
    parser.add_argument(
        "--rows",
        default="",
        help="Filter baris Excel tertentu, contoh: 30,31,42 (kosong=semua)",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Tampilkan rencana tanpa memanggil backend/mengubah workbook",
    )
    parser.add_argument(
        "--audit",
        default="",
        help="Path JSONL opsional untuk merekam hasil pencocokan",
    )
    return parser.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    file_path = args.file
    if not os.path.exists(file_path):
        log(f"ERROR: File tidak ditemukan: {file_path}")
        return 1

    log(f"Membuka workbook: {file_path}")
    wb = openpyxl.load_workbook(file_path)
    if args.sheet not in wb.sheetnames:
        log(f"ERROR: Sheet '{args.sheet}' tidak ditemukan ({wb.sheetnames})")
        return 1
    ws = wb[args.sheet]

    header_values = [c.value for c in ws[1]]
    headers = {}
    for idx, val in enumerate(header_values, start=1):
        if val is not None and str(val).strip():
            headers[str(val).strip()] = idx
    required = ["nama_usaha", "nama_komersial", "alamat_usaha", "desa_l", "kec_l", "kab_l", COL_W, COL_X, COL_Z]
    missing = [c for c in required if c not in headers]
    if missing:
        log(f"ERROR: Kolom wajib tidak ada di header: {missing}")
        return 1

    w_ok = str(STATUS_FOUND).strip().lower()
    w_no = str(STATUS_NOT_FOUND).strip().lower()

    all_blank_rows = []
    for r in range(2, ws.max_row + 1):
        if is_blank(ws.cell(row=r, column=headers[COL_W]).value):
            all_blank_rows.append(r)

    selected_rows = list(all_blank_rows)
    if args.rows:
        wanted = set()
        for part in args.rows.split(","):
            part = part.strip()
            if part:
                try:
                    wanted.add(int(part))
                except ValueError:
                    log(f"ERROR: --rows tidak valid: {part}")
                    return 2
        selected_rows = [r for r in selected_rows if r in wanted]
        not_found_rows = sorted(wanted - set(selected_rows))
        if not_found_rows:
            log(
                f"Catatan: baris diminta tapi bukan W blank / tidak ada: {not_found_rows[:20]}"
            )
    if args.limit and args.limit > 0:
        selected_rows = selected_rows[: args.limit]

    log(f"Total baris W kosong di sheet: {len(all_blank_rows)}")
    log(f"Baris target diproses: {len(selected_rows)}")

    records = [make_row_record(ws, headers, r) for r in selected_rows]

    if args.dry_run:
        if not records:
            log("Tidak ada baris target.")
            return 0
        log("=== DRY RUN (tidak memanggil backend / tidak mengubah file) ===")
        sample_n = min(10, len(records))
        for rec in records[:sample_n]:
            primary, fallback = build_keywords(rec)
            log(
                f"Row {rec['excel_row']}: {rec['nama_usaha']}\n"
                f"    primary : {primary[:220]}\n"
                f"    fallback: {fallback[:220]}"
            )
        log(
            f"Ringkasan: {len(records)} baris siap diproses; "
            f"{len(all_blank_rows) - len(selected_rows)} baris W kosong lain dibiarkan."
        )
        return 0

    backend = MapsBackend(args.backend, timeout=args.timeout)
    phase1_ok = set()
    phase2_ok = set()
    match_info = {}

    def apply_found(rec, info, phase):
        row_idx = rec["excel_row"]
        ws.cell(row=row_idx, column=headers[COL_W]).value = STATUS_FOUND
        xcell = ws.cell(row=row_idx, column=headers[COL_X])
        if is_blank(xcell.value):
            xcell.value = REKOMENDASI_DEFAULT
        match_info[row_idx] = info
        log(
            f"  [FOUND p{phase}] row {row_idx}: {rec['nama_usaha']} -> "
            f"{info['title']} (name={info['name_score']} addr={info['addr_score']})"
        )
        append_audit(
            args.audit,
            {
                "row": row_idx,
                "nama_usaha": rec["nama_usaha"],
                "status": STATUS_FOUND,
                "phase": phase,
                "name_score": info["name_score"],
                "addr_score": info["addr_score"],
                "title": info["title"],
                "address": info["address"],
                "latitude": info["latitude"],
                "longitude": info["longitude"],
                "website": info["website"],
                "phone": info["phone"],
                "category": info["category"],
            },
        )

    def process_phase(records_to_process, phase, keyword_index):
        if not records_to_process:
            return
        label = "utama (nama+alamat+wilayah)" if phase == 1 else "fallback (nama+wilayah)"
        log(f"=== FASE {phase}: {len(records_to_process)} keyword {label} ===")
        queue = [
            records_to_process[i : i + args.batch_size]
            for i in range(0, len(records_to_process), args.batch_size)
        ]
        batch_no = 0
        while queue:
            batch = queue.pop(0)
            batch_no += 1
            keywords = []
            for rec in batch:
                primary, fallback = build_keywords(rec)
                keywords.append(primary if keyword_index == 1 else fallback)
            try:
                t0 = time.time()
                results = backend.scrape_keywords(
                    keywords, job_name=f"ws3175_p{phase}_b{batch_no}_{int(time.time())}"
                )
                matched = match_batch(batch, results, args.threshold)
                changed = False
                for ri, info in matched.items():
                    rec = batch[ri]
                    row_idx = rec["excel_row"]
                    if is_blank(ws.cell(row=row_idx, column=headers[COL_W]).value):
                        apply_found(rec, info, phase)
                        changed = True
                for rec in batch:
                    (phase1_ok if phase == 1 else phase2_ok).add(rec["excel_row"])
                log(
                    f"  Batch {batch_no}: {len(batch)} keyword, {len(results)} hasil, "
                    f"{len(matched)} cocok, {time.time() - t0:.1f}s"
                )
                if changed:
                    save_workbook_atomic(wb, file_path)
                    log("  Workbook disimpan incremental.")
            except BackendUnavailable as exc:
                log(f"ERROR BACKEND: {exc}. Baris batch ini dibiarkan kosong.")
                return False
            except Exception as exc:
                if len(batch) > 1:
                    mid = len(batch) // 2
                    log(
                        f"  [!] Batch {batch_no} gagal ({exc}); dipecah jadi "
                        f"{mid} + {len(batch) - mid} keyword."
                    )
                    queue.insert(0, batch[mid:])
                    queue.insert(0, batch[:mid])
                else:
                    log(
                        f"  [!] Row {batch[0]['excel_row']} gagal di fase {phase}: {exc}"
                    )
        return True

    try:
        target_records = records
        if not process_phase(target_records, 1, 1):
            log("Proses dihentikan karena backend tidak tersedia; progress aman.")
            return 1

        unmatched_after_p1 = [
            rec
            for rec in target_records
            if rec["excel_row"] in phase1_ok
            and is_blank(ws.cell(row=rec["excel_row"], column=headers[COL_W]).value)
        ]
        log(f"Setelah fase 1: {len(target_records) - len(unmatched_after_p1)} ditemukan, {len(unmatched_after_p1)} belum cocok.")
        if unmatched_after_p1:
            if not process_phase(unmatched_after_p1, 2, 2):
                log(
                    "Backend berhenti di fase 2; baris tersisa W kosong (aman diulang)."
                )
                return 1

        # Tandai Tidak Ditemukan hanya untuk baris yang kedua fasenya sukses
        final_changed = False
        failed_rows = []
        for rec in target_records:
            row_idx = rec["excel_row"]
            if not is_blank(ws.cell(row=row_idx, column=headers[COL_W]).value):
                continue
            if row_idx in phase1_ok and row_idx in phase2_ok:
                ws.cell(row=row_idx, column=headers[COL_W]).value = STATUS_NOT_FOUND
                xcell = ws.cell(row=row_idx, column=headers[COL_X])
                if is_blank(xcell.value):
                    xcell.value = REKOMENDASI_DEFAULT
                zcell = ws.cell(row=row_idx, column=headers[COL_Z])
                if is_blank(zcell.value):
                    zcell.value = Z_NOT_FOUND
                final_changed = True
                append_audit(
                    args.audit,
                    {
                        "row": row_idx,
                        "nama_usaha": rec["nama_usaha"],
                        "status": STATUS_NOT_FOUND,
                        "phase": 2,
                    },
                )
            else:
                failed_rows.append(row_idx)

        if final_changed:
            save_workbook_atomic(wb, file_path)
            log("Workbook disimpan setelah penandaan Tidak Ditemukan.")

        found_count = sum(1 for rec in target_records if rec["excel_row"] in match_info)
        not_found_count = len(target_records) - found_count - len(failed_rows)
        log("=== SELESAI ===")
        log(
            f"Target: {len(target_records)} | Ditemukan: {found_count} | "
            f"Tidak Ditemukan: {not_found_count} | Gagal/belum: {len(failed_rows)}"
        )
        if failed_rows:
            log(f"Baris gagal (masih kosong): {failed_rows[:30]}")
            return 1
        return 0
    except KeyboardInterrupt:
        log("STOP: Ctrl+C. Menyimpan progress workbook...")
        try:
            save_workbook_atomic(wb, file_path)
        except Exception as exc:
            log(f"Gagal menyimpan saat interrupt: {exc}")
        return 130


if __name__ == "__main__":
    sys.exit(main())
