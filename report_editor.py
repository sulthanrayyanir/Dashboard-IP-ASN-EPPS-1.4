# ============================================================
# report_editor.py
# Modul Report Editor – Laporan Personal ASN
# Integrasi Data IP ASN + Rekap Asesmen Psikotes
# ============================================================

import streamlit as st
import pandas as pd
import re
import copy
from io import BytesIO
from datetime import datetime as DateTime

# ============================================================
# CONSTANTS
# ============================================================

MAX_SCORES = {
    "Kualifikasi": 25,
    "Kompetensi": 40,
    "Kinerja": 30,
    "Disiplin": 5,
}

IQ_CATEGORY_MAP = [
    ("very superior",  "Very Superior",  "> 120"),
    ("superior",       "Superior",       "111–120"),
    ("average+",       "Average+",       "101–110"),
    ("above average",  "Average+",       "101–110"),
    ("average",        "Average",        "90–100"),
    ("below average",  "Below Average",  "< 90"),
]

KONDISI_MAP = {
    "baik":                ("Baik",               "3/3", 3),
    "perlu perhatian":     ("Butuh Perhatian",     "2/3", 2),
    "perlu pendampingan":  ("Butuh Pendampingan",  "1/3", 1),
}

IQ_LEVELS   = ["Below Average", "Average", "Average+", "Superior", "Very Superior"]
IQ_COLORS   = ["#ef4444",       "#f97316", "#eab308",  "#22c55e",  "#3b82f6"]
COND_LABELS = ["Butuh Pendampingan", "Butuh Perhatian", "Baik"]
COND_VALS   = [1, 2, 3]
COND_COLORS = ["#ef4444", "#f97316", "#22c55e"]


# ============================================================
# NORMALIZATION HELPERS
# ============================================================

def normalize_name(name: str) -> str:
    """Lowercase, strip, collapse spaces, remove trailing periods."""
    if pd.isna(name):
        return ""
    s = str(name).lower().strip()
    s = re.sub(r"\s+", " ", s)
    s = s.rstrip(".")
    return s


def normalize_iq(val) -> tuple:
    """Return (kategori, range_str) from raw IQ text."""
    if pd.isna(val) or str(val).strip() == "":
        return ("—", "—")
    key = str(val).strip().lower()
    for fragment, label, rng in IQ_CATEGORY_MAP:
        if fragment in key:
            return (label, rng)
    return (str(val).strip(), "—")


def normalize_kondisi(val) -> tuple:
    """Return (label, skor_str, skor_int) from raw kondisi text."""
    if pd.isna(val) or str(val).strip() == "":
        return ("—", "—", 0)
    key = str(val).strip().lower()
    for fragment, (label, skor_str, skor_int) in KONDISI_MAP.items():
        if fragment in key:
            return (label, skor_str, skor_int)
    return (str(val).strip(), "—", 0)


# ============================================================
# DATA LOADING
# ============================================================

def detect_header_row(df_raw: pd.DataFrame, keyword: str = "NAMA") -> int | None:
    """Scan rows to find the one containing `keyword` as a cell value."""
    for i in range(min(15, len(df_raw))):
        row_vals = [str(v).strip().upper() for v in df_raw.iloc[i] if str(v) != "nan"]
        if keyword.upper() in row_vals:
            return i
    return None


def load_psikotes(file) -> pd.DataFrame | None:
    """
    Load REKAP ASESMEN TASIK FINAL.xlsx.
    Detects header row dynamically; normalizes IQ and kondisi columns.
    Returns unified DataFrame with all sheets (TENDIK + DOSEN).
    """
    try:
        xl = pd.ExcelFile(file)
    except Exception as exc:
        st.error(f"Gagal membuka file psikotes: {exc}")
        return None

    all_dfs = []

    for sheet in xl.sheet_names:
        if sheet.strip().upper() not in ("TENDIK", "DOSEN"):
            continue

        df_raw = xl.parse(sheet, header=None)
        hdr_idx = detect_header_row(df_raw, "NAMA")

        if hdr_idx is None:
            st.warning(f"Sheet '{sheet}': kolom NAMA tidak ditemukan, dilewati.")
            continue

        df = xl.parse(sheet, header=hdr_idx)
        # Standardize column names
        df.columns = [str(c).strip().upper() for c in df.columns]

        if "NAMA" not in df.columns:
            continue

        # Drop rows without NAMA or with header-like content
        df = df.dropna(subset=["NAMA"])
        df = df[df["NAMA"].astype(str).str.strip() != ""]
        df = df[~df["NAMA"].astype(str).str.upper().isin(["NAMA", "NAN", "NO"])]

        # Add metadata
        df["ASSESSMENT_GROUP"] = sheet.strip().upper()
        df["NORMALIZED_NAME"]  = df["NAMA"].apply(normalize_name)

        # Normalize IQ
        if "POTENSI INTELEKTUAL" in df.columns:
            iq_parsed          = df["POTENSI INTELEKTUAL"].apply(normalize_iq)
            df["IQ_KATEGORI"]  = iq_parsed.apply(lambda x: x[0])
            df["IQ_RANGE"]     = iq_parsed.apply(lambda x: x[1])
        else:
            df["IQ_KATEGORI"] = "—"
            df["IQ_RANGE"]    = "—"

        # Normalize kondisi
        if "KONDISI PSIKOLOGIS" in df.columns:
            knd_parsed            = df["KONDISI PSIKOLOGIS"].apply(normalize_kondisi)
            df["KONDISI_LABEL"]   = knd_parsed.apply(lambda x: x[0])
            df["KONDISI_SKOR"]    = knd_parsed.apply(lambda x: x[2])
        else:
            df["KONDISI_LABEL"] = "—"
            df["KONDISI_SKOR"]  = 0

        all_dfs.append(df)

    if not all_dfs:
        st.error("File psikotes tidak mengandung sheet TENDIK atau DOSEN yang valid.")
        return None

    return pd.concat(all_dfs, ignore_index=True)


# ============================================================
# MATCHING ENGINE
# ============================================================

def match_individuals(df_ip: pd.DataFrame, df_psi: pd.DataFrame) -> list[dict]:
    """
    Match IP ASN rows to psikotes rows by normalized name.
    Returns list of match records:
    status: MATCHED_AUTO | NEEDS_REVIEW | UNMATCHED
    """
    df_ip = df_ip.copy()
    df_ip["_NRM"] = df_ip["Nama"].apply(normalize_name)

    # Build lookup: normalized_name -> [list of psi row indices]
    psi_lookup: dict[str, list] = {}
    for idx, row in df_psi.iterrows():
        nn = row["NORMALIZED_NAME"]
        psi_lookup.setdefault(nn, []).append(idx)

    results = []
    for ip_idx, ip_row in df_ip.iterrows():
        nn        = ip_row["_NRM"]
        nama_ip   = ip_row["Nama"]
        jabatan_ip = str(ip_row.get("Nama Jabatan", ""))
        candidates = psi_lookup.get(nn, [])

        if len(candidates) == 1:
            pi = candidates[0]
            results.append(_make_match(
                "MATCHED_AUTO", nama_ip, jabatan_ip, ip_idx, pi, df_psi
            ))

        elif len(candidates) > 1:
            # Try jabatan disambiguation
            jab_matches = [
                pi for pi in candidates
                if jabatan_ip.lower() in str(df_psi.loc[pi].get("JABATAN", "")).lower()
                or str(df_psi.loc[pi].get("JABATAN", "")).lower() in jabatan_ip.lower()
            ]
            if len(jab_matches) == 1:
                results.append(_make_match(
                    "MATCHED_AUTO", nama_ip, jabatan_ip, ip_idx, jab_matches[0], df_psi
                ))
            else:
                results.append({
                    "status":           "NEEDS_REVIEW",
                    "nama_ip":          nama_ip,
                    "jabatan_ip":       jabatan_ip,
                    "ip_idx":           ip_idx,
                    "psi_idx":          None,
                    "selected_psi_idx": None,
                    "nama_psi":         "—",
                    "jabatan_psi":      "—",
                    "group":            "—",
                    "candidates":       candidates,
                })

        else:
            results.append({
                "status":           "UNMATCHED",
                "nama_ip":          nama_ip,
                "jabatan_ip":       jabatan_ip,
                "ip_idx":           ip_idx,
                "psi_idx":          None,
                "selected_psi_idx": None,
                "nama_psi":         "—",
                "jabatan_psi":      "—",
                "group":            "—",
            })

    return results


def _make_match(status, nama_ip, jabatan_ip, ip_idx, pi, df_psi) -> dict:
    psi_row = df_psi.loc[pi]
    return {
        "status":           status,
        "nama_ip":          nama_ip,
        "jabatan_ip":       jabatan_ip,
        "ip_idx":           ip_idx,
        "psi_idx":          pi,
        "selected_psi_idx": pi,
        "nama_psi":         psi_row.get("NAMA", ""),
        "jabatan_psi":      psi_row.get("JABATAN", ""),
        "group":            psi_row.get("ASSESSMENT_GROUP", ""),
    }


# ============================================================
# RULE ENGINE
# ============================================================

def _safe_col(row: pd.Series, *keys) -> str:
    """Get first non-empty value from row by any of the given column names."""
    for k in keys:
        for col in row.index:
            if str(col).strip().upper() == k.strip().upper():
                v = row[col]
                if pd.notna(v) and str(v).strip() not in ("", "nan"):
                    return str(v).strip()
    return ""


def build_rule_package(ip_row: pd.Series, psi_row: pd.Series) -> dict:
    """
    Build the context package for a single matched individual.
    Calculates gaps, determines generation permissions per section,
    and sorts system priorities by gap size (Disiplin excluded).
    """
    ctx: dict = {}

    # ── IP ASN identity ──────────────────────────────────────
    ctx["nama"]   = str(ip_row.get("Nama", "")).strip()
    raw_nip       = ip_row.get("NIP", "")
    if pd.isna(raw_nip):
        ctx["nip"] = ""
    elif isinstance(raw_nip, float) and raw_nip.is_integer():
        ctx["nip"] = str(int(raw_nip))
    else:
        ctx["nip"] = str(raw_nip).strip()
    ctx["jabatan"] = str(ip_row.get("Nama Jabatan", "")).strip()
    ctx["satker"]  = str(ip_row.get("Satuan Kerja", "")).strip()

    # ── IP ASN scores ─────────────────────────────────────────
    def _score(col):
        v = ip_row.get(col, 0)
        return float(v) if pd.notna(v) else 0.0

    ctx["kualifikasi"] = _score("Kualifikasi")
    ctx["kompetensi"]  = _score("Kompetensi")
    ctx["kinerja"]     = _score("Kinerja")
    ctx["disiplin"]    = _score("Disiplin")
    ctx["total"]       = _score("Total")

    # ── Gaps ─────────────────────────────────────────────────
    ctx["gap_kualifikasi"] = max(0.0, MAX_SCORES["Kualifikasi"] - ctx["kualifikasi"])
    ctx["gap_kompetensi"]  = max(0.0, MAX_SCORES["Kompetensi"]  - ctx["kompetensi"])
    ctx["gap_kinerja"]     = max(0.0, MAX_SCORES["Kinerja"]     - ctx["kinerja"])
    ctx["gap_disiplin"]    = max(0.0, MAX_SCORES["Disiplin"]    - ctx["disiplin"])

    # ── Psikotes fields ───────────────────────────────────────
    ctx["iq_raw"]          = _safe_col(psi_row, "POTENSI INTELEKTUAL")
    ctx["iq_kategori"]     = _safe_col(psi_row, "IQ_KATEGORI")  or normalize_iq(ctx["iq_raw"])[0]
    ctx["iq_range"]        = _safe_col(psi_row, "IQ_RANGE")     or normalize_iq(ctx["iq_raw"])[1]
    ctx["kondisi_raw"]     = _safe_col(psi_row, "KONDISI PSIKOLOGIS")
    ctx["kondisi_kategori"]= _safe_col(psi_row, "KONDISI_LABEL") or normalize_kondisi(ctx["kondisi_raw"])[0]
    ctx["kondisi_skor"]    = int(_safe_col(psi_row, "KONDISI_SKOR") or normalize_kondisi(ctx["kondisi_raw"])[2])
    ctx["motivasi"]        = _safe_col(psi_row, "MOTIVASI DOMINAN")
    ctx["karakteristik"]   = _safe_col(psi_row, "KARAKTERISTIK KERJA")
    ctx["talenta"]         = _safe_col(psi_row, "POTENSI TALENTA")
    ctx["fokus"]           = _safe_col(psi_row, "FOKUS KONTRIBUSI")
    ctx["rekomendasi_karir"]= _safe_col(psi_row, "REKOMENDASI KARIR/PENEMPATAN")
    ctx["area_pengembangan"]= _safe_col(psi_row, "AREA PENGEMBANGAN")
    ctx["catatan"]         = _safe_col(psi_row, "CATATAN")
    ctx["group"]           = _safe_col(psi_row, "ASSESSMENT_GROUP")

    # ── Generation permissions ────────────────────────────────
    has_strength    = any([ctx["motivasi"], ctx["karakteristik"], ctx["talenta"]])
    has_weakness    = bool(ctx["area_pengembangan"])
    has_opportunity = any([ctx["talenta"], ctx["fokus"], ctx["rekomendasi_karir"]])
    has_threat      = (bool(ctx["area_pengembangan"])
                    and (ctx["gap_kompetensi"] > 0 or ctx["gap_kinerja"] > 0))
    has_comp_ctx    = any([ctx["iq_raw"], ctx["motivasi"], ctx["karakteristik"],
                        ctx["talenta"], ctx["area_pengembangan"]])
    has_perf_ctx    = any([ctx["fokus"], ctx["karakteristik"],
                        ctx["motivasi"], ctx["iq_raw"]])

    ctx["permissions"] = {
        "strength":                  has_strength,
        "weakness":                  has_weakness,
        "opportunity":               has_opportunity,
        "threat":                    has_threat,
        "competency_analysis":       has_comp_ctx,
        "performance_analysis":      has_perf_ctx,
        "qualification_recommendation": False,   # always editor
        "discipline_analysis":          False,   # never
    }

    # ── System priorities (by gap, Disiplin excluded) ─────────
    gaps = [
        ("Kualifikasi", ctx["gap_kualifikasi"]),
        ("Kompetensi",  ctx["gap_kompetensi"]),
        ("Kinerja",     ctx["gap_kinerja"]),
    ]
    gaps_sorted = sorted(gaps, key=lambda x: x[1], reverse=True)
    ctx["system_priorities"] = [
        {"dimension": d, "gap": g, "system_priority": i + 1}
        for i, (d, g) in enumerate(gaps_sorted)
    ]

    return ctx


# ============================================================
# DRAFT GENERATOR
# ============================================================

def _section(content, status, modified=False):
    return {"content": content, "status": status, "editor_modified": modified}


def generate_draft_sections(ctx: dict) -> dict:
    """
    Rule-based draft generation. No external AI.
    Produces editable sections for both pages of the report.
    """
    p = ctx["permissions"]
    secs: dict = {}

    # ── HALAMAN 1 ─────────────────────────────────────────────

    # Identitas
    secs["identitas"] = {
        "nama":    ctx["nama"],
        "nip":     ctx["nip"],
        "jabatan": ctx["jabatan"],
        "satker":  ctx["satker"],
        "status":  "generated",
        "editor_modified": False,
    }

    # Profil (visualization data)
    secs["profil"] = {
        "iq_kategori":    ctx["iq_kategori"],
        "iq_range":       ctx["iq_range"],
        "kondisi_kategori": ctx["kondisi_kategori"],
        "kondisi_skor":   ctx["kondisi_skor"],
        "status":         "generated" if (ctx["iq_raw"] or ctx["kondisi_raw"]) else "insufficient_data",
        "editor_modified": False,
    }

    # Kekuatan Utama
    if p["strength"]:
        parts = []
        if ctx["kondisi_raw"] and ctx["kondisi_skor"] >= 2:
            parts.append(
                f"Kondisi psikologis {ctx['kondisi_kategori'].lower()}, "
                f"dengan motivasi dominan: {ctx['motivasi']}."
            )
        elif ctx["motivasi"]:
            parts.append(f"Motivasi dominan: {ctx['motivasi']}.")
        if ctx["karakteristik"]:
            parts.append(ctx["karakteristik"])
        if ctx["talenta"]:
            parts.append(f"Potensi talenta: {ctx['talenta']}.")
        secs["kekuatan_utama"] = _section("\n".join(parts), "generated")
    else:
        secs["kekuatan_utama"] = _section("", "insufficient_data")

    # Area Pengembangan (sumber: POTENSI TALENTA + FOKUS KONTRIBUSI + AREA PENGEMBANGAN)
    if p["weakness"]:
        parts = []
        if ctx["area_pengembangan"]:
            parts.append(ctx["area_pengembangan"])
        if ctx["fokus"]:
            parts.append(f"Fokus kontribusi yang dapat dikembangkan: {ctx['fokus']}.")
        secs["area_pengembangan"] = _section("\n".join(parts), "generated")
    else:
        secs["area_pengembangan"] = _section("", "insufficient_data")

    # Rekomendasi Karier
    if ctx["rekomendasi_karir"]:
        secs["rekomendasi_karier"] = _section(ctx["rekomendasi_karir"], "generated")
    else:
        secs["rekomendasi_karier"] = _section("", "insufficient_data")

    # ── HALAMAN 2 ─────────────────────────────────────────────

    # SWOT – Strength
    if p["strength"]:
        parts = []
        if ctx["motivasi"]:
            parts.append(f"Motivasi dominan yang mendukung kinerja: {ctx['motivasi']}.")
        if ctx["talenta"]:
            parts.append(f"Diidentifikasi memiliki potensi talenta: {ctx['talenta']}.")
        if ctx["kondisi_skor"] >= 2:
            parts.append(
                f"Kondisi psikologis {ctx['kondisi_kategori'].lower()} "
                f"mendukung stabilitas performa kerja."
            )
        if ctx["iq_raw"] and ctx["iq_kategori"] not in ("—", "Below Average"):
            parts.append(f"Potensi intelektual kategori {ctx['iq_kategori']} ({ctx['iq_range']}).")
        secs["swot_strength"] = _section("\n".join(parts), "generated")
    else:
        secs["swot_strength"] = _section("", "insufficient_data")

    # SWOT – Weakness
    if p["weakness"]:
        parts = [f"Area yang masih perlu dikembangkan: {ctx['area_pengembangan']}."]
        if ctx["gap_kompetensi"] > 0:
            parts.append(
                f"Terdapat gap pada dimensi Kompetensi IP ASN sebesar "
                f"{ctx['gap_kompetensi']:.1f} poin dari nilai maksimum {MAX_SCORES['Kompetensi']}."
            )
        if ctx["gap_kinerja"] > 0:
            parts.append(
                f"Terdapat gap pada dimensi Kinerja IP ASN sebesar "
                f"{ctx['gap_kinerja']:.1f} poin dari nilai maksimum {MAX_SCORES['Kinerja']}."
            )
        secs["swot_weakness"] = _section("\n".join(parts), "generated")
    else:
        secs["swot_weakness"] = _section("", "insufficient_data")

    # SWOT – Opportunity
    if p["opportunity"]:
        parts = []
        if ctx["fokus"]:
            parts.append(f"Fokus kontribusi yang dapat dioptimalkan: {ctx['fokus']}.")
        if ctx["rekomendasi_karir"]:
            parts.append(f"Arah pengembangan karier: {ctx['rekomendasi_karir']}.")
        if ctx["talenta"]:
            parts.append(
                f"Potensi talenta '{ctx['talenta']}' dapat dikembangkan lebih lanjut "
                f"melalui program pengembangan yang terstruktur."
            )
        secs["swot_opportunity"] = _section("\n".join(parts), "generated")
    else:
        secs["swot_opportunity"] = _section("", "insufficient_data")

    # SWOT – Threat (tidak dipaksakan)
    if p["threat"]:
        parts = []
        if ctx["gap_kompetensi"] > 5:
            parts.append(
                f"Gap kompetensi sebesar {ctx['gap_kompetensi']:.1f} poin perlu segera "
                f"ditangani melalui intervensi pengembangan yang tepat."
            )
        if ctx["catatan"]:
            parts.append(f"Catatan asesmen psikolog: {ctx['catatan']}.")
        if parts:
            secs["swot_threat"] = _section("\n".join(parts), "generated")
        else:
            secs["swot_threat"] = _section("", "requires_editor_input")
    else:
        secs["swot_threat"] = _section("", "requires_editor_input")

    # Dimensi IP ASN – Kompetensi
    if p["competency_analysis"]:
        parts = [
            f"Nilai Kompetensi IP ASN: {ctx['kompetensi']:.1f} / {MAX_SCORES['Kompetensi']} "
            f"(Gap: {ctx['gap_kompetensi']:.1f})."
        ]
        if ctx["area_pengembangan"]:
            parts.append(
                f"Berdasarkan hasil asesmen, area pengembangan yang relevan mencakup: "
                f"{ctx['area_pengembangan']}."
            )
        if ctx["talenta"]:
            parts.append(
                f"Potensi talenta '{ctx['talenta']}' dapat dioptimalkan "
                f"untuk mendukung peningkatan kompetensi."
            )
        if ctx["motivasi"]:
            parts.append(
                f"Motivasi dominan ({ctx['motivasi']}) dapat menjadi faktor pendukung "
                f"dalam proses pengembangan kompetensi."
            )
        secs["dim_kompetensi"] = _section("\n".join(parts), "generated")
    else:
        secs["dim_kompetensi"] = _section(
            f"Nilai Kompetensi: {ctx['kompetensi']:.1f} / {MAX_SCORES['Kompetensi']}.",
            "insufficient_data"
        )

    # Dimensi IP ASN – Kinerja
    if p["performance_analysis"]:
        parts = [
            f"Nilai Kinerja IP ASN: {ctx['kinerja']:.1f} / {MAX_SCORES['Kinerja']} "
            f"(Gap: {ctx['gap_kinerja']:.1f})."
        ]
        if ctx["fokus"]:
            parts.append(
                f"Fokus kontribusi yang dapat mendukung optimalisasi kinerja: {ctx['fokus']}."
            )
        if ctx["karakteristik"]:
            parts.append(f"Karakteristik kerja yang relevan: {ctx['karakteristik']}.")
        if ctx["motivasi"]:
            parts.append(
                f"Motivasi dominan ({ctx['motivasi']}) berpotensi mendorong "
                f"pencapaian target kinerja secara konsisten."
            )
        secs["dim_kinerja"] = _section("\n".join(parts), "generated")
    else:
        secs["dim_kinerja"] = _section(
            f"Nilai Kinerja: {ctx['kinerja']:.1f} / {MAX_SCORES['Kinerja']}.",
            "insufficient_data"
        )

    # Dimensi – Kualifikasi (selalu editor)
    secs["dim_kualifikasi"] = _section("", "requires_editor_input")

    # Dimensi – Disiplin (tidak dianalisis, selalu)
    secs["dim_disiplin"] = {"content": None, "status": "no_analysis", "editor_modified": False}

    # ── Development Priorities ────────────────────────────────
    prio_dict: dict = {}
    for prio in ctx["system_priorities"]:
        dim = prio["dimension"]
        gap = prio["gap"]

        if dim == "Kompetensi" and p["competency_analysis"]:
            text = (
                f"Tingkatkan kompetensi melalui program pengembangan terstruktur. "
            )
            if ctx["area_pengembangan"]:
                text += f"Fokus pada: {ctx['area_pengembangan']}. "
            text += (
                f"Gap saat ini {gap:.1f} poin—berkontribusi langsung ke dimensi "
                f"Kompetensi (bobot 40% dalam IP ASN)."
            )
            status = "generated"

        elif dim == "Kinerja" and p["performance_analysis"]:
            text = "Optimalkan kontribusi kerja sesuai fokus jabatan. "
            if ctx["fokus"]:
                text += f"Arah kontribusi: {ctx['fokus']}. "
            text += (
                f"Gap saat ini {gap:.1f} poin—relevan bagi dimensi "
                f"Kinerja (bobot 30% dalam IP ASN)."
            )
            status = "generated"

        elif dim == "Kualifikasi":
            text   = ""
            status = "requires_editor_input"

        else:
            text   = ""
            status = "requires_editor_input"

        prio_dict[dim] = {
            "dimension":       dim,
            "gap":             gap,
            "system_priority": prio["system_priority"],
            "final_priority":  prio["system_priority"],
            "content":         text,
            "status":          status,
            "editor_modified": False,
        }

    secs["development_priorities"] = prio_dict
    secs["priority_order"]         = [p["dimension"] for p in ctx["system_priorities"]]
    secs["priority_overridden"]    = False

    # Snapshot context (read-only, for reset/export)
    secs["_ctx"] = copy.deepcopy(ctx)

    return secs


# ============================================================
# UI HELPERS
# ============================================================

STATUS_ICONS = {
    "generated":            "🟢",
    "insufficient_data":    "🔴",
    "requires_editor_input":"🟡",
    "no_analysis":          "⚫",
}
STATUS_LABELS = {
    "generated":            "Dibuat Otomatis",
    "insufficient_data":    "Data Tidak Memadai",
    "requires_editor_input":"Perlu Input Editor",
    "no_analysis":          "Tidak Dianalisis",
}

def status_badge(status: str) -> str:
    return f"{STATUS_ICONS.get(status,'⚪')} *{STATUS_LABELS.get(status, status)}*"


def progress_bar_html(pct: float, color: str) -> str:
    return (
        f'<div style="background:#e5e7eb;border-radius:8px;height:18px;margin:4px 0">'
        f'<div style="background:{color};width:{min(pct,100):.0f}%;height:100%;'
        f'border-radius:8px;transition:width .3s"></div></div>'
    )


def dim_color(pct: float) -> str:
    if pct >= 80:
        return "#22c55e"
    if pct >= 50:
        return "#f97316"
    return "#ef4444"


# ============================================================
# MAIN ENTRY POINT
# ============================================================

def show_report_editor():
    st.title("📝 Report Editor – Laporan Personal ASN")
    st.caption(
        "Buat, edit, dan ekspor laporan personal ASN berbasis "
        "data IP ASN dan hasil psikotes."
    )
    st.divider()

    # ── STEP 1: Upload ─────────────────────────────────────────
    with st.expander(
        "📂 Step 1: Upload Data",
        expanded=("re_df_ip" not in st.session_state
                or "re_df_psi" not in st.session_state),
    ):
        c1, c2 = st.columns(2)

        with c1:
            st.subheader("File PIP ASN")
            ip_file = st.file_uploader(
                "Upload File PIP ASN (.xlsx)", type=["xlsx"], key="re_ip_file"
            )
            if ip_file:
                df_ip = pd.read_excel(ip_file, header=6)
                df_ip = df_ip.dropna(subset=["Nama"])
                df_ip = df_ip[df_ip["Nama"].astype(str).str.strip() != ""]
                for col in ["Kualifikasi", "Kompetensi", "Kinerja", "Disiplin", "Total"]:
                    df_ip[col] = pd.to_numeric(df_ip[col], errors="coerce").fillna(0)
                st.session_state["re_df_ip"] = df_ip
                st.success(f"✅ {len(df_ip)} record IP ASN berhasil dimuat.")

        with c2:
            st.subheader("File Rekap Asesmen Psikotes")
            psi_file = st.file_uploader(
                "Upload File Rekap Asesmen (.xlsx)", type=["xlsx"], key="re_psi_file"
            )
            if psi_file:
                df_psi = load_psikotes(psi_file)
                if df_psi is not None:
                    st.session_state["re_df_psi"] = df_psi
                    groups = ", ".join(df_psi["ASSESSMENT_GROUP"].unique())
                    st.success(
                        f"✅ {len(df_psi)} record psikotes berhasil dimuat "
                        f"(Sheet: {groups})."
                    )

    if "re_df_ip" not in st.session_state or "re_df_psi" not in st.session_state:
        st.info("⬆️ Upload kedua file di atas untuk memulai.")
        return

    df_ip  = st.session_state["re_df_ip"]
    df_psi = st.session_state["re_df_psi"]

    # ── STEP 2: Matching ───────────────────────────────────────
    if st.button("🔄 Jalankan / Refresh Pencocokan Data", key="re_run_match"):
        with st.spinner("Mencocokkan data..."):
            st.session_state["re_matches"] = match_individuals(df_ip, df_psi)

    if "re_matches" not in st.session_state:
        with st.spinner("Mencocokkan data..."):
            st.session_state["re_matches"] = match_individuals(df_ip, df_psi)

    matches = st.session_state["re_matches"]

    with st.expander("🔗 Step 2: Pencocokan Data", expanded=True):
        matched      = [m for m in matches if m["status"] == "MATCHED_AUTO"]
        needs_review = [m for m in matches if m["status"] == "NEEDS_REVIEW"]
        unmatched    = [m for m in matches if m["status"] == "UNMATCHED"]

        mc1, mc2, mc3 = st.columns(3)
        mc1.metric("✅ Sudah Cocok",       len(matched))
        mc2.metric("⚠️ Perlu Verifikasi",  len(needs_review))
        mc3.metric("❌ Tidak Ditemukan",   len(unmatched))

        t_match, t_review, t_unmatched = st.tabs(
            ["✅ Sudah Cocok", "⚠️ Perlu Verifikasi", "❌ Tidak Ditemukan"]
        )

        with t_match:
            if matched:
                st.dataframe(
                    pd.DataFrame([{
                        "Nama IP ASN":   m["nama_ip"],
                        "Jabatan":       m["jabatan_ip"],
                        "Nama Psikotes": m["nama_psi"],
                        "Kelompok":      m["group"],
                    } for m in matched]),
                    use_container_width=True,
                )
            else:
                st.info("Belum ada data yang cocok otomatis.")

        with t_review:
            if needs_review:
                st.warning(
                    "Pilih data psikotes yang sesuai untuk setiap ASN berikut. "
                    "Konfirmasi akan disimpan ke sesi ini."
                )
                for i, m in enumerate(needs_review):
                    st.markdown(f"**{m['nama_ip']}** ({m['jabatan_ip']})")
                    options = ["— Pilih —"] + [
                        f"{df_psi.loc[pi, 'NAMA']} | "
                        f"{df_psi.loc[pi].get('JABATAN', '')} | "
                        f"{df_psi.loc[pi].get('ASSESSMENT_GROUP', '')}"
                        for pi in m.get("candidates", [])
                    ]
                    sel = st.selectbox(
                        f"Pasangan untuk {m['nama_ip']}",
                        options,
                        key=f"re_nr_{i}",
                    )
                    if sel != "— Pilih —":
                        sel_nama = sel.split(" | ")[0].strip()
                        for pi in m.get("candidates", []):
                            if str(df_psi.loc[pi, "NAMA"]).strip() == sel_nama:
                                m["selected_psi_idx"] = pi
                                m["status"]           = "MATCHED_AUTO"
                                m["nama_psi"]         = df_psi.loc[pi, "NAMA"]
                                m["jabatan_psi"]      = df_psi.loc[pi].get("JABATAN", "")
                                m["group"]            = df_psi.loc[pi].get("ASSESSMENT_GROUP", "")
                                m["psi_idx"]          = pi
                                break
            else:
                st.success("Tidak ada data yang perlu verifikasi manual. 🎉")

        with t_unmatched:
            if unmatched:
                st.dataframe(
                    pd.DataFrame([{
                        "Nama IP ASN": m["nama_ip"],
                        "Jabatan":     m["jabatan_ip"],
                    } for m in unmatched]),
                    use_container_width=True,
                )
                st.info(
                    "ASN di atas tidak memiliki pasangan data psikotes "
                    "dan tidak dapat dibuatkan laporan terintegrasi."
                )
            else:
                st.success("Semua ASN berhasil dicocokkan. 🎉")

    # ── STEP 3: Pilih ASN ──────────────────────────────────────
    available = [m for m in matches if m.get("selected_psi_idx") is not None]

    if not available:
        st.warning("Belum ada data yang berhasil dicocokkan.")
        return

    st.divider()
    st.subheader("📋 Step 3: Pilih ASN & Generate Draft")

    asn_options = {
        f"{m['nama_ip']} — {m['jabatan_ip']}": m
        for m in available
    }
    selected_label = st.selectbox(
        "Pilih ASN:",
        list(asn_options.keys()),
        key="re_sel_asn"
    )

    sel_match = asn_options[selected_label]
    ip_row    = df_ip.loc[sel_match["ip_idx"]]
    psi_row   = df_psi.loc[sel_match["selected_psi_idx"]]

    report_key = f"re_rpt_{sel_match['ip_idx']}"

    gc1, gc2 = st.columns([2, 1])
    with gc1:
        if st.button("⚡ Generate Draft Laporan", type="primary", key="re_gen_btn"):
            ctx = build_rule_package(ip_row, psi_row)
            st.session_state[report_key] = generate_draft_sections(ctx)
            st.success("✅ Draft berhasil dibuat! Lanjutkan ke tab editor di bawah.")
            st.rerun()
    with gc2:
        if report_key in st.session_state:
            if st.button("🗑️ Reset Draft", key="re_rst_btn"):
                del st.session_state[report_key]
                st.rerun()

    if report_key not in st.session_state:
        st.info("Klik **Generate Draft Laporan** untuk membuat draft otomatis.")
        return

    secs = st.session_state[report_key]
    ctx  = secs["_ctx"]

    # ── EDITOR TABS ────────────────────────────────────────────
    st.divider()
    tab1, tab2, tab3 = st.tabs(
        ["📄 Halaman 1 – Profil Personal",
        "📊 Halaman 2 – Analisis IP ASN",
        "👁️ Preview & Export"]
    )

    # ═══════════════════════════════
    # HALAMAN 1
    # ═══════════════════════════════
    with tab1:

        # ── Identitas ──
        st.markdown("### 🪪 Identitas")
        ic1, ic2 = st.columns(2)
        with ic1:
            secs["identitas"]["nama"]    = st.text_input("Nama",         value=secs["identitas"]["nama"],    key="ed_nama")
            secs["identitas"]["nip"]     = st.text_input("NIP",          value=secs["identitas"]["nip"],     key="ed_nip")
        with ic2:
            secs["identitas"]["jabatan"] = st.text_input("Jabatan",      value=secs["identitas"]["jabatan"], key="ed_jabatan")
            secs["identitas"]["satker"]  = st.text_input("Satuan Kerja", value=secs["identitas"]["satker"],  key="ed_satker")

        st.divider()

        # ── Visualisasi Profil ──
        st.markdown("### 📊 Ringkasan & Visualisasi Profil")
        vc1, vc2 = st.columns(2)

        with vc1:
            st.markdown("**Kemampuan Intelektual**")
            iq_kat = secs["profil"]["iq_kategori"]
            iq_rng = secs["profil"]["iq_range"]

            try:
                iq_idx = IQ_LEVELS.index(iq_kat)
            except ValueError:
                iq_idx = 1

            seg_cols = st.columns(len(IQ_LEVELS))
            for i, (lv, col_hex) in enumerate(zip(IQ_LEVELS, IQ_COLORS)):
                bg  = col_hex if i == iq_idx else "#e5e7eb"
                fg  = "white"  if i == iq_idx else "#6b7280"
                fw  = "bold"   if i == iq_idx else "normal"
                seg_cols[i].markdown(
                    f'<div style="background:{bg};color:{fg};text-align:center;'
                    f'padding:8px 2px;border-radius:6px;font-size:10px;'
                    f'font-weight:{fw}">{lv}</div>',
                    unsafe_allow_html=True,
                )

            st.markdown(f"**{iq_kat}** &nbsp;|&nbsp; Range: `{iq_rng}`")
            secs["profil"]["iq_kategori"] = st.text_input("Edit Kategori IQ",   value=iq_kat, key="ed_iq_kat")
            secs["profil"]["iq_range"]    = st.text_input("Edit Range IQ",      value=iq_rng, key="ed_iq_rng")

        with vc2:
            st.markdown("**Kondisi Psikologis**")
            cond_skor = secs["profil"]["kondisi_skor"]
            cond_kat  = secs["profil"]["kondisi_kategori"]

            cond_cols = st.columns(3)
            for i, (lb, vl, ch) in enumerate(zip(COND_LABELS, COND_VALS, COND_COLORS)):
                bg = ch         if vl == cond_skor else "#e5e7eb"
                fg = "white"    if vl == cond_skor else "#6b7280"
                fw = "bold"     if vl == cond_skor else "normal"
                cond_cols[i].markdown(
                    f'<div style="background:{bg};color:{fg};text-align:center;'
                    f'padding:12px 2px;border-radius:6px;font-size:10px;'
                    f'font-weight:{fw}">{lb}</div>',
                    unsafe_allow_html=True,
                )

            st.markdown(f"**{cond_kat}** &nbsp;|&nbsp; Skor: `{cond_skor}/3`")
            secs["profil"]["kondisi_kategori"] = st.text_input(
                "Edit Kondisi Psikologis", value=cond_kat, key="ed_cond_kat"
            )

        st.divider()

        # ── Kekuatan Utama ──
        st.markdown(f"### 💪 Kekuatan Utama &nbsp;&nbsp; {status_badge(secs['kekuatan_utama']['status'])}")
        if secs["kekuatan_utama"]["status"] == "insufficient_data":
            st.warning("Data tidak memadai untuk generate otomatis. Isi secara manual.")
        new_val = st.text_area(
            "Kekuatan Utama",
            value=secs["kekuatan_utama"]["content"],
            height=160, key="ed_kekuatan",
            label_visibility="collapsed",
            placeholder="Deskripsikan kekuatan utama individu berdasarkan hasil asesmen...",
        )
        if new_val != secs["kekuatan_utama"]["content"]:
            secs["kekuatan_utama"]["editor_modified"] = True
        secs["kekuatan_utama"]["content"] = new_val

        st.divider()

        # ── Area Pengembangan ──
        st.markdown(f"### 🎯 Area Pengembangan &nbsp;&nbsp; {status_badge(secs['area_pengembangan']['status'])}")
        if secs["area_pengembangan"]["status"] == "insufficient_data":
            st.warning("Data area pengembangan tidak tersedia. Isi secara manual.")
        new_val = st.text_area(
            "Area Pengembangan",
            value=secs["area_pengembangan"]["content"],
            height=160, key="ed_apd",
            label_visibility="collapsed",
            placeholder="Deskripsikan area yang perlu dikembangkan...",
        )
        if new_val != secs["area_pengembangan"]["content"]:
            secs["area_pengembangan"]["editor_modified"] = True
        secs["area_pengembangan"]["content"] = new_val

        st.divider()

        # ── Rekomendasi Karier ──
        st.markdown(f"### 🚀 Rekomendasi Karier &nbsp;&nbsp; {status_badge(secs['rekomendasi_karier']['status'])}")
        if secs["rekomendasi_karier"]["status"] == "insufficient_data":
            st.warning("Data rekomendasi karier tidak tersedia. Isi secara manual.")
        new_val = st.text_area(
            "Rekomendasi Karier",
            value=secs["rekomendasi_karier"]["content"],
            height=130, key="ed_rek",
            label_visibility="collapsed",
            placeholder="Tuliskan rekomendasi arah karier / penempatan...",
        )
        if new_val != secs["rekomendasi_karier"]["content"]:
            secs["rekomendasi_karier"]["editor_modified"] = True
        secs["rekomendasi_karier"]["content"] = new_val

    # ═══════════════════════════════
    # HALAMAN 2
    # ═══════════════════════════════
    with tab2:

        # ── SWOT ──
        st.markdown("### 🔷 Analisis SWOT & Keterkaitan dengan IP ASN")

        sw_c1, sw_c2 = st.columns(2)

        with sw_c1:
            # Strength
            st.markdown(f"**⚡ STRENGTH** &nbsp; {status_badge(secs['swot_strength']['status'])}")
            nv = st.text_area(
                "Strength", value=secs["swot_strength"]["content"],
                height=190, key="ed_swot_s",
                label_visibility="collapsed",
                placeholder="Kekuatan individu berdasarkan asesmen...",
            )
            if nv != secs["swot_strength"]["content"]:
                secs["swot_strength"]["editor_modified"] = True
            secs["swot_strength"]["content"] = nv

            st.markdown("---")

            # Weakness
            st.markdown(f"**⚠️ WEAKNESS** &nbsp; {status_badge(secs['swot_weakness']['status'])}")
            nv = st.text_area(
                "Weakness", value=secs["swot_weakness"]["content"],
                height=190, key="ed_swot_w",
                label_visibility="collapsed",
                placeholder="Area pengembangan / kelemahan yang perlu diperhatikan...",
            )
            if nv != secs["swot_weakness"]["content"]:
                secs["swot_weakness"]["editor_modified"] = True
            secs["swot_weakness"]["content"] = nv

        with sw_c2:
            # Opportunity
            st.markdown(f"**🌟 OPPORTUNITY** &nbsp; {status_badge(secs['swot_opportunity']['status'])}")
            nv = st.text_area(
                "Opportunity", value=secs["swot_opportunity"]["content"],
                height=190, key="ed_swot_o",
                label_visibility="collapsed",
                placeholder="Peluang pengembangan karier dan kompetensi...",
            )
            if nv != secs["swot_opportunity"]["content"]:
                secs["swot_opportunity"]["editor_modified"] = True
            secs["swot_opportunity"]["content"] = nv

            st.markdown("---")

            # Threat
            st.markdown(f"**🔴 THREAT** &nbsp; {status_badge(secs['swot_threat']['status'])}")
            if secs["swot_threat"]["status"] == "requires_editor_input":
                st.info(
                    "Data tidak memadai untuk generate Threat otomatis. "
                    "Isi secara manual jika diperlukan."
                )
            nv = st.text_area(
                "Threat", value=secs["swot_threat"]["content"],
                height=190, key="ed_swot_t",
                label_visibility="collapsed",
                placeholder="(Opsional) Risiko atau tantangan yang perlu diwaspadai...",
            )
            if nv != secs["swot_threat"]["content"]:
                secs["swot_threat"]["editor_modified"] = True
                if nv:
                    secs["swot_threat"]["status"] = "generated"
            secs["swot_threat"]["content"] = nv

        st.divider()

        # ── Keterkaitan Dimensi IP ASN ──
        st.markdown("### 📏 Keterkaitan dengan Dimensi IP ASN")

        dim_cfg = [
            ("Kualifikasi", "Kualifikasi (25%)", ctx["kualifikasi"],
            MAX_SCORES["Kualifikasi"], ctx["gap_kualifikasi"], "dim_kualifikasi"),
            ("Kompetensi",  "Kompetensi (40%)",  ctx["kompetensi"],
            MAX_SCORES["Kompetensi"],  ctx["gap_kompetensi"],  "dim_kompetensi"),
            ("Kinerja",     "Kinerja (30%)",     ctx["kinerja"],
            MAX_SCORES["Kinerja"],     ctx["gap_kinerja"],     "dim_kinerja"),
            ("Disiplin",    "Disiplin (5%)",     ctx["disiplin"],
            MAX_SCORES["Disiplin"],    ctx["gap_disiplin"],    "dim_disiplin"),
        ]

        for dim_key, dim_label, score, max_s, gap, sec_key in dim_cfg:
            pct   = score / max_s * 100 if max_s else 0
            color = dim_color(pct)

            with st.container():
                dc1, dc2 = st.columns([2, 3])

                with dc1:
                    st.markdown(f"**{dim_label}**")
                    st.markdown(
                        progress_bar_html(pct, color),
                        unsafe_allow_html=True,
                    )
                    st.markdown(f"`{score:.1f}` / `{max_s}` &nbsp;•&nbsp; Gap: **{gap:.1f}**")

                with dc2:
                    if sec_key == "dim_disiplin":
                        st.markdown(
                            "⚫ *Tidak ada analisis psikotes untuk dimensi Disiplin.*"
                        )
                    elif sec_key == "dim_kualifikasi":
                        st.markdown(status_badge("requires_editor_input"))
                        nv = st.text_area(
                            f"Rekomendasi {dim_label} (editor)",
                            value=secs[sec_key]["content"],
                            height=100, key=f"ed_{sec_key}",
                            label_visibility="collapsed",
                            placeholder="Isi rekomendasi pengembangan kualifikasi...",
                        )
                        if nv != secs[sec_key]["content"]:
                            secs[sec_key]["editor_modified"] = True
                        secs[sec_key]["content"] = nv
                    else:
                        st.markdown(status_badge(secs[sec_key]["status"]))
                        nv = st.text_area(
                            f"Narasi {dim_label}",
                            value=secs[sec_key]["content"],
                            height=130, key=f"ed_{sec_key}",
                            label_visibility="collapsed",
                        )
                        if nv != secs[sec_key]["content"]:
                            secs[sec_key]["editor_modified"] = True
                        secs[sec_key]["content"] = nv

            st.markdown("---")

        # ── Prioritas Pengembangan ──
        st.markdown("### 🏆 Hal-Hal yang Dapat Meningkatkan IP ASN")

        ph1, ph2 = st.columns([3, 1])
        with ph2:
            if secs.get("priority_overridden"):
                if st.button("🔄 Reset ke Prioritas Sistem", key="re_rst_prio"):
                    secs["priority_order"]      = [p["dimension"] for p in ctx["system_priorities"]]
                    secs["priority_overridden"] = False
                    for dim, pd_ in secs["development_priorities"].items():
                        for p in ctx["system_priorities"]:
                            if p["dimension"] == dim:
                                pd_["final_priority"] = p["system_priority"]
                    st.rerun()

        prio_order = secs.get("priority_order",
                            list(secs["development_priorities"].keys()))

        for rank, dim in enumerate(prio_order):
            if dim not in secs["development_priorities"]:
                continue
            pd_ = secs["development_priorities"][dim]

            with st.container():
                st.markdown(
                    f"**Prioritas {rank + 1}: {dim}** &nbsp; "
                    f"(Gap: {pd_['gap']:.1f}) &nbsp; {status_badge(pd_['status'])}"
                )
                if dim == "Kualifikasi":
                    st.info("Rekomendasi pengembangan Kualifikasi diisi oleh editor.")

                nv = st.text_area(
                    f"Rekomendasi {dim}",
                    value=pd_["content"],
                    height=100, key=f"ed_prio_{dim}",
                    label_visibility="collapsed",
                    placeholder=f"Isi rekomendasi pengembangan untuk dimensi {dim}...",
                )
                if nv != pd_["content"]:
                    pd_["editor_modified"]  = True
                    pd_["status"]           = "generated"
                pd_["content"] = nv

            st.markdown("---")

    # ═══════════════════════════════
    # PREVIEW & EXPORT
    # ═══════════════════════════════
    with tab3:
        pc1, pc2 = st.columns([3, 1])

        with pc2:
            st.markdown("#### 📥 Ekspor Word")
            word_bytes = export_to_word(secs, ctx)
            safe_fn = re.sub(r"[^\w\s-]", "", secs["identitas"]["nama"]).strip().replace(" ", "_")
            st.download_button(
                label="📄 Download .docx",
                data=word_bytes,
                file_name=f"Laporan_Personal_{safe_fn}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
            )
            st.caption("File Word siap diprint / dibagikan.")

        with pc1:
            render_preview(secs, ctx)

    # Persist edits
    st.session_state[report_key] = secs


# ============================================================
# PREVIEW RENDERER
# ============================================================

def render_preview(secs: dict, ctx: dict):
    ids    = secs["identitas"]
    profil = secs["profil"]

    st.markdown("---")
    st.markdown("## LAPORAN SINGKAT HASIL ASESMEN PEGAWAI")
    st.markdown("---")

    st.markdown("#### IDENTITAS")
    st.markdown(f"**Nama** : {ids['nama']}")
    if ids.get("nip"):
        st.markdown(f"**NIP** : {ids['nip']}")
    st.markdown(f"**Jabatan** : {ids['jabatan']}")
    if ids.get("satker"):
        st.markdown(f"**Satuan Kerja** : {ids['satker']}")

    st.markdown("---")
    st.markdown("#### RINGKASAN & VISUALISASI PROFIL")
    st.markdown(
        f"**Kemampuan Intelektual:** {profil['iq_kategori']} "
        f"({profil['iq_range']})"
    )
    st.markdown(
        f"**Kondisi Psikologis:** {profil['kondisi_kategori']} "
        f"({profil['kondisi_skor']}/3)"
    )

    for title, key in [
        ("KEKUATAN UTAMA",    "kekuatan_utama"),
        ("AREA PENGEMBANGAN", "area_pengembangan"),
        ("REKOMENDASI",       "rekomendasi_karier"),
    ]:
        st.markdown("---")
        st.markdown(f"#### {title}")
        content = secs[key]["content"]
        if content:
            for ln in content.split("\n"):
                if ln.strip():
                    st.markdown(f"- {ln.strip()}")
        else:
            st.markdown("*Belum diisi.*")

    st.markdown("---")
    st.markdown("---")
    st.markdown("## ANALISIS SWOT & KETERKAITAN DENGAN IP ASN")
    st.markdown(f"*Lampiran Laporan Asesmen – {ids['nama']}*")

    sw1, sw2 = st.columns(2)
    for col, (emoji, label, key) in zip(
        [sw1, sw2, sw1, sw2],
        [("⚡","STRENGTH","swot_strength"), ("🌟","OPPORTUNITY","swot_opportunity"),
        ("⚠️","WEAKNESS","swot_weakness"), ("🔴","THREAT","swot_threat")],
    ):
        with col:
            st.markdown(f"**{emoji} {label}**")
            content = secs[key]["content"]
            if content:
                for ln in content.split("\n"):
                    if ln.strip():
                        st.markdown(f"- {ln.strip()}")
            else:
                st.markdown("*Belum diisi / data tidak memadai.*")
            st.markdown("")

    st.markdown("---")
    st.markdown("#### KETERKAITAN DENGAN DIMENSI IP ASN")

    dim_preview = [
        ("Kualifikasi (25%)", ctx["kualifikasi"], MAX_SCORES["Kualifikasi"],
        ctx["gap_kualifikasi"], secs.get("dim_kualifikasi",{})),
        ("Kompetensi (40%)",  ctx["kompetensi"],  MAX_SCORES["Kompetensi"],
        ctx["gap_kompetensi"],  secs.get("dim_kompetensi",{})),
        ("Kinerja (30%)",     ctx["kinerja"],     MAX_SCORES["Kinerja"],
        ctx["gap_kinerja"],     secs.get("dim_kinerja",{})),
        ("Disiplin (5%)",     ctx["disiplin"],    MAX_SCORES["Disiplin"],
        ctx["gap_disiplin"],    secs.get("dim_disiplin",{})),
    ]

    for dname, score, max_s, gap, ddata in dim_preview:
        narasi = (ddata.get("content") or "")
        st.markdown(f"**{dname}**: `{score:.1f}` / `{max_s}` &nbsp;|&nbsp; Gap: **{gap:.1f}**")
        if "Disiplin" in dname:
            st.caption("*Tidak ada analisis psikotes untuk dimensi Disiplin.*")
        elif narasi:
            st.markdown(narasi)
        else:
            st.markdown("*Belum diisi.*")

    st.markdown("---")
    st.markdown("#### HAL-HAL YANG DAPAT MENINGKATKAN IP ASN")

    for rank, dim in enumerate(secs.get("priority_order", [])):
        if dim not in secs["development_priorities"]:
            continue
        pd_ = secs["development_priorities"][dim]
        st.markdown(f"**Prioritas {rank+1} – {dim}** (Gap: {pd_['gap']:.1f})")
        if pd_["content"]:
            st.markdown(pd_["content"])
        else:
            st.markdown("*Rekomendasi belum diisi.*")


# ============================================================
# WORD EXPORT
# ============================================================

def export_to_word(secs: dict, ctx: dict) -> bytes:
    """Generate dokumen Word dari data laporan secara aman."""
    from docx import Document
    from docx.shared import Pt, RGBColor, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from io import BytesIO
    from datetime import datetime as DateTime

    doc = Document()

    for sec in doc.sections:
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin = Cm(2.5)
        sec.right_margin = Cm(2.5)

    BLUE = RGBColor(0x1e, 0x40, 0xaf)

    def text_value(value, default=""):
        if value is None:
            return default
        value = str(value)
        return default if value.strip().lower() == "nan" else value

    def num_value(value, default=0.0):
        try:
            return float(value)
        except (TypeError, ValueError):
            return default

    def add_main_title(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(text_value(text))
        run.bold = True
        run.font.size = Pt(13)

    def add_sec_title(text):
        p = doc.add_paragraph()
        run = p.add_run(text_value(text))
        run.bold = True
        run.font.size = Pt(11)
        run.font.color.rgb = BLUE

    def add_kv(label, value):
        p = doc.add_paragraph()
        run = p.add_run(f"{text_value(label)}\t: ")
        run.bold = True
        p.add_run(text_value(value, "—"))

    def add_bullets(text):
        text = text_value(text)
        if not text.strip():
            doc.add_paragraph("• (belum diisi)")
            return
        for ln in text.splitlines():
            ln = text_value(ln).strip()
            if ln:
                doc.add_paragraph("• " + ln)

    def add_normal(text):
        doc.add_paragraph(text_value(text))

    ids = secs.get("identitas", {})
    profil = secs.get("profil", {})

    add_main_title("LAPORAN SINGKAT HASIL ASESMEN PEGAWAI")
    doc.add_paragraph()

    add_sec_title("IDENTITAS")
    add_kv("Nama", ids.get("nama"))
    if text_value(ids.get("nip")).strip():
        add_kv("NIP", ids.get("nip"))
    add_kv("Jabatan", ids.get("jabatan"))
    if text_value(ids.get("satker")).strip():
        add_kv("Satuan Kerja", ids.get("satker"))
    doc.add_paragraph()

    add_sec_title("RINGKASAN & VISUALISASI PROFIL")
    add_kv("Kemampuan Intelektual",
           f"{text_value(profil.get('iq_kategori'))} ({text_value(profil.get('iq_range'))})")
    add_kv("Kondisi Psikologis",
           f"{text_value(profil.get('kondisi_kategori'))} ({text_value(profil.get('kondisi_skor'))}/3)")
    doc.add_paragraph()

    add_sec_title("KEKUATAN UTAMA")
    add_bullets(secs.get("kekuatan_utama", {}).get("content"))
    doc.add_paragraph()

    add_sec_title("AREA PENGEMBANGAN")
    add_bullets(secs.get("area_pengembangan", {}).get("content"))
    doc.add_paragraph()

    add_sec_title("REKOMENDASI")
    add_bullets(secs.get("rekomendasi_karier", {}).get("content"))
    doc.add_paragraph()

    tbl = doc.add_table(rows=1, cols=2)
    tbl.style = "Table Grid"
    today = DateTime.now()
    bulan = ["Januari","Februari","Maret","April","Mei","Juni",
             "Juli","Agustus","September","Oktober","November","Desember"]
    today_str = f"{today.day} {bulan[today.month - 1]} {today.year}"
    tbl.cell(0, 0).text = "Mengetahui,\n( Jabatan Pimpinan )\n\n\n\n( ................................ )"
    tbl.cell(0, 1).text = f"Tasikmalaya, {today_str}\nPsikolog Pemeriksa,\n\n\n\n( ................................ )"

    doc.add_page_break()

    add_main_title("ANALISIS SWOT & KETERKAITAN DENGAN IP ASN")
    add_normal(f"Lampiran Laporan Asesmen – {text_value(ids.get('nama'))}")
    doc.add_paragraph()

    swot_tbl = doc.add_table(rows=2, cols=2)
    swot_tbl.style = "Table Grid"

    def fill_swot_cell(row, col, title, content):
        cell = swot_tbl.cell(row, col)
        cell.text = ""
        hdr = cell.paragraphs[0].add_run(text_value(title))
        hdr.bold = True
        hdr.font.size = Pt(10)
        body = text_value(content, "(Belum diisi / data tidak memadai)")
        if not body.strip():
            body = "(Belum diisi / data tidak memadai)"
        for ln in body.splitlines():
            ln = text_value(ln).strip()
            if ln:
                cell.add_paragraph("• " + ln)

    fill_swot_cell(0, 0, "STRENGTH", secs.get("swot_strength", {}).get("content"))
    fill_swot_cell(0, 1, "OPPORTUNITY", secs.get("swot_opportunity", {}).get("content"))
    fill_swot_cell(1, 0, "WEAKNESS", secs.get("swot_weakness", {}).get("content"))
    fill_swot_cell(1, 1, "THREAT", secs.get("swot_threat", {}).get("content"))

    doc.add_paragraph()
    add_sec_title("KETERKAITAN DENGAN DIMENSI IP ASN")
    add_normal(
        "Indeks Profesionalitas ASN (IP ASN) terdiri atas 4 dimensi dengan bobot berbeda "
        "(Permenpan RB No. 38/2018 & Perka BKN No. 8/2019):"
    )

    dim_tbl = doc.add_table(rows=5, cols=4)
    dim_tbl.style = "Table Grid"
    for i, h in enumerate(["Dimensi", "Nilai / Maks", "Gap", "Analisis / Keterangan"]):
        run = dim_tbl.rows[0].cells[i].paragraphs[0].add_run(h)
        run.bold = True

    dim_rows = [
        ("Kualifikasi (25%)", "kualifikasi", "gap_kualifikasi", "Kualifikasi",
         secs.get("dim_kualifikasi", {}).get("content", "") or "Rekomendasi diisi oleh editor."),
        ("Kompetensi (40%)", "kompetensi", "gap_kompetensi", "Kompetensi",
         secs.get("dim_kompetensi", {}).get("content", "")),
        ("Kinerja (30%)", "kinerja", "gap_kinerja", "Kinerja",
         secs.get("dim_kinerja", {}).get("content", "")),
        ("Disiplin (5%)", "disiplin", "gap_disiplin", "Disiplin",
         "Tidak ada analisis psikotes untuk dimensi Disiplin."),
    ]

    for i, (name, score_key, gap_key, max_key, narasi) in enumerate(dim_rows, start=1):
        score = num_value(ctx.get(score_key))
        gap = num_value(ctx.get(gap_key))
        max_s = num_value(MAX_SCORES.get(max_key))
        row = dim_tbl.rows[i]
        row.cells[0].text = name
        row.cells[1].text = f"{score:.1f} / {max_s:g}"
        row.cells[2].text = f"{gap:.1f}"
        row.cells[3].text = text_value(narasi)

    doc.add_paragraph()
    add_sec_title("HAL-HAL YANG DAPAT MENINGKATKAN IP ASN")

    priorities = secs.get("development_priorities", {})
    for rank, dim in enumerate(secs.get("priority_order", []), start=1):
        pd_ = priorities.get(dim)
        if not isinstance(pd_, dict):
            continue
        gap = num_value(pd_.get("gap"))
        p = doc.add_paragraph()
        run = p.add_run(f"Prioritas {rank}: {text_value(dim)} (Gap: {gap:.1f})")
        run.bold = True
        add_bullets(pd_.get("content"))

    doc.add_paragraph()
    add_normal(
        "Sumber: Data IP ASN individu dan Rekap Hasil Asesmen Psikotes. "
        "Dokumen bersifat rahasia, hanya untuk kebutuhan internal pengambilan keputusan SDM."
    )

    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()
