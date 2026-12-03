"""
Klasifikasi Case Category & Kategori Permasalahan  (Streamlit, satu file).
Jalankan:  streamlit run app.py
Butuh   :  pip install streamlit pandas openpyxl
"""
import io
import re

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BULAN = "Oktober"  # judul tabel rekap, ganti sesuai periode

# ---------------------------------------------------------------- normalisasi
PREFIX = re.compile(
    r"^\s*(?:[\[\(]\s*(?:drop\s*call|dropcall|call\s*hening)\s*[\]\)]|drop\s*call)[\s\]\)\[\(_\-:]*",
    re.I,
)


def bersih(teks) -> str:
    """Hapus nbsp/newline/spasi ganda."""
    return re.sub(r"\s+", " ", str(teks).replace("\xa0", " ")).strip()


def buang_prefix(teks: str) -> str:
    """Buang tag [Drop Call] / (Dropcall) / [Call Hening] di awal deskripsi."""
    t = teks
    while True:
        baru = PREFIX.sub("", t)
        if baru == t:
            return t.strip()
        t = baru


# ---------------------------------------------------------------- definisi kategori
# (nama baku, regex pencocok pada Kategori Permasalahan, Category, daftar sub kategori)
KATEGORI = [
    (
        "SMS/ Mobile Banking- Aktivasi SMS/ Mobile Banking",
        r"mobile banking- aktivasi",
        "Informasi",
        [
            "Informasi kendala aktivasi/registrasi BaleS",
            "Informasi salah password",
            "Informasi unsuspend",
            "Informasi Lupa MPIN",
            "Kendala login",
            "Informasi Lupa user id",
            "Informasi Unregister",
            "Lainnya",
        ],
    ),
    (
        "Layanan CC/ IVR/ Web- Info/ Waktu/ Penggunaan Layanan",
        r"^layanan cc",
        "Informasi",
        ["Salah Layanan", "Cek saldo IVR", "Spin OFF", "Salah deskripsi", "Informasi Layanan IVR"],
    ),
    (
        "SMS/ Mobile Banking- Transaksi (Format dan biaya transaksi)",
        r"mobile banking- transaksi",
        "Informasi",
        [
            "Informasi Kendala Transaksi BaleS",
            "Kendala transaksi respon No Message Available",
            "Informasi Lupa MPIN",
            "Informasi cek mutasi/saldo",
            "Informasi pembelian token PLN",
            "Informasi top up e-wallet",
            "Informasi fitur lain (VA/QRIS/BI-FAST/pembiayaan)",
            "Lainnya",
        ],
    ),
    (
        "SMS/ Mobile Banking- Pendaftaran/Penghapusan SMS/ Mobile Banking",
        r"pendaftaran/penghapusan",
        "Informasi",
        [
            "Informasi pendaftaran SMS/Mobile Banking",
            "Informasi penghapusan SMS/Mobile Banking",
            "Lainnya",
        ],
    ),
    (
        "Reg/Blokir/Disable SMS/Mobile Banking",
        r"^reg/blokir",
        "Request",
        [
            "Salah Password",
            "Salah MPIN",
            "Cek status bales",
            "Unsuspend",
            "Salah Id pengguna",
            "Unregister",
            "Blokir Bales",
            "Lainnya",
        ],
    ),
    (
        "Reset/Unlock",
        r"^reset/unlock",
        "Request",
        ["Reset Token CMS", "Unlock Token CMS", "Unlock User CMS", "Unlock Admin CMS", "Lainnya"],
    ),
]

# ---------------------------------------------------------------- pola umum
RE_PASS = re.compile(r"\b(?:pass|pas|pss|password|pasword|kata sandi|sandi)\b")
RE_MPIN = re.compile(r"\b(?:m?pin)\b")
RE_IDPENGGUNA = re.compile(r"\b(?:user ?id|id pengguna|id user)\b")


def klasifikasi_aktivasi(t: str) -> str:
    if "unsuspend" in t:
        return "Informasi unsuspend"
    if re.search(r"unreg|penghapusan|hapus", t):
        return "Informasi Unregister"
    if RE_IDPENGGUNA.search(t):
        return "Informasi Lupa user id"
    if RE_MPIN.search(t):
        return "Informasi Lupa MPIN"
    if RE_PASS.search(t):
        return "Informasi salah password"
    if "login" in t:
        return "Kendala login"
    if re.search(r"aktivasi|registrasi|daftar|otp|device|perangkat|handphone|kartu atm", t):
        return "Informasi kendala aktivasi/registrasi BaleS"
    return "Lainnya"


def klasifikasi_layanan(t: str) -> str:
    if "ivr" not in t:  # deskripsi isinya bukan IVR (mis. unblock / transaksi) -> salah input
        return "Salah deskripsi"
    if re.search(r"cek(?:ing)? saldo|pengecekan saldo|mutasi", t):
        return "Cek saldo IVR"
    if "spin off" in t or "spinoff" in t:
        return "Spin OFF"
    if "btn" in t:
        return "Salah Layanan"
    return "Informasi Layanan IVR"


def klasifikasi_transaksi(t: str) -> str:
    if re.search(r"token pln", t):
        return "Informasi pembelian token PLN"
    if re.search(r"top ?up|gopay|e-?wallet|ovo|shopeepay|linkaja", t):
        return "Informasi top up e-wallet"
    if re.search(r"cek mutasi|cek saldo", t):
        return "Informasi cek mutasi/saldo"
    if RE_MPIN.search(t):
        return "Informasi Lupa MPIN"
    if re.search(r"no message|not message", t):
        return "Kendala transaksi respon No Message Available"
    if re.search(r"virtual account|\bva\b|qris|bi ?fast|pembiayaan", t):
        return "Informasi fitur lain (VA/QRIS/BI-FAST/pembiayaan)"
    if re.search(r"transaksi|transfer", t):
        return "Informasi Kendala Transaksi BaleS"
    return "Lainnya"


def klasifikasi_pendaftaran(t: str) -> str:
    if re.search(r"hapus|penghapusan|unreg", t):
        return "Informasi penghapusan SMS/Mobile Banking"
    if re.search(r"daftar|pendaftaran|registrasi", t):
        return "Informasi pendaftaran SMS/Mobile Banking"
    return "Lainnya"


def alasan(t: str) -> str:
    """Ambil potongan 'Reason ...' sampai koma / underscore / (BSN / Done."""
    m = re.search(r"(?:reason|karena)\s*:?\s*(.*?)(?=,|_|\(bsn|\bdone\b|$)", t)
    return m.group(1).strip() if m else ""


def klasifikasi_regblokir(t: str) -> str:
    if t.startswith("cek status"):
        return "Cek status bales"
    if t.startswith("unsuspend"):
        return "Unsuspend"
    if t.startswith("unreg"):
        return "Unregister"
    if t.startswith("unblock"):
        r = alasan(t)
        if RE_IDPENGGUNA.search(r):
            return "Salah Id pengguna"
        if RE_MPIN.search(r):
            return "Salah MPIN"
        if RE_PASS.search(r):
            return "Salah Password"
        return "Lainnya"  # unblock tanpa alasan jelas
    if re.match(r"(?:block|blocked|blokir)\b", t):
        return "Blokir Bales"
    return "Lainnya"


def klasifikasi_resetunlock(t: str) -> str:
    m = re.match(r"(reset|unlock)\s+(token|user|admin)", t)
    if not m:
        return "Lainnya"
    return f"{m.group(1).capitalize()} {m.group(2).capitalize()} CMS"


PENGKLASIFIKASI = {
    KATEGORI[0][0]: klasifikasi_aktivasi,
    KATEGORI[1][0]: klasifikasi_layanan,
    KATEGORI[2][0]: klasifikasi_transaksi,
    KATEGORI[3][0]: klasifikasi_pendaftaran,
    KATEGORI[4][0]: klasifikasi_regblokir,
    KATEGORI[5][0]: klasifikasi_resetunlock,
}


def kp_baku(kp: str):
    """Cocokkan Kategori Permasalahan mentah ke nama baku (atau None kalau di luar 6 kategori)."""
    k = bersih(kp).lower()
    for nama, pola, _cat, _subs in KATEGORI:
        if re.search(pola, k):
            return nama
    return None


def klasifikasi_baris(kp: str, deskripsi: str) -> str:
    nama = kp_baku(kp)
    if nama is None:
        return "-"
    t = buang_prefix(bersih(deskripsi)).lower()
    hasil = PENGKLASIFIKASI[nama](t)
    subs = next(sub for n, _p, _c, sub in KATEGORI if n == nama)
    return hasil if hasil in subs else "Lainnya"


# ---------------------------------------------------------------- proses data
KOLOM_WAJIB = ["Category", "Kategori Permasalahan", "Deskripsi"]


def proses_data(df: pd.DataFrame) -> pd.DataFrame:
    """
    Tambah kolom 'Sub Kategori' (tagging) tepat di kanan kolom Deskripsi.
    Kolom dicari berdasarkan NAMA header (Category, Kategori Permasalahan, Deskripsi),
    semua kolom lain tetap dibawa. Kalau header-nya tidak ada, dipakai 3 kolom pertama.
    """
    df = df.copy()
    peta = {str(c).strip().lower(): c for c in df.columns}
    if all(k.lower() in peta for k in KOLOM_WAJIB):
        df = df.rename(columns={peta[k.lower()]: k for k in KOLOM_WAJIB})
    else:
        df = df.iloc[:, :3].copy()
        df.columns = KOLOM_WAJIB
    df = df.dropna(subset=KOLOM_WAJIB, how="all")
    df["Category"] = df["Category"].fillna("").map(bersih)
    df["Deskripsi"] = df["Deskripsi"].fillna("").map(lambda x: str(x).replace("\xa0", " ").strip())
    df["Kategori Permasalahan"] = df["Kategori Permasalahan"].fillna("").map(
        lambda x: kp_baku(x) or bersih(x)
    )
    tag = [klasifikasi_baris(kp, d) for kp, d in zip(df["Kategori Permasalahan"], df["Deskripsi"])]
    df = df.drop(columns=["Sub Kategori"], errors="ignore")
    df.insert(df.columns.get_loc("Deskripsi") + 1, "Sub Kategori", tag)
    return df.reset_index(drop=True)


def baca_data(path: str, sheet=0) -> pd.DataFrame:
    return proses_data(pd.read_excel(path, sheet_name=sheet))


# ---------------------------------------------------------------- tulis Excel
FONT = "Arial"
f_norm = Font(name=FONT, size=10)
f_bold = Font(name=FONT, size=10, bold=True)
f_abu = Font(name=FONT, size=9, italic=True, color="808080")
f_putih = Font(name=FONT, size=10, bold=True, color="FFFFFF")
fill_oranye = PatternFill("solid", fgColor="F79646")
fill_kuning = PatternFill("solid", fgColor="FFFF00")
fill_band = PatternFill("solid", fgColor="44546A")
fill_total = PatternFill("solid", fgColor="F2F2F2")
tipis = Side(style="thin", color="BFBFBF")
border = Border(left=tipis, right=tipis, top=tipis, bottom=tipis)


def tulis_data(wb: Workbook, df: pd.DataFrame) -> int:
    ws = wb.create_sheet("Data Klasifikasi")
    kolom = ["Category", "Kategori Permasalahan", "Deskripsi", "Sub Kategori"]
    ws.append(kolom)
    for c in range(1, len(kolom) + 1):
        cell = ws.cell(row=1, column=c)
        cell.font, cell.fill = f_bold, fill_kuning
    for baris in df[kolom].itertuples(index=False):
        ws.append(list(baris))
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = f_norm
    for huruf, lebar in zip("ABCD", [12, 58, 95, 48]):
        ws.column_dimensions[huruf].width = lebar
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(kolom))}{len(df) + 1}"
    return len(df) + 1  # baris terakhir


def tulis_rekap(wb: Workbook, baris_akhir: int, bulan: str = BULAN) -> None:
    ws = wb.active
    ws.title = "Rekap"
    rng_kp = f"'Data Klasifikasi'!$B$2:$B${baris_akhir}"
    rng_sub = f"'Data Klasifikasi'!$D$2:$D${baris_akhir}"

    ws.column_dimensions["A"].width = 66
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 16

    ws.merge_cells("A1:B1")
    ws["A1"] = bulan
    ws["A1"].font, ws["A1"].fill = f_bold, fill_oranye
    ws["A1"].alignment = Alignment(horizontal="center")
    ws["B1"].fill = fill_oranye
    r = 2

    for cat in ("Informasi", "Request"):
        ws.cell(row=r, column=1, value=f"CASE CATEGORY: {cat.upper()}")
        for c in (1, 2):
            ws.cell(row=r, column=c).fill = fill_band
            ws.cell(row=r, column=c).font = f_putih
        r += 1

        for nama, _pola, kategori_cat, subs in KATEGORI:
            if kategori_cat != cat:
                continue
            hdr = r
            ws.cell(row=hdr, column=1, value=nama)
            ws.cell(row=hdr, column=2, value="Jumlah")
            ws.cell(row=hdr, column=3, value="Selisih vs data")
            for c in (1, 2):
                ws.cell(row=hdr, column=c).font = f_bold
                ws.cell(row=hdr, column=c).fill = fill_kuning
                ws.cell(row=hdr, column=c).border = border
            ws.cell(row=hdr, column=3).font = f_abu
            r += 1

            awal = r
            for sub in subs:
                ws.cell(row=r, column=1, value=sub).font = f_norm
                ws.cell(
                    row=r,
                    column=2,
                    value=f"=COUNTIFS({rng_kp},$A${hdr},{rng_sub},$A{r})",
                ).font = f_norm
                ws.cell(row=r, column=2).number_format = "#,##0"
                for c in (1, 2):
                    ws.cell(row=r, column=c).border = border
                r += 1

            ws.cell(row=r, column=1, value="Total").font = f_bold
            ws.cell(row=r, column=2, value=f"=SUM(B{awal}:B{r - 1})").font = f_bold
            ws.cell(row=r, column=2).number_format = "#,##0"
            for c in (1, 2):
                ws.cell(row=r, column=c).fill = fill_total
                ws.cell(row=r, column=c).border = border
            ws.cell(row=r, column=3, value=f"=B{r}-COUNTIF({rng_kp},$A${hdr})").font = f_abu
            ws.cell(row=r, column=3).number_format = "0"
            r += 2  # baris kosong antar kategori

    ws.sheet_view.showGridLines = False


def saring_channel(df: pd.DataFrame, pilihan) -> pd.DataFrame:
    """Ambil hanya baris dengan Channel yang dipilih (tidak peduli huruf besar/kecil & spasi)."""
    peta = {str(c).strip().lower(): c for c in df.columns}
    if "channel" not in peta:
        return df
    nilai = df[peta["channel"]].astype(str).str.strip().str.lower()
    return df[nilai.isin([str(p).strip().lower() for p in pilihan])].copy()


def buat_excel(df: pd.DataFrame, bulan: str = BULAN) -> bytes:
    """DataFrame hasil proses_data -> isi file Excel (sheet Rekap berumus + Data Klasifikasi)."""
    wb = Workbook()
    baris_akhir = tulis_data(wb, df)
    tulis_rekap(wb, baris_akhir, bulan)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def kasus_info_req(df: pd.DataFrame) -> pd.DataFrame:
    """Populasi 'Total Kasus' = semua baris ber-Category Informasi atau Request."""
    kat = df["Category"].astype(str).str.strip().str.lower()
    return df[kat.isin(["informasi", "request"])]


# ---------------------------------------------------------------- dashboard (hanya untuk tampilan Streamlit)
BATAS_LAINNYA = 5.0  # % 'Lainnya' yang dianggap wajar (hijau bila di bawahnya, merah bila lebih)
_SING = ["Aktivasi SMS/MBanking", "Layanan CC/IVR/Web", "Transaksi SMS/MBanking",
         "Pendaftaran/Penghapusan", "Reg/Blokir/Disable", "Reset/Unlock"]

_CSS = """
body{margin:0;font-family:"Segoe UI",Arial,sans-serif;background:#f1f6f3;color:#1d2b24}
.wrap{padding:10px}
.hd{background:#0b5d3b;color:#fff;font-size:20px;font-weight:700;padding:14px 18px;border-radius:10px;margin-bottom:12px}
.hd small{display:block;font-size:12px;font-weight:400;opacity:.85;margin-top:2px}
.top{display:grid;grid-template-columns:1.35fr 1fr;gap:12px}
.c4{display:grid;grid-template-columns:repeat(4,1fr);gap:10px}.c3{display:grid;grid-template-columns:repeat(2,1fr);gap:10px}
.kt{background:#fff;border:1px solid #d7e6dc;border-radius:10px;padding:10px;display:flex;gap:10px;align-items:center;box-sizing:border-box;min-height:72px}
.kt.mrh{background:#fdeaea;border-color:#f3c4c4}
.ic{width:40px;height:40px;border-radius:50%;background:#0b5d3b;color:#fff;display:flex;align-items:center;justify-content:center;font-size:18px;flex:none}
.mrh .ic{background:#d93025}
.kl{font-size:12px;color:#51625a}.kv{font-size:26px;font-weight:700;line-height:1.1;white-space:nowrap}.tg{font-size:11px;color:#51625a}
.mn{display:grid;grid-template-columns:1.2fr 1fr;gap:12px;margin-top:12px}
.pn{background:#fff;border:1px solid #d7e6dc;border-radius:10px;padding:12px}
h3{margin:0 0 8px;font-size:15px;color:#0b5d3b}.sp{margin-top:14px}.sc{margin:16px 0 8px}
.tb{width:100%;border-collapse:collapse;font-size:12.5px}
.tb th{background:#0b5d3b;color:#fff;padding:6px;text-align:center}
.tb td{border-bottom:1px solid #e3ece6;padding:6px;text-align:center}.tb td.l{text-align:left}
.tb td.ok{background:#d9f0e1}.tb td.no{background:#f8d7da}
.tb tr.ft td{background:#d6efc7;font-weight:700}
.br{display:grid;grid-template-columns:minmax(150px,45%) 1fr 48px;gap:8px;align-items:center;margin:5px 0;font-size:12.5px}
.bl{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.tr{background:#e6f1ea;border-radius:4px;height:14px}.tr i{display:block;height:100%;background:#0b5d3b;border-radius:4px}.tr i.am{background:#f0a030}.tr i.ab{background:#9aa8a0}
.br b{text-align:right}
.dw{display:flex;align-items:center;gap:16px}.dn{width:150px}.dt{font-size:6px;font-weight:700;fill:#0b5d3b}
.lg div{margin:4px 0;font-size:13px}.lg i{display:inline-block;width:12px;height:12px;border-radius:3px;margin-right:6px}
.t5{display:grid;grid-template-columns:repeat(3,1fr);gap:12px;margin-top:12px}
.dg{display:grid;grid-template-columns:repeat(3,1fr);gap:12px}
.chip{font-size:11px;font-weight:400;background:#e6f1ea;color:#0b5d3b;border-radius:10px;padding:2px 8px;margin-left:4px}
@media(max-width:1000px){.top,.mn,.t5,.dg{grid-template-columns:1fr}.c4{grid-template-columns:repeat(2,1fr)}}
"""

_FIT = '<script>function fit(){try{var h=document.querySelector(".wrap").offsetHeight+4;window.frameElement.style.height=h+"px"}catch(e){}}window.addEventListener("load",fit);window.addEventListener("resize",fit);if(window.ResizeObserver)new ResizeObserver(fit).observe(document.querySelector(".wrap"));fit()</' + 'script>'


def html_dashboard(df: pd.DataFrame, bulan: str = BULAN, info_channel: str = "") -> str:
    """HTML dashboard (kartu KPI, tabel, grafik, donat, Top 5). Hanya untuk tampilan layar."""
    from html import escape as e

    def n(x):
        return f"{int(x):,}".replace(",", ".")

    def p(x):
        return f"{x:.2f}".replace(".", ",") + "%"

    def pc(a, b):
        return a * 100.0 / b if b else 0.0

    kasus = kasus_info_req(df)                       # populasi: Informasi + Request
    total = len(kasus)
    kat = kasus["Category"].astype(str).str.strip().str.lower()
    inf = int((kat == "informasi").sum())
    req = total - inf
    ter = kasus[kasus["Sub Kategori"] != "-"]        # yang dirinci ke 6 kategori
    lain_kp = total - len(ter)                       # Informasi/Request di luar 6 kategori

    per = []
    for i, (nama, _pola, cat, subs) in enumerate(KATEGORI):
        d = ter[ter["Kategori Permasalahan"] == nama]
        cnt = d["Sub Kategori"].value_counts()
        per.append({"nama": nama, "kat": _SING[i], "cat": cat, "tot": len(d),
                    "lain": int(cnt.get("Lainnya", 0)), "subs": [(s, int(cnt.get(s, 0))) for s in subs]})
    lain = sum(k["lain"] for k in per)

    def kartu(ikon, label, nilai, merah=False):
        return (f'<div class="kt{" mrh" if merah else ""}"><div class="ic">{ikon}</div>'
                f'<div><div class="kl">{e(label)}</div><div class="kv">{nilai}</div></div></div>')

    c4 = (kartu("🗂", "Total Kasus", n(total)) + kartu("ℹ", "Informasi", n(inf)) +
          kartu("📝", "Request", n(req)) + kartu("⚠", "Masuk 'Lainnya'", n(lain), True))
    c3 = (kartu("%", "% Informasi", p(pc(inf, total))) + kartu("%", "% Request", p(pc(req, total))))

    baris = ""
    for k in per:
        pl = pc(k["lain"], k["tot"])
        baris += (f'<tr><td class="l">{e(k["nama"])}</td><td>{k["cat"]}</td><td>{n(k["tot"])}</td>'
                  f'<td>{p(pc(k["tot"], total))}</td><td>{n(k["lain"])}</td>'
                  f'<td class="{"no" if pl >= BATAS_LAINNYA else "ok"}">{p(pl)}</td></tr>')
    if lain_kp:
        baris += (f'<tr><td class="l">Kategori lain (di luar 6 kategori)</td><td>Informasi / Request</td>'
                  f'<td>{n(lain_kp)}</td><td>{p(pc(lain_kp, total))}</td><td>-</td><td>-</td></tr>')
    baris += (f'<tr class="ft"><td class="l">Total</td><td></td><td>{n(total)}</td><td>100,00%</td>'
              f'<td>{n(lain)}</td><td>{p(pc(lain, len(ter)))}</td></tr>')
    tabel = ('<table class="tb"><tr><th>Kategori Permasalahan</th><th>Case Category</th><th>Total</th>'
             f'<th>% Share</th><th>Lainnya</th><th>% Lainnya</th></tr>{baris}</table>')

    def batang(label, v, m, kelas=""):
        return (f'<div class="br"><span class="bl" title="{e(label)}">{e(label)}</span>'
                f'<div class="tr"><i class="{kelas}" style="width:{pc(v, m):.1f}%"></i></div><b>{n(v)}</b></div>')

    mx = max([k["tot"] for k in per] + [lain_kp, 1])
    bars = "".join(batang(k["kat"], k["tot"], mx) for k in per)
    if lain_kp:
        bars += batang("Kategori lain (di luar 6)", lain_kp, mx, "ab")
    pi = pc(inf, total)
    donat = ('<svg viewBox="0 0 42 42" class="dn"><circle cx="21" cy="21" r="15.9155" fill="none" stroke="#a8d5b9" stroke-width="6"/>'
             f'<circle cx="21" cy="21" r="15.9155" fill="none" stroke="#0b5d3b" stroke-width="6" '
             f'stroke-dasharray="{pi:.2f} {100 - pi:.2f}" stroke-dashoffset="25"/>'
             f'<text x="21" y="22.5" text-anchor="middle" class="dt">{n(total)}</text></svg>')
    legenda = (f'<div class="lg"><div><i style="background:#0b5d3b"></i>Informasi: <b>{n(inf)}</b> ({p(pi)})</div>'
               f'<div><i style="background:#a8d5b9"></i>Request: <b>{n(req)}</b> ({p(100 - pi if total else 0)})</div></div>')

    def top5(judul, items, tot):
        rows = "".join(f'<tr><td>{i}</td><td class="l">{e(t)}</td><td>{n(v)}</td></tr>' for i, (t, v) in enumerate(items, 1))
        rows = rows or '<tr><td colspan="3">-</td></tr>'
        return (f'<div class="pn"><h3>{judul}</h3><table class="tb"><tr><th>No</th><th>Deskripsi</th><th>Volume</th></tr>'
                f'{rows}<tr class="ft"><td></td><td class="l">Total</td><td>{n(tot)}</td></tr></table></div>')

    def top_sub(cat):
        it = [(f"{_SING[i]}: {s}", v) for i, k in enumerate(per) if k["cat"] == cat for s, v in k["subs"] if s != "Lainnya" and v]
        return sorted(it, key=lambda x: -x[1])[:5]

    top_lain = sorted([(k["kat"], k["lain"]) for k in per if k["lain"]], key=lambda x: -x[1])[:5]
    t5 = (top5("Informasi (Top 5 Sub Kategori)", top_sub("Informasi"), inf) +
          top5("Request (Top 5 Sub Kategori)", top_sub("Request"), req) +
          top5("Perlu Dicek: 'Lainnya' per Kategori", top_lain, lain))

    detail = ""
    for k in per:
        m = max([v for _s, v in k["subs"]] + [1])
        rows = "".join(batang(s, v, m, "am" if s == "Lainnya" else "") for s, v in k["subs"])
        detail += f'<div class="pn"><h3>{e(k["nama"])}<span class="chip">{k["cat"]} · {n(k["tot"])}</span></h3>{rows}</div>'

    ket = f" · Channel: {e(info_channel)}" if info_channel else ""
    return (f'<style>{_CSS}</style><div class="wrap">'
            f'<div class="hd">📊 Dashboard Klasifikasi Case — {e(bulan)}'
            f'<small>{n(len(df))} baris data{ket} · {n(total)} kasus Informasi + Request · '
            f'{n(len(ter))} dirinci ke 6 kategori · {n(lain_kp)} di kategori lain</small></div>'
            f'<div class="top"><div class="c4">{c4}</div><div class="c3">{c3}</div></div>'
            f'<div class="mn"><div class="pn"><h3>Rekap per Kategori Permasalahan</h3>{tabel}</div>'
            f'<div class="pn"><h3>Total per Kategori Permasalahan</h3>{bars}'
            f'<h3 class="sp">Informasi vs Request</h3><div class="dw">{donat}{legenda}</div></div></div>'
            f'<div class="t5">{t5}</div><h3 class="sc">Rincian Sub Kategori</h3><div class="dg">{detail}</div></div>' + _FIT)


# ============ TAMPILAN STREAMLIT ============
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="Klasifikasi Case", page_icon="📊", layout="wide")
st.title("📊 Klasifikasi Case Category & Kategori Permasalahan")
st.caption(
    "Upload Excel dengan kolom **Category**, **Kategori Permasalahan**, **Deskripsi**, **Channel** "
    "(posisi bebas). Hasilnya: kolom *Sub Kategori* + rekap berumus yang bisa diunduh."
)

with st.sidebar:
    st.header("Pengaturan")
    file = st.file_uploader("File Excel", type=["xlsx", "xlsm", "xls"])
    bulan = st.text_input("Judul rekap (periode)", value=BULAN)

if file is None:
    st.info("Upload file Excel di sidebar untuk mulai.")
    st.stop()

try:
    xl = pd.ExcelFile(file)
    sheet = xl.sheet_names[0]
    if len(xl.sheet_names) > 1:
        sheet = st.sidebar.selectbox("Sheet", xl.sheet_names)
    mentah = xl.parse(sheet)
except Exception as err:
    st.error(f"File tidak bisa dibaca: {err}")
    st.stop()

peta = {str(c).strip().lower() for c in mentah.columns}
if not all(k.lower() in peta for k in KOLOM_WAJIB):
    st.warning("Header tidak lengkap, jadi 3 kolom pertama dipakai sebagai Category, Kategori Permasalahan, Deskripsi.")

# ---- filter Channel (default: Phone)
info_channel = ""
kol_channel = next((c for c in mentah.columns if str(c).strip().lower() == "channel"), None)
if kol_channel is not None:
    opsi = sorted(mentah[kol_channel].dropna().astype(str).str.strip().unique())
    default = [o for o in opsi if o.lower() == "phone"] or opsi
    with st.sidebar:
        pilihan = st.multiselect("Channel", opsi, default=default)
    if not pilihan:
        st.warning("Pilih minimal satu Channel di sidebar.")
        st.stop()
    mentah = saring_channel(mentah, pilihan)
    info_channel = ", ".join(pilihan)
else:
    st.warning("Kolom 'Channel' tidak ditemukan, jadi semua baris dipakai.")

df = proses_data(mentah)
kasus = kasus_info_req(df)
terklasifikasi = kasus[kasus["Sub Kategori"] != "-"]
lainnya = df[df["Sub Kategori"] == "Lainnya"]

c1, c2, c3, c4 = st.columns(4)
c1.metric("Total baris (setelah filter)", f"{len(df):,}")
c2.metric("Total kasus (Informasi + Request)", f"{len(kasus):,}")
c3.metric("Dirinci ke 6 kategori", f"{len(terklasifikasi):,}")
c4.metric("Masuk 'Lainnya'", f"{len(lainnya):,}")

st.download_button(
    "⬇️ Unduh hasil Excel",
    data=buat_excel(df, bulan),
    file_name=f"rekap_{file.name.rsplit('.', 1)[0]}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)

tab0, tab1, tab2, tab3 = st.tabs(["📊 Dashboard", "Rekap", "Data Klasifikasi", "Cek manual (Lainnya)"])
tampil = ["Category", "Kategori Permasalahan", "Deskripsi", "Sub Kategori"]

with tab0:
    components.html(html_dashboard(df, bulan, info_channel), height=1450, scrolling=True)
with tab1:
    rekap = (
        terklasifikasi.groupby(["Category", "Kategori Permasalahan", "Sub Kategori"])
        .size()
        .reset_index(name="Jumlah")
    )
    st.dataframe(rekap)
with tab2:
    st.dataframe(df[tampil])
with tab3:
    st.caption("Baris yang tidak cocok aturan mana pun. Cek manual bila perlu.")
    st.dataframe(lainnya[tampil])
