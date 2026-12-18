"""
Asisten Budget (rule-based) untuk halaman Budget Detail Pengusul.

Prinsip:
- Tanpa AI eksternal. Niat (intent) dibaca dari kata kunci.
- Hanya membaca data. Tidak ada SQL yang dibangun dari teks pengguna:
  entity, Commitment Item, dan tahun dicocokkan ke master data milik
  biro pengguna yang sudah diambil lewat fungsi yang ada.
- Tidak menyimpan riwayat chat.

Modul ini murni (tanpa Flask/DB) supaya mudah diuji. app.py memanggil
jawab_pertanyaan() dengan data yang sudah diambil dari database.
"""

import re
from datetime import date
from decimal import Decimal
from difflib import SequenceMatcher

MAKS_PANJANG_PESAN = 300
MAKS_OPSI = 6

# ---------------------------------------------------------------
# Kamus
# ---------------------------------------------------------------

METRIK = {
    "current": ("Current Budget", "current_budget"),
    "consumable": ("Consumable Budget", "consumable_budget"),
    "consumed": ("Consumed Budget", "consumed_budget"),
    "available": ("Available Budget", "available_amount"),
}
URUTAN_METRIK = ("current", "consumable", "consumed", "available")

KATA_METRIK = {
    "current": {"current", "pagu", "total"},
    "consumable": {"dibuka", "buka", "consumable", "release", "rilis", "direlease"},
    "consumed": {"terpakai", "dikonsumsi", "consumed", "realisasi", "dipakai",
                 "pakai", "terserap", "serapan", "konsumsi", "terealisasi"},
    "available": {"sisa", "available", "tersedia", "saldo", "tersisa"},
}
# "total" hanya berarti Current jika tidak ada kata metrik lain.
KATA_LEMAH = {"total"}

SLANG = {
    "brp": "berapa", "brapa": "berapa", "berape": "berapa", "brpa": "berapa",
    "udh": "sudah", "udah": "sudah", "sdh": "sudah", "dah": "sudah",
    "kepake": "terpakai", "kepakai": "terpakai", "kpk": "terpakai",
    "kepakenya": "terpakai", "kepakainya": "terpakai", "kpake": "terpakai",
    "kepake2": "terpakai", "terpake": "terpakai", "dipake": "dipakai",
    "blm": "belum", "yg": "yang", "dgn": "dengan", "utk": "untuk",
    "thn": "tahun", "th": "tahun", "tdk": "tidak", "gak": "tidak",
    "ga": "tidak", "nggak": "tidak", "ngga": "tidak", "gk": "tidak",
    "avail": "available", "anggaran": "budget", "bujet": "budget",
    "budjet": "budget", "sisanya": "sisa", "skrg": "sekarang",
    "skg": "sekarang", "aja": "saja", "lg": "lagi", "tsb": "tersebut",
    "pgn": "ingin", "pengen": "ingin", "mo": "mau",
}

STOPWORDS = {
    "berapa", "berapakah", "sudah", "belum", "yang", "budget", "untuk",
    "di", "ke", "pada", "dari", "tahun", "saya", "kami", "aku", "gue",
    "gw", "biro", "ini", "itu", "apa", "ada", "masih", "nilai", "jumlah",
    "dong", "ya", "kak", "min", "tolong", "cek", "lihat", "info", "mau",
    "tau", "tahu", "buat", "dan", "atau", "sampai", "sekarang", "saat",
    "semua", "seluruh", "entity", "entitas", "unit", "ci", "commitment",
    "item", "akun", "pos", "mata", "rp", "rupiah", "the", "of", "how",
    "much", "is", "my", "nya", "dengan", "tidak", "saja", "lagi",
    "tersebut", "ingin", "dalam", "posisi", "data", "berapaan", "kah",
    "dong", "deh", "sih", "nih", "kok", "gimana", "bagaimana", "tolongin",
    "minta", "kasih", "tunjukkan", "tampilkan", "lalu", "kemarin",
    "gabungan", "all", "per", "bulan", "hari", "angka", "budgetnya",
    "anggarannya", "persen", "persentase", "berapa%", "please", "pls",
}

KATA_SEMUA_ENTITY = {"semua", "seluruh", "gabungan", "all"}
KATA_SAPAAN = {"halo", "hai", "hi", "hello", "pagi", "siang", "sore",
               "malam", "assalamualaikum", "permisi"}
KATA_BANTUAN = {"bantuan", "help", "bisa", "contoh", "panduan", "caranya"}
TOKEN_ENTITY_GENERIK = {"silog", "pt", "kantor", "unit"}

PESAN_BANTUAN = (
    "Saya bisa menjawab posisi budget biro Anda (hanya membaca data). "
    "Contoh pertanyaan:"
)
CONTOH_PERTANYAAN = [
    "Sisa budget gaji berapa?",
    "Brp yg udh kepake di BUBI 2026?",
    "Pagu sewa kendaraan tahun ini",
    "Budget 6311000100",
]


# ---------------------------------------------------------------
# Utilitas
# ---------------------------------------------------------------

def format_rupiah(nilai):
    try:
        angka = Decimal(str(nilai or 0))
    except Exception:
        angka = Decimal(0)
    tanda = "-" if angka < 0 else ""
    teks = "{:,.0f}".format(abs(angka)).replace(",", ".")
    return f"{tanda}Rp{teks}"


def normalisasi(teks):
    teks = (teks or "").lower()
    teks = re.sub(r"[^0-9a-z%\s]", " ", teks)
    token = []
    for t in teks.split():
        t = SLANG.get(t, t)
        # akhiran -nya pada kata kunci: "sisanya", "terpakainya"
        if t.endswith("nya") and len(t) > 5:
            dasar = t[:-3]
            dasar = SLANG.get(dasar, dasar)
            if any(dasar in s for s in KATA_METRIK.values()) or dasar in STOPWORDS:
                t = dasar
        for kata in SLANG.get(t, t).split():
            token.append(kata)
    return token


def _mirip(a, b):
    return SequenceMatcher(None, a, b).ratio()


def _token_nama(teks):
    return [t for t in re.sub(r"[^0-9a-z\s]", " ", (teks or "").lower()).split() if t]


# ---------------------------------------------------------------
# Deteksi niat & entitas
# ---------------------------------------------------------------

def deteksi_metrik(token):
    ditemukan = set()
    for kunci, kata in KATA_METRIK.items():
        if any(t in kata for t in token):
            ditemukan.add(kunci)
    if "current" in ditemukan and len(ditemukan) > 1:
        eksplisit = any(t in (KATA_METRIK["current"] - KATA_LEMAH) for t in token)
        if not eksplisit:
            ditemukan.discard("current")
    if not ditemukan:
        return list(URUTAN_METRIK)
    return [k for k in URUTAN_METRIK if k in ditemukan]


def deteksi_tahun(token, hari_ini=None):
    hari_ini = hari_ini or date.today()
    for t in token:
        if re.fullmatch(r"20\d{2}", t):
            return int(t), {t}
    teks = " ".join(token)
    if "tahun ini" in teks:
        return hari_ini.year, {"ini"}
    if "tahun lalu" in teks or "tahun kemarin" in teks:
        return hari_ini.year - 1, {"lalu", "kemarin"}
    return None, set()


def deteksi_entity(token, entities):
    """Mengembalikan (entity_id | 'all' | None, token_terpakai)."""
    if any(t in KATA_SEMUA_ENTITY for t in token) and (
        "entity" in token or "entitas" in token or "gabungan" in token
    ):
        return "all", set()

    hasil = []
    for ent in entities:
        nama_token = [t for t in _token_nama(ent["unit_entity"])
                      if t not in TOKEN_ENTITY_GENERIK] or _token_nama(ent["unit_entity"])
        cocok = set()
        for nt in nama_token:
            for t in token:
                if t == nt or (len(t) >= 4 and len(nt) >= 4 and _mirip(t, nt) >= 0.85):
                    cocok.add(t)
                    break
        if not nama_token:
            continue
        skor = len(cocok) / len(nama_token)
        if skor >= 0.5:
            # token generik ("kantor", "silog") milik entity ini ikut dibuang
            semua_tok = set(_token_nama(ent["unit_entity"]))
            cocok |= {t for t in token if t in semua_tok}
            hasil.append((skor, ent["entity_id"], cocok))

    if not hasil:
        return None, set()
    hasil.sort(key=lambda x: -x[0])
    if len(hasil) > 1 and hasil[0][0] == hasil[1][0]:
        return None, set()
    return hasil[0][1], hasil[0][2]


def _skor_ci(sisa_teks, sisa_token, kode, nama):
    if sisa_teks == kode:
        return 1.0
    if nama is None:
        return 0.0
    nama_norm = " ".join(_token_nama(nama))
    if not nama_norm:
        return 0.0
    if sisa_teks == nama_norm:
        return 1.0
    skor = 0.0
    if len(sisa_teks) >= 3 and re.search(r"\b" + re.escape(sisa_teks), nama_norm):
        skor = 0.9
    nama_tok = nama_norm.split()
    if sisa_token:
        cocok = 0
        for t in sisa_token:
            terbaik = max((_mirip(t, n) for n in nama_tok), default=0)
            if terbaik >= 0.8:
                cocok += 1
        frac = cocok / len(sisa_token)
        if frac == 1:
            skor = max(skor, 0.85)
        elif frac > 0:
            skor = max(skor, 0.6 * frac)
    skor = max(skor, _mirip(sisa_teks, nama_norm) * 0.95)
    return skor


def cocokkan_ci(token_sisa, daftar_ci):
    """
    daftar_ci: dict kode -> nama (nama None jika belum tersedia).
    Return: ("satu", [kode]) | ("banyak", [kode..]) | ("mungkin", [kode..])
            | ("tidak", []) | ("kosong", [])
    """
    if not token_sisa:
        return "kosong", []

    angka = [t for t in token_sisa if t.isdigit() and len(t) >= 4]
    if angka:
        kode_cari = angka[0]
        if kode_cari in daftar_ci:
            return "satu", [kode_cari]
        awalan = sorted(k for k in daftar_ci if k.startswith(kode_cari))
        if len(awalan) == 1:
            return "satu", awalan
        if awalan:
            return "banyak", awalan
        return "tidak", []

    sisa_teks = " ".join(token_sisa)
    skor = []
    for kode, nama in daftar_ci.items():
        s = _skor_ci(sisa_teks, token_sisa, kode, nama)
        if s > 0:
            skor.append((s, kode))
    if not skor:
        return "tidak", []
    skor.sort(key=lambda x: (-x[0], x[1]))
    teratas = skor[0][0]

    if teratas >= 0.75:
        kandidat = [k for s, k in skor if s >= max(0.75, teratas - 0.05)]
        persis = [k for s, k in skor if s >= 1.0]
        if len(persis) == 1:
            return "satu", persis
        if len(kandidat) == 1:
            return "satu", kandidat
        return "banyak", kandidat
    if teratas >= 0.5:
        return "mungkin", [k for s, k in skor[:5] if s >= 0.5]
    return "tidak", []


# ---------------------------------------------------------------
# Penyusun jawaban
# ---------------------------------------------------------------

def _jumlahkan(rows):
    total = {kolom: Decimal(0) for _, kolom in METRIK.values()}
    for r in rows:
        for _, kolom in METRIK.values():
            total[kolom] += Decimal(str(r.get(kolom) or 0))
    return total


def _items(total, metrik):
    items = [{"label": METRIK[m][0], "value": format_rupiah(total[METRIK[m][1]])}
             for m in metrik]
    if "consumed" in metrik and total["consumable_budget"] > 0:
        persen = total["consumed_budget"] * 100 / total["consumable_budget"]
        items.append({
            "label": "Serapan (Consumed ÷ Consumable)",
            "value": "{:.1f}%".format(persen).replace(".", ","),
        })
    return items


def _label_ci(kode, nama, gl=None):
    label = f"{kode} · {nama}" if nama else kode
    return f"{label} (GL {gl})" if gl else label


def format_rentang_gl(rentang):
    """rentang: list (from_gl, to_gl) -> 'a–b, c'"""
    bagian = []
    for dari, sampai in sorted(set(rentang)):
        bagian.append(dari if dari == sampai else f"{dari}–{sampai}")
    if len(bagian) > 3:
        bagian = bagian[:3] + [f"+{len(bagian) - 3} lainnya"]
    return ", ".join(bagian)


def jawab_pertanyaan(
    pesan,
    pilihan,
    konteks_halaman,
    tahun_tersedia,
    entities,
    ambil_rows,
    catatan_refresh,
    buat_url,
    hari_ini=None,
    ambil_gl=None,
):
    """
    pesan            : teks pengguna (sudah dibatasi panjangnya)
    pilihan          : dict dari tombol tanya-balik {year, entity_id, ci_code}
    konteks_halaman  : dict {year, entity_id} dari filter halaman
    tahun_tersedia   : list int
    entities         : list {entity_id, unit_entity} milik biro pengguna
    ambil_rows       : callable(year) -> rows get_pengusul_budget_detail (semua entity)
    catatan_refresh  : str | None
    buat_url         : callable(year, entity_id, q) -> str
    ambil_gl         : callable(list kode CI) -> dict kode -> teks rentang GL (opsional)
    """
    pilihan = pilihan or {}
    konteks_halaman = konteks_halaman or {}
    token = normalisasi(pesan)
    entity_map = {str(e["entity_id"]): e["unit_entity"] for e in entities}

    # Sapaan / bantuan tanpa pertanyaan budget
    ada_kata_metrik = any(t in s for s in KATA_METRIK.values() for t in token)
    if not pilihan and (not token or (
        all(t in KATA_SAPAAN | KATA_BANTUAN | STOPWORDS for t in token)
        and not ada_kata_metrik
        and (set(token) & (KATA_SAPAAN | KATA_BANTUAN) or not token)
    )):
        return {
            "status": "info",
            "text": PESAN_BANTUAN,
            "suggestions": CONTOH_PERTANYAAN,
        }

    metrik = deteksi_metrik(token)

    # ---- Tahun
    tahun, token_tahun = deteksi_tahun(token, hari_ini)
    if pilihan.get("year") is not None:
        tahun = pilihan["year"]
    if tahun is None:
        tahun = konteks_halaman.get("year")
    if tahun is None and tahun_tersedia:
        tahun = tahun_tersedia[0]
    if tahun not in tahun_tersedia:
        return {
            "status": "info",
            "text": (
                f"Data budget tahun {tahun} belum tersedia untuk biro Anda. "
                "Pilih salah satu tahun berikut:"
            ),
            "options": [{"label": str(y), "year": y} for y in tahun_tersedia[:MAKS_OPSI]],
        }

    # ---- Entity
    entity_id, token_entity = deteksi_entity(token, entities)
    if pilihan.get("entity_id") is not None:
        entity_id = pilihan["entity_id"]
    gabungan_diminta = str(entity_id) == "all"
    entity_eksplisit = entity_id is not None
    if entity_id is None:
        halaman = konteks_halaman.get("entity_id")
        entity_id = halaman if halaman not in (None, "") else "all"
    entity_id = str(entity_id)
    if entity_id != "all" and entity_id not in entity_map:
        entity_id = "all"

    rows = ambil_rows(tahun)
    if entity_id != "all":
        rows = [r for r in rows if str(r["entity_id"]) == entity_id]

    # ---- Commitment Item
    daftar_ci = {}
    for r in rows:
        nama = r.get("commitment_item_name")
        if nama == "Nama belum tersedia":
            nama = None
        daftar_ci.setdefault(str(r["commitment_item_code"]), nama)

    if pilihan.get("ci_code"):
        kode = str(pilihan["ci_code"])
        status_ci, kode_ci = ("satu", [kode]) if kode in daftar_ci else ("tidak", [])
    else:
        semua_kata_metrik = set().union(*KATA_METRIK.values())
        token_sisa = [
            t for t in token
            if t not in STOPWORDS and t not in semua_kata_metrik
            and t not in token_tahun and t not in token_entity
            and t not in KATA_SAPAAN and t not in KATA_BANTUAN
            and not re.fullmatch(r"20\d{2}", t)
        ]
        status_ci, kode_ci = cocokkan_ci(token_sisa, daftar_ci)

    nama_entity = "semua Unit Entity" if entity_id == "all" else entity_map[entity_id]
    lingkup = f"{nama_entity}, tahun {tahun}"
    catatan = (
        "Data per " + catatan_refresh[5:] if catatan_refresh and catatan_refresh.startswith("Data ")
        else (catatan_refresh or "Waktu refresh data belum tercatat")
    )

    if not rows:
        return {
            "status": "info",
            "text": f"Belum ada data budget untuk {lingkup}.",
            "note": catatan,
        }

    if status_ci == "tidak":
        return {
            "status": "info",
            "text": (
                "Commitment Item yang Anda maksud tidak ditemukan pada budget "
                f"biro Anda ({lingkup}). Coba tulis kode CI atau nama yang lebih lengkap."
            ),
            "suggestions": CONTOH_PERTANYAAN[:2],
        }

    # Rentang GL hanya ditampilkan untuk CI yang namanya kembar dengan CI lain
    hitung_nama = {}
    for nama in daftar_ci.values():
        if nama:
            hitung_nama[nama.strip().lower()] = hitung_nama.get(nama.strip().lower(), 0) + 1

    def peta_gl(kode_list):
        kode_list = [
            k for k in kode_list
            if daftar_ci.get(k) and hitung_nama.get(daftar_ci[k].strip().lower(), 0) > 1
        ]
        if not ambil_gl or not kode_list:
            return {}
        try:
            return ambil_gl(list(kode_list)) or {}
        except Exception:
            return {}

    if status_ci in ("banyak", "mungkin"):
        gl = peta_gl(kode_ci[:MAKS_OPSI])
        teks = (
            "Ada beberapa Commitment Item yang cocok. Pilih salah satu:"
            if status_ci == "banyak"
            else "Maksud Anda salah satu Commitment Item ini?"
        )
        opsi = [
            {"label": _label_ci(k, daftar_ci[k], gl.get(k)), "ci_code": k, "year": tahun,
             "entity_id": entity_id if entity_eksplisit or entity_id != "all" else None}
            for k in kode_ci[:MAKS_OPSI]
        ]
        if len(kode_ci) > MAKS_OPSI:
            teks += f" (menampilkan {MAKS_OPSI} dari {len(kode_ci)}; perjelas nama CI bila belum ada)"
        return {"status": "ask", "text": teks, "options": opsi}

    if status_ci == "satu":
        kode = kode_ci[0]
        rows_ci = [r for r in rows if str(r["commitment_item_code"]) == kode]
        gl_kode = peta_gl([kode]).get(kode)
        entity_ci = sorted({str(r["entity_id"]) for r in rows_ci})

        # CI ada di beberapa entity dan entity belum dipilih -> tanya balik
        if entity_id == "all" and len(entity_ci) > 1 and not gabungan_diminta:
            opsi = [
                {"label": entity_map.get(e, e), "ci_code": kode, "year": tahun, "entity_id": e}
                for e in entity_ci[:MAKS_OPSI]
            ]
            opsi.append({"label": "Gabungan semua entity", "ci_code": kode,
                         "year": tahun, "entity_id": "all"})
            return {
                "status": "ask",
                "text": (
                    f"{_label_ci(kode, daftar_ci[kode], gl_kode)} ada di {len(entity_ci)} Unit Entity. "
                    "Untuk entity yang mana?"
                ),
                "options": opsi,
            }

        if entity_id == "all" and len(entity_ci) == 1:
            nama_entity = entity_map.get(entity_ci[0], nama_entity)
            lingkup = f"{nama_entity}, tahun {tahun}"
            link_entity = entity_ci[0]
        else:
            link_entity = entity_id

        total = _jumlahkan(rows_ci)
        return {
            "status": "ok",
            "text": f"{_label_ci(kode, daftar_ci[kode], gl_kode)}\n{lingkup}:",
            "items": _items(total, metrik),
            "note": catatan,
            "link": {"url": buat_url(tahun, link_entity, kode),
                     "label": "Lihat di tabel Budget Detail"},
        }

    # status_ci == "kosong": total seluruh CI biro
    total = _jumlahkan(rows)
    jumlah_ci = len(daftar_ci)
    return {
        "status": "ok",
        "text": f"Total budget biro Anda ({lingkup}, {jumlah_ci} Commitment Item):",
        "items": _items(total, metrik),
        "note": catatan,
        "link": {"url": buat_url(tahun, entity_id, None),
                 "label": "Lihat di tabel Budget Detail"},
    }
