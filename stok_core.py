"""Logika inti penyesuaian stok (tanpa Streamlit, bisa dites terpisah).

Rumus (tervalidasi terhadap template historis):
    Stok sistem = Stok Awal + Mutasi Masuk - Mutasi Keluar
    Selisih     = Stok Opname - Stok sistem
    Selisih < 0 -> Pengurangan (kuantitas = nilai absolut)
    Selisih > 0 -> Penambahan
    Selisih = 0 -> tidak masuk template

Semua keputusan yang belum final dibuat eksplisit lewat `Pengaturan`,
bukan asumsi diam-diam. Lihat README.md.
"""
from __future__ import annotations

import io
import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field

# Header sheet "Template" file impor penyesuaian, urutan persis.
TEMPLATE_HEADERS = [
    "Nama Barang", "Kode", "Unit", "Kuantitas", "Biaya Satuan", "Gudang",
    "Tipe Penyesuaian", "Nama Dept Barang", "No Proyek Barang", "Keterangan",
    "No. Seri/Produksi Aktif", "Merupakan No. Produksi",
    "Nomor Unik/Produksi", "Kuantitas Nomor Produksi", "Tanggal Kadaluarsa",
]

MODE_KODE_SDIT = "kode_sdit"  # Kode SDIT -> Kantin SD; selain itu -> Karamat
MODE_HISTORIS = "historis"   # Minus: ikut jenjang; Plus: semua ke gudang SD
MODE_JENJANG = "jenjang"     # Minus & Plus: ikut jenjang pada nama barang
MODE_SATU = "satu"           # Semua ke satu gudang pilihan


@dataclass
class Pengaturan:
    mode_gudang: str = MODE_KODE_SDIT  # aturan gudang tetap
    gudang_sd: str = "Gudang Kantin SD-EKRAF"
    gudang_tk: str = "Gudang Utama Karamat-EKRAF"  # gudang selain SDIT
    gudang_satu: str = "Gudang Kantin SD-EKRAF"
    # Stok opname kosong: False = baris dikeluarkan dari penyesuaian
    # (persis hasil 27 Nov 2026). True = perlakukan sebagai 0.
    so_kosong_sebagai_nol: bool = False
    # Kode kosong diisi nama barang persis (pola template historis).
    kode_kosong_isi_nama: bool = True
    # Urutan prioritas sumber biaya satuan, dari yang didahulukan.
    prioritas_biaya: tuple = ("harga", "template_sebelumnya")  # default: Harga di Faktur pembelian
    kata_sd: tuple = ("SDIT", "SD ")
    kata_tk: tuple = ("TKIT", "TAUD", "TK ")


@dataclass
class Baris:
    nama: str
    kode: str = ""
    stok_awal: float = 0.0
    mutasi_masuk: float = 0.0
    mutasi_keluar: float = 0.0
    stok_opname: float | None = None   # None = kosong di file sumber
    unit: str = ""
    biaya: float | None = None
    sumber_biaya: str = ""
    gudang: str = ""
    peringatan: list = field(default_factory=list)
    # Nama berbeda penulisan antar sumber / tidak ketemu pasangan.
    # Baris seperti ini ditaruh di bawah pada output; aman bila stok
    # opname-nya kosong atau 0, warning bila terisi lebih dari 0.
    nama_perlu_perhatian: bool = False
    keterangan_nama: str = ""

    @property
    def stok_sistem(self) -> float:
        return self.stok_awal + self.mutasi_masuk - self.mutasi_keluar

    def selisih(self, so_kosong_sebagai_nol: bool = True):
        so = self.stok_opname
        if so is None:
            if not so_kosong_sebagai_nol:
                return None
            so = 0.0
        return so - self.stok_sistem


# ---------------------------------------------------------------- baca Excel
_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
       "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
       "pr": "http://schemas.openxmlformats.org/package/2006/relationships"}


def _col_idx(ref: str) -> int:
    letters = re.match(r"[A-Z]+", ref).group(0)
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def read_sheets_xml(data: bytes) -> dict:
    """Baca .xlsx langsung dari XML di dalam zip.

    Tahan terhadap file query yang filter tabelnya tidak valid sehingga
    ditolak openpyxl. Mengembalikan {nama_sheet: [(no_baris, [nilai, ...])]}
    dengan semua nilai berupa string ('' untuk sel kosong).
    """
    z = zipfile.ZipFile(io.BytesIO(data))
    shared = []
    if "xl/sharedStrings.xml" in z.namelist():
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
        for si in root.findall("m:si", _NS):
            shared.append("".join(t.text or "" for t in si.iterfind(".//m:t", _NS)))
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    relmap = {r.get("Id"): r.get("Target") for r in rels.findall("pr:Relationship", _NS)}
    out = {}
    for sh in wb.iterfind(".//m:sheet", _NS):
        name, rid = sh.get("name"), sh.get(f"{{{_NS['r']}}}id")
        target = relmap[rid].lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        root = ET.fromstring(z.read(target))
        rows, maxc = {}, 0
        for c in root.iterfind(".//m:sheetData/m:row/m:c", _NS):
            ref = c.get("r")
            ci = _col_idx(ref)
            ri = int(re.search(r"\d+", ref).group(0))
            t = c.get("t")
            v = c.find("m:v", _NS)
            if t == "s" and v is not None:
                val = shared[int(v.text)]
            elif t == "inlineStr":
                val = "".join(x.text or "" for x in c.iterfind(".//m:t", _NS))
            elif v is not None:
                val = v.text or ""
            else:
                val = ""
            rows.setdefault(ri, {})[ci] = val
            maxc = max(maxc, ci)
        out[name] = [(ri, [rows[ri].get(i, "") for i in range(maxc + 1)])
                     for ri in sorted(rows)]
    return out


def _num(x):
    """String/angka -> float, atau None bila kosong/tidak terbaca."""
    if x is None:
        return None
    if isinstance(x, (int, float)):
        return float(x)
    s = str(x).strip().replace(" ", "")
    if s in ("", "-", "None"):
        return None
    try:
        return float(s.replace(".", "").replace(",", ".")) if re.search(r",\d+$", s) \
            else float(s)
    except ValueError:
        return None


def _norm_header(s) -> str:
    return re.sub(r"\s+", " ", str(s or "").strip().lower())


def deteksi_kolom(header: list):
    """Petakan kolom sheet hasil query dari headernya. None bila tidak cocok."""
    h = [_norm_header(x) for x in header]
    def cari(*kata):
        for i, x in enumerate(h):
            if any(k in x for k in kata):
                return i
        return None
    masuk = cari("mutasi masuk")
    keluar = cari("mutasi keluar")
    so = cari("stok opname")
    nama = cari("nama barang")
    kode = cari("kode barang", "kode")
    if None in (masuk, keluar, so, nama):
        return None
    # Stok awal = kolom tepat sebelum Mutasi Masuk (headernya tanggal, berubah-ubah).
    awal = masuk - 1
    if awal < 0 or awal in (nama, kode):
        return None
    return dict(nama=nama, kode=kode, awal=awal, masuk=masuk, keluar=keluar, so=so)


def sheet_kandidat(sheets: dict) -> list:
    """Nama sheet yang header baris pertamanya cocok pola hasil query."""
    hasil = []
    for name, table in sheets.items():
        if table and deteksi_kolom(table[0][1]) is not None:
            hasil.append(name)
    # Sheet3 adalah sheet hasil yang tervalidasi pada file historis.
    hasil.sort(key=lambda n: (n != "Sheet3", n))
    return hasil


def parse_sheet_query(table: list) -> list:
    """Tabel sheet hasil query -> daftar Baris (selisih belum dihitung)."""
    if not table:
        return []
    kol = deteksi_kolom(table[0][1])
    if kol is None:
        raise ValueError("Header sheet tidak dikenali sebagai hasil query stok opname.")
    baris_list = []
    for _ri, vals in table[1:]:
        def ambil(k):
            i = kol[k]
            return vals[i] if i is not None and i < len(vals) else ""
        nama = str(ambil("nama") or "").strip()
        if not nama:
            continue
        b = Baris(
            nama=nama,
            kode=str(ambil("kode") or "").strip(),
            stok_awal=_num(ambil("awal")) or 0.0,
            mutasi_masuk=_num(ambil("masuk")) or 0.0,
            mutasi_keluar=_num(ambil("keluar")) or 0.0,
            stok_opname=_num(ambil("so")),
        )
        baris_list.append(b)
    return baris_list



def normalisasi_nama(nama: str) -> str:
    """Kunci pencocokan nama: abaikan huruf besar/kecil, spasi ganda, dan
    tanda hubung vs spasi,

    Contoh yang menjadi kunci sama: "Kerudung - M", "Kerudung-M",
    "KERUDUNG  -  M", "Set-Akhwat-Custom" dan "Set-Akhwat-CUSTOM".
    Normalisasi hanya untuk mencocokkan; nama asli tiap sumber tetap
    disimpan dan ditampilkan untuk dikonfirmasi, tidak digabung diam-diam.
    """
    s = str(nama or "").strip().lower()
    # Tanda hubung dan spasi dianggap sama: "Kerudung - M",
    # "Kerudung-M", dan "Kerudung M" menjadi kunci yang sama.
    s = s.replace("-", " ")
    s = re.sub(r"\s+", " ", s)
    return s.strip()


# ------------------------------------------------------- sumber biaya satuan
def parse_sumber_biaya(sheets: dict) -> dict:
    """Ambil peta nama(ternormalisasi) -> (biaya satuan, nama asli).

    Prioritas bentuk yang dikenali:
    1. Ringkasan pivot faktur pembelian: kolom Row Labels +
       Sum of Rata Rata (sumber biaya satuan yang disepakati).
    2. Sheet Template: Nama Barang + Biaya Satuan.
    3. Nama Barang + kolom harga satuan/@Harga (bukan Total Harga).
    """
    # 1) Pivot: Row Labels + Sum of Rata Rata
    for _name, table in sheets.items():
        hi, header = _cari_header(table, "row labels", "sum of rata rata")
        if hi is None:
            continue
        nama_i = _kolom(header, "row labels")
        biaya_i = _kolom(header, "sum of rata rata")
        peta = {}
        for _ri, vals in table[hi + 1:]:
            nama_asli = str(_sel(vals, nama_i) or "").strip()
            biaya = _num(_sel(vals, biaya_i))
            if nama_asli and biaya is not None and nama_asli.lower() != "grand total":
                peta.setdefault(normalisasi_nama(nama_asli),
                                (biaya, nama_asli))
        if peta:
            return peta
    # 2/3) Nama Barang + biaya/harga satuan
    peta = {}
    for _name, table in sheets.items():
        for hi in range(min(10, len(table))):
            header = [_norm_header(x) for x in table[hi][1]]
            nama_i = next((i for i, x in enumerate(header)
                           if "nama barang" in x), None)
            if nama_i is None:
                continue
            biaya_i = next((i for i, x in enumerate(header)
                            if "biaya satuan" in x or "rata rata" in x), None)
            if biaya_i is None:
                kandidat = [i for i, x in enumerate(header)
                            if ("harga" in x or "biaya" in x)
                            and "total" not in x]
                biaya_i = kandidat[0] if kandidat else None
            if biaya_i is None:
                continue
            for _ri, vals in table[hi + 1:]:
                nama_asli = str(_sel(vals, nama_i) or "").strip()
                biaya = _num(_sel(vals, biaya_i))
                if nama_asli and biaya is not None:
                    peta.setdefault(normalisasi_nama(nama_asli),
                                    (biaya, nama_asli))
            break
    return peta


def gabung_sumber_biaya(daftar_sheets: list) -> dict:
    """Gabungkan beberapa file sumber biaya (mis. template Minus dan
    Plus periode sebelumnya) menjadi satu peta. File pertama menang
    bila nama yang sama muncul di lebih dari satu file."""
    peta = {}
    for sheets in daftar_sheets:
        for kunci, nilai in parse_sumber_biaya(sheets).items():
            peta.setdefault(kunci, nilai)
    return peta


def _sel(vals, i):
    return vals[i] if i is not None and i < len(vals) else ""


def _cari_header(table, *wajib, maks_baris=12):
    """Baris header pertama yang memuat semua kata wajib. (indeks, header)"""
    for hi in range(min(maks_baris, len(table))):
        header = [_norm_header(x) for x in table[hi][1]]
        if all(any(k in x for x in header) for k in wajib):
            return hi, header
    return None, None


def _kolom(header, *kata):
    for i, x in enumerate(header):
        if any(k in x for k in kata):
            return i
    return None


def _tambah(peta, nama, kode, **nilai):
    # Pencocokan antar sumber memakai nama persis (persis hasil 27 Nov):
    # varian penulisan tidak digabung, hanya dilaporkan untuk konfirmasi.
    kunci = nama.strip()
    if not kunci:
        return
    entri = peta.setdefault(kunci, dict(nama=nama, varian={nama}, kode=""))
    entri["varian"].add(nama)
    if kode and not entri["kode"]:
        entri["kode"] = kode
    for k, v in nilai.items():
        entri[k] = entri.get(k, 0.0) + v


def parse_stok_awal(sheets: dict, kategori: str = "Seragam") -> dict:
    """File Kuantitas Barang per Gudang -> {kunci: {nama, kode, qty}}.

    Mengambil kolom Total Nama Gudang (semua gudang). Bila kolom kategori
    ada dan `kategori` diisi, hanya kategori itu yang diambil.
    """
    for _name, table in sheets.items():
        hi, header = _cari_header(table, "nama barang", "total nama gudang")
        if hi is None:
            continue
        nama_i = _kolom(header, "nama barang")
        kode_i = _kolom(header, "kode barang")
        kat_i = _kolom(header, "kategori barang")
        total_i = _kolom(header, "total nama gudang")
        mulai = hi + 1
        # Baris sub-header "Kuantitas / Total Biaya" dilewati.
        if mulai < len(table) and any(
                "kuantitas" in _norm_header(x) for x in table[mulai][1]):
            mulai += 1
        peta = {}
        for _ri, vals in table[mulai:]:
            nama = str(_sel(vals, nama_i) or "").strip()
            if not nama or nama.lower().startswith("total"):
                continue
            if kategori and kat_i is not None:
                kat = str(_sel(vals, kat_i) or "").strip()
                if kat and kat.lower() != kategori.strip().lower():
                    continue
            _tambah(peta, nama, str(_sel(vals, kode_i) or "").strip(),
                    qty=_num(_sel(vals, total_i)) or 0.0)
        if peta:
            return peta
    raise ValueError("File stok awal tidak dikenali: tidak ada sheet dengan "
                     "kolom Nama Barang dan Total Nama Gudang.")


def parse_mutasi(sheets: dict, kategori: str = "Seragam") -> dict:
    """File Mutasi per Gudang -> {kunci: {nama, kode, masuk, keluar}}.

    Baris saldo awal dikeluarkan, sisanya digroup per barang.
    Pemindahan antar gudang tetap terhitung masuk+keluar (net nol).
    """
    for _name, table in sheets.items():
        hi, header = _cari_header(table, "nama barang", "deskripsi",
                                  "masuk", "keluar")
        if hi is None:
            continue
        nama_i = _kolom(header, "nama barang")
        kode_i = _kolom(header, "kode barang")
        desk_i = _kolom(header, "deskripsi")
        masuk_i = next(i for i, x in enumerate(header) if x == "masuk")
        keluar_i = next(i for i, x in enumerate(header) if x == "keluar")
        kat_i = next((i for i, x in enumerate(header) if "kategori" in x),
                     None)
        peta = {}
        for _ri, vals in table[hi + 1:]:
            nama = str(_sel(vals, nama_i) or "").strip()
            desk = str(_sel(vals, desk_i) or "").strip().lower()
            if not nama or desk.startswith("saldo barang per"):
                continue
            if kategori and kat_i is not None:
                kat = str(_sel(vals, kat_i) or "").strip()
                if kat and kat.lower() != kategori.strip().lower():
                    continue
            _tambah(peta, nama, str(_sel(vals, kode_i) or "").strip(),
                    masuk=_num(_sel(vals, masuk_i)) or 0.0,
                    keluar=_num(_sel(vals, keluar_i)) or 0.0)
        if peta:
            return peta
    raise ValueError("File mutasi tidak dikenali: tidak ada sheet dengan "
                     "kolom Nama Barang, Deskripsi, Masuk, Keluar.")


def opsi_kolom_opname(sheets: dict) -> list:
    """Pilihan kolom hasil opname: [(sheet, indeks_kolom, label)]."""
    opsi = []
    for name, table in sheets.items():
        hi, header = _cari_header(table, "nama barang", "hasil stok opname")
        if hi is None:
            continue
        for i, x in enumerate(header):
            if "hasil stok opname" in x:
                label = str(table[hi][1][i]).strip()
                opsi.append((name, i, f"{name} — {label}"))
    return opsi


def parse_opname(sheets: dict, sheet: str, kolom_so: int) -> dict:
    """File hasil stok opname -> {kunci: {nama, kode, so}}."""
    table = sheets[sheet]
    hi, header = _cari_header(table, "nama barang", "hasil stok opname")
    nama_i = _kolom(header, "nama barang")
    kode_i = _kolom(header, "kode barang")
    peta = {}
    for _ri, vals in table[hi + 1:]:
        nama = str(_sel(vals, nama_i) or "").strip()
        kode = str(_sel(vals, kode_i) or "").strip()
        so = _num(_sel(vals, kolom_so))
        if not nama or nama.lower().startswith("total"):
            continue
        if so is None and not kode:
            continue  # baris label/pemisah, bukan barang
        kunci = nama.strip()
        entri = peta.setdefault(kunci, dict(nama=nama, varian={nama},
                                            kode=kode, so=None))
        entri["varian"].add(nama)
        if kode and not entri["kode"]:
            entri["kode"] = kode
        if so is not None:
            entri["so"] = (entri["so"] or 0.0) + so
    return peta


def gabung_tiga_sumber(stok_awal: dict, mutasi: dict, opname: dict):
    """Gabungkan tiga sumber berdasarkan nama persis.

    Varian penulisan tidak digabung (persis hasil 27 Nov 2026); barang
    yang penulisannya berbeda antar sumber dan yang tidak ketemu
    pasangannya masuk laporan konfirmasi. Nama/kode tampilan diambil
    dari stok awal (ekspor Accurate) bila ada, lalu mutasi, lalu opname.
    """
    grup_normal = {}
    for sumber in (stok_awal, mutasi, opname):
        for kunci in sumber:
            grup_normal.setdefault(normalisasi_nama(kunci), set()).add(kunci)
    baris_list, laporan = [], []
    for kunci in sorted(set(stok_awal) | set(mutasi) | set(opname)):
        a, m, o = stok_awal.get(kunci), mutasi.get(kunci), opname.get(kunci)
        utama = a or m or o
        kode = next((e["kode"] for e in (a, m, o) if e and e["kode"]), "")
        b = Baris(
            nama=utama["nama"], kode=kode,
            stok_awal=a["qty"] if a else 0.0,
            mutasi_masuk=m["masuk"] if m else 0.0,
            mutasi_keluar=m["keluar"] if m else 0.0,
            stok_opname=o["so"] if o else None,
        )
        baris_list.append(b)
        varian = {}
        for label, e in (("Stok awal", a), ("Mutasi", m), ("Opname", o)):
            if e:
                varian[label] = sorted(e["varian"])
        semua_varian = sorted(set().union(*varian.values())) if varian else []
        masalah = []
        if len(grup_normal.get(normalisasi_nama(kunci), set())) > 1:
            masalah.append("Penulisan nama berbeda antar sumber, "
                           "tidak digabung (nama persis)")
        if o and not a:
            masalah.append("Ada di opname, tidak ada di stok awal")
        if a and not o:
            masalah.append("Ada di stok awal, tidak ada di opname")
        if m and not a and not o:
            masalah.append("Hanya ada di mutasi")
        if masalah:
            b.nama_perlu_perhatian = True
            b.keterangan_nama = "; ".join(masalah)
            # Aman selama hasil stok opname kosong atau 0; warning
            # bila terisi lebih dari 0 (keputusan pemilik proses).
            status = ("Aman" if not b.stok_opname else "Warning")
            laporan.append(dict(nama=b.nama, masalah=masalah,
                                varian=varian, stok_opname=b.stok_opname,
                                status=status))
    baris_list.sort(key=lambda b: b.nama.lower())
    # Yang aman di atas, yang warning dimasukkan ke bawah.
    laporan.sort(key=lambda x: (x["status"] != "Aman", x["nama"].lower()))
    return baris_list, laporan


# ------------------------------------------------------------------ logika
def jenjang(nama: str, p: Pengaturan) -> str:
    """'tk' bila nama mengandung kata TK/Taud, 'sd' bila kata SD, else ''."""
    u = " " + nama.upper() + " "
    if any(k.upper() in u for k in p.kata_tk):
        return "tk"
    if any(k.upper() in u for k in p.kata_sd):
        return "sd"
    return ""


def tentukan_gudang(b: Baris, selisih: float, p: Pengaturan) -> str:
    if p.mode_gudang == MODE_SATU:
        return p.gudang_satu
    if p.mode_gudang == MODE_KODE_SDIT:
        # Aturan pemilik proses: kode barang SDIT -> Gudang Kantin
        # SD-EKRAF, selain itu -> Gudang Utama Karamat-EKRAF. Kode
        # didahulukan; nama dipakai bila kode tidak memuat penanda unit
        # (mis. kode kosong/numerik), karena di data client kode sering
        # sama dengan nama barang.
        kode = (b.kode or "").upper()
        if "SDIT" in kode:
            return p.gudang_sd
        if "TKIT" in kode or "TAUD" in kode:
            return p.gudang_tk
        return p.gudang_sd if "SDIT" in b.nama.upper() else p.gudang_tk
    j = jenjang(b.nama, p)
    if p.mode_gudang == MODE_HISTORIS and selisih > 0:
        return p.gudang_sd          # pola historis: Plus semua ke gudang SD
    return p.gudang_tk if j == "tk" else p.gudang_sd




def saran_nama_mirip(baris_list: list) -> list:
    """Kelompok nama yang sama setelah normalisasi tapi beda penulisan.

    Hanya saran untuk dikonfirmasi manusia; tidak pernah digabung otomatis.
    """
    grup = {}
    for b in baris_list:
        grup.setdefault(normalisasi_nama(b.nama), set()).add(b.nama)
    return [sorted(v) for v in grup.values() if len(v) > 1]


def proses(baris_list: list, p: Pengaturan, sumber_biaya: dict | None = None):
    """Hitung selisih, gudang, biaya, peringatan. Mengembalikan dict hasil."""
    sumber_biaya = sumber_biaya or {}
    minus, plus, nol, dilewati = [], [], [], []
    for b in baris_list:
        b.peringatan = []
        sel = b.selisih(p.so_kosong_sebagai_nol)
        if b.stok_opname is None:
            if p.so_kosong_sebagai_nol:
                b.peringatan.append("Stok opname kosong, diperlakukan sebagai 0")
            else:
                b.peringatan.append("Stok opname kosong, dikeluarkan (belum dihitung?)")
        if sel is None:
            dilewati.append(b)
            continue
        if sel == 0:
            nol.append(b)
            continue
        b.gudang = tentukan_gudang(b, sel, p)
        if (jenjang(b.nama, p) == ""
                and p.mode_gudang in (MODE_HISTORIS, MODE_JENJANG)):
            b.peringatan.append("Jenjang tidak terbaca dari nama")
        if not b.kode:
            if p.kode_kosong_isi_nama:
                b.peringatan.append("Kode kosong, diisi nama barang (pola historis)")
            else:
                b.peringatan.append("Kode kosong")
        elif len(b.kode) > 30:
            b.peringatan.append(f"Kode {len(b.kode)} karakter (>30, tidak dipotong)")
        # Biaya satuan sesuai prioritas; kosong tetap kosong + peringatan.
        b.biaya, b.sumber_biaya = None, ""
        for sumber in p.prioritas_biaya:
            entri = sumber_biaya.get(sumber, {}).get(
                normalisasi_nama(b.nama))
            if entri is not None:
                if isinstance(entri, tuple):
                    b.biaya, nama_asli = entri
                    if nama_asli != b.nama:
                        b.peringatan.append(
                            "Biaya dicocokkan setelah normalisasi nama "
                            f"({nama_asli!r})")
                else:
                    b.biaya = entri
                b.sumber_biaya = sumber
                break
        if b.biaya is None:
            b.peringatan.append("Biaya satuan kosong")
        if b.nama_perlu_perhatian and b.stok_opname:
            b.peringatan.append(
                "WARNING nama berbeda/tidak ketemu pasangan dan stok "
                f"opname terisi ({b.stok_opname:g}): {b.keterangan_nama}")
        (minus if sel < 0 else plus).append(b)
    # Baris nama bermasalah dimasukkan ke bawah pada output.
    minus.sort(key=lambda b: (b.nama_perlu_perhatian, b.nama.lower()))
    plus.sort(key=lambda b: (b.nama_perlu_perhatian, b.nama.lower()))
    return dict(minus=minus, plus=plus, nol=nol, dilewati=dilewati,
                total=len(baris_list),
                qty_minus=sum(-b.selisih(p.so_kosong_sebagai_nol) for b in minus),
                qty_plus=sum(b.selisih(p.so_kosong_sebagai_nol) for b in plus),
                nama_mirip=saran_nama_mirip(baris_list))


def baris_template(b: Baris, selisih: float, p: Pengaturan) -> dict:
    """Satu baris dict siap tulis ke sheet Template (15 kolom)."""
    kode = b.kode or (b.nama if p.kode_kosong_isi_nama else "")
    qty = abs(selisih)
    return {
        "Nama Barang": b.nama,
        "Kode": kode,
        "Unit": None,  # kosong, persis template 27 Nov
        "Kuantitas": int(qty) if float(qty).is_integer() else qty,
        "Biaya Satuan": (int(b.biaya) if b.biaya is not None
                         and float(b.biaya).is_integer() else b.biaya),
        "Gudang": b.gudang,
        "Tipe Penyesuaian": "Pengurangan" if selisih < 0 else "Penambahan",
        "Nama Dept Barang": None, "No Proyek Barang": None,
        "Keterangan": (
            "WARNING: nama berbeda/tidak ketemu pasangan, stok opname "
            f"terisi {b.stok_opname:g}. {b.keterangan_nama}"
            if b.nama_perlu_perhatian and b.stok_opname
            else None),
        "No. Seri/Produksi Aktif": None, "Merupakan No. Produksi": None,
        "Nomor Unik/Produksi": None, "Kuantitas Nomor Produksi": None,
        "Tanggal Kadaluarsa": None,
    }


def lengkapkan_baris_template(rows: list) -> list:
    """Lengkapi baris hasil edit tabel menjadi 15 kolom template.

    Nilai per baris dipertahankan apa adanya (termasuk Keterangan
    WARNING nama bermasalah); kolom yang tidak ada/kosong menjadi None.
    """
    return [{h: (r.get(h) if r.get(h) != "" else None)
             for h in TEMPLATE_HEADERS} for r in rows]


def tulis_template_xlsx(rows: list) -> bytes:
    """Tulis daftar dict baris_template menjadi .xlsx sheet 'Template'."""
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Template"
    ws.append(TEMPLATE_HEADERS)
    for r in rows:
        ws.append([r.get(h) for h in TEMPLATE_HEADERS])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def laporan_cek(hasil: dict, p: Pengaturan) -> str:
    """Laporan pengecekan teks (Markdown) untuk diunduh/dibaca."""
    garis = ["# Laporan Pengecekan Penyesuaian Stok", "",
             f"- Total barang dianalisis: {hasil['total']}",
             f"- Selisih 0 (tidak masuk template): {len(hasil['nol'])}",
             f"- Minus/Pengurangan: {len(hasil['minus'])} barang, "
             f"{hasil['qty_minus']:g} pcs",
             f"- Plus/Penambahan: {len(hasil['plus'])} barang, "
             f"{hasil['qty_plus']:g} pcs",
             f"- Dilewati (opname kosong): {len(hasil['dilewati'])}",
             f"- Mode gudang: {p.mode_gudang} "
             f"(SD={p.gudang_sd!r}, TK/Taud={p.gudang_tk!r}, "
             f"satu={p.gudang_satu!r})",
             f"- Opname kosong sebagai 0: {p.so_kosong_sebagai_nol}",
             f"- Prioritas biaya: {' > '.join(p.prioritas_biaya)}", ""]
    for judul, daftar in (("Minus", hasil["minus"]), ("Plus", hasil["plus"]),
                          ("Dilewati", hasil["dilewati"])):
        garis.append(f"## {judul}")
        for b in daftar:
            sel = b.selisih(p.so_kosong_sebagai_nol)
            garis.append(f"- {b.nama} | selisih {sel if sel is not None else '?'} "
                         f"| gudang {b.gudang or '-'} | biaya {b.biaya} "
                         f"({b.sumber_biaya or 'kosong'})"
                         + (f" | PERINGATAN: {'; '.join(b.peringatan)}"
                            if b.peringatan else ""))
        garis.append("")
    if hasil["nama_mirip"]:
        garis.append("## Nama mirip (saran saja, tidak digabung otomatis)")
        for grup in hasil["nama_mirip"]:
            garis.append("- " + "  vs  ".join(repr(x) for x in grup))
    return "\n".join(garis) + "\n"


# ------------------------------------------------------- master data Accurate
def parse_master(sheets: dict) -> dict:
    """File Daftar Barang dan Jasa -> {kunci nama: {nama, kode, satuan,
    kategori, harga_beli, harga_jual}}.

    Memilih sheet dengan baris terbanyak yang headernya memuat Nama Barang
    dan Kode Barang. Ini sumber kode Accurate untuk pemetaan dari nama/
    kode client.
    """
    terbaik = {}
    for _name, table in sheets.items():
        hi, header = _cari_header(table, "nama barang", "kode barang")
        if hi is None:
            continue
        nama_i = _kolom(header, "nama barang")
        kode_i = _kolom(header, "kode barang")
        kat_i = _kolom(header, "kategori barang")
        satuan_i = _kolom(header, "nama satuan", "satuan")
        beli_i = _kolom(header, "harga beli")
        jual_i = _kolom(header, "harga jual")
        peta = {}
        for _ri, vals in table[hi + 1:]:
            nama = str(_sel(vals, nama_i) or "").strip()
            if not nama or nama.lower() == "nama barang":
                continue
            peta.setdefault(normalisasi_nama(nama), dict(
                nama=nama,
                kode=str(_sel(vals, kode_i) or "").strip(),
                satuan=str(_sel(vals, satuan_i) or "").strip(),
                kategori=str(_sel(vals, kat_i) or "").strip(),
                harga_beli=_num(_sel(vals, beli_i)),
                harga_jual=_num(_sel(vals, jual_i)),
            ))
        if len(peta) > len(terbaik):
            terbaik = peta
    if not terbaik:
        raise ValueError("File master tidak dikenali: tidak ada sheet dengan "
                         "kolom Nama Barang dan Kode Barang.")
    return terbaik


def terapkan_master(baris_list: list, master: dict) -> list:
    """Petakan kode client ke kode Accurate berdasarkan nama ternormalisasi.

    Mengembalikan laporan pemetaan: barang yang kodenya diganti dan yang
    tidak ketemu di master. Nama tampilan tidak diubah; satuan diisi dari
    master bila ada.
    """
    laporan = []
    for b in baris_list:
        entri = master.get(normalisasi_nama(b.nama))
        if entri is None:
            laporan.append(dict(nama=b.nama, kode_client=b.kode,
                                kode_accurate="", status="Tidak ketemu di master"))
            continue
        # Unit sengaja tidak diisi dari master: template hasil 27 Nov
        # kolom Unit-nya kosong semua.
        if entri["kode"] and entri["kode"] != b.kode:
            laporan.append(dict(nama=b.nama, kode_client=b.kode,
                                kode_accurate=entri["kode"],
                                status="Kode diganti ke kode Accurate"))
            b.kode = entri["kode"]
    return laporan
