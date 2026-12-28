# -*- coding: utf-8 -*-
"""
APLIKASI SERVIS ELEKTRONIK  (v2)
Python 3.12 | customtkinter | sqlite3 | Pillow

Modul:
  1. Data Pelanggan / Pemasok  (alamat pengiriman, alamat penagihan, no HP)
  2. Faktur Penjualan & Faktur Pembelian  (+ lampiran gambar yang TIDAK ikut dicetak)
  3. Surat Jalan / Label Pengiriman  (bisa disalin dari faktur, tetap bisa diedit)
  4. Beranda: daftar faktur per status pembayaran & status servis + total uang otomatis
  Ekspor: PDF, PNG, JPG, BMP (faktur, surat jalan, label)
  Cetak : pratinjau dengan pilihan printer, ukuran kertas, posisi cetak, dialog printer
          (cetak langsung ke printer memerlukan:  python -m pip install pywin32)

Install:  python -m pip install customtkinter pillow pywin32
"""
import os
import re
import sys
import json
import uuid
import shutil
import sqlite3
import zipfile
import tempfile
import datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

import customtkinter as ctk

try:
    from PIL import Image, ImageDraw, ImageFont
except ImportError:  # dicek lagi saat membuat dokumen
    Image = ImageDraw = ImageFont = None

# ----------------------------------------------------------------------------
# KONFIGURASI
# ----------------------------------------------------------------------------
APP_DIR = os.path.dirname(os.path.abspath(
    sys.executable if getattr(sys, "frozen", False) else __file__))
DB_FILE = os.path.join(APP_DIR, "servis_elektronik.db")
LAMPIRAN_DIR = os.path.join(APP_DIR, "lampiran")
CETAK_DIR = os.path.join(APP_DIR, "cetak")

STATUS_SERVIS = ["Belum Diservis", "Dalam Proses", "Sudah Diservis", "Batal"]
STATUS_BAYAR = ["Jatuh Tempo", "Masa Tenggang", "Belum Jatuh Tempo", "Lunas", "Batal"]
KARTU_BAYAR = ["Semua", "Jatuh Tempo", "Masa Tenggang", "Belum Jatuh Tempo", "Lunas"]
METODE_FAKTUR = ["Tunai", "COD", "Transfer", "Manual"]
METODE_SJ = ["COD", "Tunai", "Manual", "Transfer"]
KURIR_DEFAULT = "JNE,J&T,SiCepat,Anteraja,Pos Indonesia,Ambil Sendiri,Kurir Toko"
JENIS_MAP = {"Penjualan": "JUAL", "Pembelian": "BELI", "Semua": ""}
JENIS_NAMA = {"JUAL": "Penjualan", "BELI": "Pembelian"}


# ----------------------------------------------------------------------------
# UTILITAS
# ----------------------------------------------------------------------------
def rp(n):
    try:
        return "Rp " + "{:,.0f}".format(float(n)).replace(",", ".")
    except (TypeError, ValueError):
        return "Rp 0"


def num(s):
    """'150.000' / '150000' / 'Rp 1.500,50' -> float."""
    s = str(s).replace("Rp", "").replace(" ", "").strip()
    if not s:
        return 0.0
    s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def hari_ini():
    return datetime.date.today().strftime("%Y-%m-%d")


def norm_tgl(s):
    """Terima 2026-12-18 / 18-12-2026 / 18/12/2026 -> ISO. '' bila kosong, None bila salah."""
    s = (s or "").strip()
    if not s:
        return ""
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y"):
        try:
            return datetime.datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return None


def tampil_tgl(iso):
    try:
        return datetime.datetime.strptime(iso, "%Y-%m-%d").strftime("%d-%m-%Y")
    except (ValueError, TypeError):
        return ""


def satu_baris(s):
    """Teks banyak baris -> satu baris (untuk ditampilkan di tabel)."""
    return " | ".join(x.strip() for x in str(s or "").splitlines() if x.strip())


def nama_aman(s):
    return re.sub(r'[\\/:*?"<>|]+', "-", str(s)).strip() or "dokumen"


def buka_file(path):
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            os.system(f'open "{path}"')
        else:
            os.system(f'xdg-open "{path}"')
    except Exception:
        messagebox.showinfo("File", f"File tersimpan di:\n{path}")


def ambil(w):
    if isinstance(w, ctk.CTkTextbox):
        return w.get("1.0", "end").strip()
    return w.get().strip()


def isi(w, v):
    v = "" if v is None else str(v)
    if isinstance(w, ctk.CTkTextbox):
        w.delete("1.0", "end")
        w.insert("1.0", v)
    elif isinstance(w, ctk.CTkComboBox):
        w.set(v)
    else:
        w.delete(0, "end")
        w.insert(0, v)


# ----------------------------------------------------------------------------
# DATABASE
# ----------------------------------------------------------------------------
class Database:
    def __init__(self, path):
        self.conn = sqlite3.connect(path)
        self.conn.row_factory = sqlite3.Row
        self.buat_tabel()

    def buat_tabel(self):
        self.conn.executescript("""
        CREATE TABLE IF NOT EXISTS pengaturan(kunci TEXT PRIMARY KEY, nilai TEXT);
        CREATE TABLE IF NOT EXISTS pelanggan(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            tipe TEXT DEFAULT 'Pelanggan', nama TEXT NOT NULL,
            telp TEXT DEFAULT '', alamat_kirim TEXT DEFAULT '',
            alamat_tagih TEXT DEFAULT '');
        CREATE TABLE IF NOT EXISTS faktur(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            jenis TEXT NOT NULL, nomor TEXT UNIQUE, tanggal TEXT,
            jatuh_tempo TEXT DEFAULT '', pelanggan_id INTEGER,
            nama TEXT DEFAULT '', telp TEXT DEFAULT '',
            alamat_kirim TEXT DEFAULT '', alamat_tagih TEXT DEFAULT '',
            tgl_masuk TEXT DEFAULT '', status_servis TEXT DEFAULT 'Belum Diservis',
            deskripsi TEXT DEFAULT '', kurir TEXT DEFAULT '',
            metode_bayar TEXT DEFAULT 'Tunai', diskon REAL DEFAULT 0,
            biaya_kirim REAL DEFAULT 0, dibayar REAL DEFAULT 0,
            catatan TEXT DEFAULT '');
        CREATE TABLE IF NOT EXISTS faktur_item(
            id INTEGER PRIMARY KEY AUTOINCREMENT, faktur_id INTEGER NOT NULL,
            nama TEXT, qty REAL, harga REAL);
        CREATE TABLE IF NOT EXISTS faktur_lampiran(
            id INTEGER PRIMARY KEY AUTOINCREMENT, faktur_id INTEGER NOT NULL,
            nama_asli TEXT, path TEXT);
        CREATE TABLE IF NOT EXISTS surat_jalan(
            id INTEGER PRIMARY KEY AUTOINCREMENT, nomor TEXT UNIQUE, tanggal TEXT,
            faktur_id INTEGER,
            penerima_nama TEXT DEFAULT '', penerima_telp TEXT DEFAULT '',
            penerima_alamat TEXT DEFAULT '',
            pengirim_nama TEXT DEFAULT '', pengirim_telp TEXT DEFAULT '',
            pengirim_alamat TEXT DEFAULT '',
            kurir TEXT DEFAULT '', resi TEXT DEFAULT '',
            metode_bayar TEXT DEFAULT 'COD', nilai_cod REAL DEFAULT 0,
            berat TEXT DEFAULT '', catatan TEXT DEFAULT '');
        CREATE TABLE IF NOT EXISTS sj_item(
            id INTEGER PRIMARY KEY AUTOINCREMENT, sj_id INTEGER NOT NULL,
            nama TEXT, qty REAL, keterangan TEXT DEFAULT '');
        """)
        for k, v in (("nama_usaha", "NAMA USAHA SERVIS ELEKTRONIK"),
                     ("alamat_usaha", "Alamat usaha Anda"),
                     ("telp_usaha", "08xx-xxxx-xxxx"),
                     ("masa_tenggang", "3"), ("kurir_list", KURIR_DEFAULT),
                     ("catatan_faktur", ""), ("logo", "")):
            self.conn.execute(
                "INSERT OR IGNORE INTO pengaturan(kunci,nilai) VALUES(?,?)", (k, v))
        self.conn.commit()

    def q(self, sql, params=()):
        return self.conn.execute(sql, params).fetchall()

    def one(self, sql, params=()):
        return self.conn.execute(sql, params).fetchone()

    def x(self, sql, params=()):
        cur = self.conn.execute(sql, params)
        self.conn.commit()
        return cur.lastrowid

    def get_set(self, kunci):
        r = self.one("SELECT nilai FROM pengaturan WHERE kunci=?", (kunci,))
        return r["nilai"] if r else ""

    def set_set(self, kunci, nilai):
        self.x("INSERT OR REPLACE INTO pengaturan(kunci,nilai) VALUES(?,?)", (kunci, nilai))


db = None


# ----------------------------------------------------------------------------
# LOGIKA BISNIS
# ----------------------------------------------------------------------------
def ambil_usaha():
    logo = db.get_set("logo")
    logo_path = os.path.join(LAMPIRAN_DIR, logo) if logo else ""
    if logo_path and not os.path.exists(logo_path):
        logo_path = ""
    return dict(nama=db.get_set("nama_usaha"), alamat=db.get_set("alamat_usaha"),
                telp=db.get_set("telp_usaha"), logo=logo_path)


def daftar_kurir():
    return [k.strip() for k in db.get_set("kurir_list").split(",") if k.strip()] or [""]


def nomor_baru(prefix, tabel):
    ym = datetime.date.today().strftime("%Y%m")
    n = db.one(f"SELECT COUNT(*) FROM {tabel} WHERE nomor LIKE ?",
               (f"{prefix}-{ym}-%",))[0] + 1
    while db.one(f"SELECT 1 FROM {tabel} WHERE nomor=?", (f"{prefix}-{ym}-{n:04d}",)):
        n += 1
    return f"{prefix}-{ym}-{n:04d}"


def masa_tenggang():
    try:
        return max(0, int(float(db.get_set("masa_tenggang"))))
    except ValueError:
        return 3


def status_bayar(f, sisa, tenggang):
    """f: dict/Row dengan jatuh_tempo & status_servis."""
    if f["status_servis"] == "Batal":
        return "Batal"
    if sisa <= 0:
        return "Lunas"
    jt = f["jatuh_tempo"]
    if not jt:
        return "Belum Jatuh Tempo"
    try:
        sel = (datetime.date.fromisoformat(jt) - datetime.date.today()).days
    except ValueError:
        return "Belum Jatuh Tempo"
    if sel <= 0:
        return "Jatuh Tempo"
    if sel <= tenggang:
        return "Masa Tenggang"
    return "Belum Jatuh Tempo"


def daftar_faktur(cari="", jenis="", st_servis="", dari="", sampai=""):
    sql = """SELECT f.*,
        COALESCE(NULLIF(f.tgl_masuk,''), f.tanggal) AS tgl_efektif,
        COALESCE((SELECT SUM(i.qty*i.harga) FROM faktur_item i WHERE i.faktur_id=f.id),0) AS subtotal,
        (SELECT GROUP_CONCAT(i.nama, ', ') FROM faktur_item i WHERE i.faktur_id=f.id) AS ringkas
        FROM faktur f WHERE 1=1"""
    par = []
    if jenis:
        sql += " AND f.jenis=?"
        par.append(jenis)
    if st_servis:
        sql += " AND f.status_servis=?"
        par.append(st_servis)
    if cari:
        kw = f"%{cari}%"
        sql += (" AND (f.nama LIKE ? OR f.nomor LIKE ? OR f.deskripsi LIKE ? OR f.telp LIKE ?"
                " OR EXISTS(SELECT 1 FROM faktur_item i WHERE i.faktur_id=f.id AND i.nama LIKE ?))")
        par += [kw] * 5
    if dari:
        sql += " AND COALESCE(NULLIF(f.tgl_masuk,''), f.tanggal) >= ?"
        par.append(dari)
    if sampai:
        sql += " AND COALESCE(NULLIF(f.tgl_masuk,''), f.tanggal) <= ?"
        par.append(sampai)
    sql += " ORDER BY tgl_efektif DESC, f.id DESC"
    tg = masa_tenggang()
    hasil = []
    for r in db.q(sql, par):
        d = dict(r)
        d["total"] = r["subtotal"] - r["diskon"] + r["biaya_kirim"]
        d["sisa"] = d["total"] - r["dibayar"]
        d["st_bayar"] = status_bayar(d, d["sisa"], tg)
        hasil.append(d)
    return hasil


def hapus_faktur(fid):
    for l in db.q("SELECT path FROM faktur_lampiran WHERE faktur_id=?", (fid,)):
        try:
            os.remove(os.path.join(LAMPIRAN_DIR, l["path"]))
        except OSError:
            pass
    db.x("DELETE FROM faktur_lampiran WHERE faktur_id=?", (fid,))
    db.x("DELETE FROM faktur_item WHERE faktur_id=?", (fid,))
    db.x("UPDATE surat_jalan SET faktur_id=NULL WHERE faktur_id=?", (fid,))
    db.x("DELETE FROM faktur WHERE id=?", (fid,))


def hapus_sj(sid):
    db.x("DELETE FROM sj_item WHERE sj_id=?", (sid,))
    db.x("DELETE FROM surat_jalan WHERE id=?", (sid,))


def buat_sj_dari_faktur(fid):
    """Salin data faktur ke Surat Jalan baru (hasilnya masih bisa diedit)."""
    f = db.one("SELECT * FROM faktur WHERE id=?", (fid,))
    items = db.q("SELECT * FROM faktur_item WHERE faktur_id=? ORDER BY id", (fid,))
    sub = sum(i["qty"] * i["harga"] for i in items)
    sisa = sub - f["diskon"] + f["biaya_kirim"] - f["dibayar"]
    u = ambil_usaha()
    pihak = dict(nama=f["nama"], telp=f["telp"], alamat=f["alamat_kirim"])
    usaha = dict(nama=u["nama"], telp=u["telp"], alamat=u["alamat"])
    penerima, pengirim = (pihak, usaha) if f["jenis"] == "JUAL" else (usaha, pihak)
    metode = f["metode_bayar"] if f["metode_bayar"] in METODE_SJ else "Manual"
    cod = max(sisa, 0) if metode == "COD" else 0
    sid = db.x(
        "INSERT INTO surat_jalan(nomor,tanggal,faktur_id,penerima_nama,penerima_telp,"
        "penerima_alamat,pengirim_nama,pengirim_telp,pengirim_alamat,kurir,resi,"
        "metode_bayar,nilai_cod,berat,catatan) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
        (nomor_baru("SJ", "surat_jalan"), hari_ini(), fid,
         penerima["nama"], penerima["telp"], penerima["alamat"],
         pengirim["nama"], pengirim["telp"], pengirim["alamat"],
         f["kurir"], "", metode, cod, "", f["catatan"]))
    for i in items:
        db.x("INSERT INTO sj_item(sj_id,nama,qty,keterangan) VALUES(?,?,?,?)",
             (sid, i["nama"], i["qty"], ""))
    return sid


def dok_faktur(fid):
    f = db.one("SELECT * FROM faktur WHERE id=?", (fid,))
    items = db.q("SELECT * FROM faktur_item WHERE faktur_id=? ORDER BY id", (fid,))
    sub = sum(i["qty"] * i["harga"] for i in items)
    total = sub - f["diskon"] + f["biaya_kirim"]
    u = ambil_usaha()
    pihak = dict(nama=f["nama"], telp=f["telp"], alamat=f["alamat_kirim"])
    usaha = dict(nama=u["nama"], telp=u["telp"], alamat=u["alamat"])
    jual = f["jenis"] == "JUAL"
    tagih = ""
    if jual and f["alamat_tagih"] and f["alamat_tagih"] != f["alamat_kirim"]:
        tagih = f["alamat_tagih"]
    return dict(
        jenis=f["jenis"], judul="FAKTUR PENJUALAN" if jual else "FAKTUR PEMBELIAN",
        nomor=f["nomor"], tanggal=f["tanggal"], jatuh_tempo=f["jatuh_tempo"],
        penerima=pihak if jual else usaha, pengirim=usaha if jual else pihak,
        tagih=tagih, kurir=f["kurir"], metode=f["metode_bayar"],
        items=[(i["nama"], i["qty"], i["harga"]) for i in items],
        subtotal=sub, diskon=f["diskon"], biaya_kirim=f["biaya_kirim"], total=total,
        dibayar=f["dibayar"], catatan=f["catatan"], deskripsi=f["deskripsi"],
        tgl_masuk=f["tgl_masuk"], status_servis=f["status_servis"], usaha=u,
        footer=db.get_set("catatan_faktur"))


def dok_sj(sid):
    s = db.one("SELECT * FROM surat_jalan WHERE id=?", (sid,))
    items = db.q("SELECT * FROM sj_item WHERE sj_id=? ORDER BY id", (sid,))
    ref = ""
    if s["faktur_id"]:
        r = db.one("SELECT nomor FROM faktur WHERE id=?", (s["faktur_id"],))
        ref = r["nomor"] if r else ""
    return dict(
        nomor=s["nomor"], tanggal=s["tanggal"], ref=ref, usaha=ambil_usaha(),
        penerima=dict(nama=s["penerima_nama"], telp=s["penerima_telp"],
                      alamat=s["penerima_alamat"]),
        pengirim=dict(nama=s["pengirim_nama"], telp=s["pengirim_telp"],
                      alamat=s["pengirim_alamat"]),
        kurir=s["kurir"], resi=s["resi"], metode=s["metode_bayar"],
        nilai_cod=s["nilai_cod"], berat=s["berat"], catatan=s["catatan"],
        items=[(i["nama"], i["qty"], i["keterangan"]) for i in items])


# ----------------------------------------------------------------------------
# RENDER DOKUMEN (Pillow)  ->  satu tampilan untuk PDF, PNG, JPG, BMP
# ----------------------------------------------------------------------------
_FONT_REG = ["arial.ttf", "Arial.ttf", "segoeui.ttf", "DejaVuSans.ttf",
             "LiberationSans-Regular.ttf", "/Library/Fonts/Arial.ttf",
             "/System/Library/Fonts/Supplemental/Arial.ttf"]
_FONT_BOLD = ["arialbd.ttf", "Arial Bold.ttf", "segoeuib.ttf", "DejaVuSans-Bold.ttf",
              "LiberationSans-Bold.ttf", "/Library/Fonts/Arial Bold.ttf",
              "/System/Library/Fonts/Supplemental/Arial Bold.ttf"]
_font_cache = {}


def ambil_font(pt, bold, dpi):
    px = max(6, int(round(pt / 72 * dpi)))
    key = (px, bold)
    if key in _font_cache:
        return _font_cache[key]
    f = None
    for nama in (_FONT_BOLD if bold else _FONT_REG):
        try:
            f = ImageFont.truetype(nama, px)
            break
        except OSError:
            continue
    if f is None:
        try:
            f = ImageFont.load_default(size=px)
        except TypeError:
            f = ImageFont.load_default()
    _font_cache[key] = f
    return f


def lh(pt):
    """Tinggi baris (mm) untuk ukuran huruf pt."""
    return pt * 0.3528 * 1.22


class Kertas:
    def __init__(self, w_mm, h_mm, dpi=200):
        if Image is None:
            raise ImportError("Pillow belum terpasang")
        self.w, self.h, self.dpi = w_mm, h_mm, dpi
        self.halaman = []
        self.baru()

    def px(self, mm):
        return int(round(mm / 25.4 * self.dpi))

    def baru(self):
        self.img = Image.new("RGB", (self.px(self.w), self.px(self.h)), "white")
        self.d = ImageDraw.Draw(self.img)
        self.halaman.append(self.img)

    def font(self, pt, bold=False):
        return ambil_font(pt, bold, self.dpi)

    def lebar(self, s, pt, bold=False):
        return self.font(pt, bold).getlength(str(s)) / self.dpi * 25.4

    def lh(self, pt):
        return lh(pt)

    def teks(self, x, y, s, pt=9, bold=False, rata="kiri", warna="black"):
        f = self.font(pt, bold)
        anc = {"kiri": "la", "kanan": "ra", "tengah": "ma"}[rata]
        pos = (self.px(x), self.px(y))
        try:
            self.d.text(pos, str(s), font=f, fill=warna, anchor=anc)
        except ValueError:  # font bitmap tidak mendukung anchor
            w = self.d.textlength(str(s), font=f)
            off = {"la": 0, "ra": -w, "ma": -w / 2}[anc]
            self.d.text((pos[0] + off, pos[1]), str(s), font=f, fill=warna)

    def bungkus(self, s, lebar_mm, pt, bold=False):
        f = self.font(pt, bold)
        maxpx = self.px(lebar_mm)
        out = []
        for para in str(s).split("\n"):
            baris = ""
            for kata in para.split():
                coba = kata if not baris else baris + " " + kata
                if f.getlength(coba) <= maxpx:
                    baris = coba
                    continue
                if baris:
                    out.append(baris)
                while f.getlength(kata) > maxpx and len(kata) > 1:
                    i = len(kata)
                    while i > 1 and f.getlength(kata[:i]) > maxpx:
                        i -= 1
                    out.append(kata[:i])
                    kata = kata[i:]
                baris = kata
            out.append(baris)
        return out

    def paragraf(self, x, y, lebar, s, pt=9, bold=False, warna="black", maks=None):
        baris = self.bungkus(s, lebar, pt, bold)
        if maks and len(baris) > maks:
            baris = baris[:maks]
            baris[-1] = baris[-1].rstrip(". ") + "..."
        for b in baris:
            self.teks(x, y, b, pt, bold, "kiri", warna)
            y += lh(pt)
        return y

    def garis(self, x1, y1, x2, y2, tebal=0.25, warna="black"):
        self.d.line([(self.px(x1), self.px(y1)), (self.px(x2), self.px(y2))],
                    fill=warna, width=max(1, self.px(tebal)))

    def kotak(self, x, y, w, h, tebal=0.3, isi=None, warna="black"):
        self.d.rectangle([self.px(x), self.px(y), self.px(x + w), self.px(y + h)],
                         outline=warna, fill=isi, width=max(1, self.px(tebal)))

    def gambar(self, path, x, y, w, h, rata="kiri"):
        """Tempel gambar (logo) dalam kotak w x h mm. Return (lebar, tinggi) mm."""
        try:
            im = Image.open(path).convert("RGBA")
        except Exception:
            return 0, 0
        im.thumbnail((self.px(w), self.px(h)), Image.Resampling.LANCZOS)
        wmm = im.width / self.dpi * 25.4
        hmm = im.height / self.dpi * 25.4
        xx = x if rata == "kiri" else (x + w - wmm if rata == "kanan" else x + (w - wmm) / 2)
        self.img.paste(im, (self.px(xx), self.px(y)), im)
        return wmm, hmm


def tabel(k, x, y, lebar_total, kolom, baris, bawah, ulang, pt=9):
    """kolom: [(judul, lebar_mm|None, rata)]. ulang(k) -> y awal di halaman baru."""
    tetap = sum(c[1] for c in kolom if c[1])
    lebar = [c[1] if c[1] else lebar_total - tetap for c in kolom]
    pad = 1.6

    def kepala(yy):
        k.kotak(x, yy, lebar_total, 6.6, 0.3, "#e6e6e6")
        cx = x
        for c, w in zip(kolom, lebar):
            tx = {"kiri": cx + pad, "kanan": cx + w - pad, "tengah": cx + w / 2}[c[2]]
            k.teks(tx, yy + 1.5, c[0], pt, True, c[2])
            cx += w
        return yy + 6.6

    y = kepala(y)
    tl = lh(pt)
    for row in baris:
        sel = [k.bungkus(str(v), w - 2 * pad, pt) for v, w in zip(row, lebar)]
        n = max(len(sl) for sl in sel)
        idx = 0
        halaman_baru = False
        while idx < n:
            sisa = n - idx
            muat = int((bawah - y - 2.6) / tl)
            if muat >= sisa:
                m = sisa                      # sisa teks muat seluruhnya di halaman ini
            elif muat >= min(3, sisa):
                m = muat                      # boleh dipotong di sini, lanjut di halaman berikutnya
            elif halaman_baru:
                m = max(1, muat)              # pengaman: halaman kosong pun tidak muat
            else:
                k.baru()
                y = kepala(ulang(k))
                halaman_baru = True
                continue
            cx = x
            for ls, c, w in zip(sel, kolom, lebar):
                ty = y + 1.4
                tx = {"kiri": cx + pad, "kanan": cx + w - pad, "tengah": cx + w / 2}[c[2]]
                for ln in ls[idx:idx + m]:
                    k.teks(tx, ty, ln, pt, False, c[2])
                    ty += tl
                cx += w
            y += m * tl + 2.6
            k.garis(x, y, x + lebar_total, y, 0.15, "#b5b5b5")
            idx += m
            if idx < n:                       # masih ada sisa teks -> halaman baru
                k.baru()
                y = kepala(ulang(k))
                halaman_baru = True
    return y


def blok_pihak(k, x, y, w, judul, p, pt=9.5, nama_pt=None, maks_alamat=None):
    k.teks(x, y, judul, 7, True, warna="#666666")
    y += 3.6
    if "nama" in p:
        npt = nama_pt or pt + 1.5
        y = k.paragraf(x, y, w, p.get("nama") or "-", npt, True)
    if p.get("telp"):
        k.teks(x, y, "HP: " + p["telp"], pt, nama_pt is not None)
        y += lh(pt)
    if p.get("alamat"):
        y = k.paragraf(x, y, w, p["alamat"], pt, maks=maks_alamat)
    return y + 2.2


def kotak_label(k, x, y, w, judul, nilai, h=13.5, pt_max=13, gelap=False):
    isi_ = "black" if gelap else None
    fg = "white" if gelap else "black"
    k.kotak(x, y, w, h, 0.4, isi_)
    k.teks(x + 1.8, y + 1.1, judul, 6.5, True, warna="#dddddd" if gelap else "#666666")
    nilai = str(nilai) if nilai else "-"
    pt = pt_max
    while pt > 6.5 and k.lebar(nilai, pt, True) > w - 3.6:
        pt -= 0.5
    ty = y + 3.8 + (h - 3.8 - lh(pt)) / 2
    k.teks(x + w / 2, ty, nilai, pt, True, "tengah", fg)
    return y + h + 2.2


def kolom_kanan(k, x, y, w, d, logo_h=14, h_kotak=13.5, pt=12):
    u = d["usaha"]
    if u["logo"]:
        lw, lh_ = k.gambar(u["logo"], x, y, w, logo_h)
        if lw:
            y += lh_ + 2.5
    y = kotak_label(k, x, y, w, "DIKIRIM MELALUI", d["kurir"], h_kotak, pt)
    y = kotak_label(k, x, y, w, "PEMBAYARAN", str(d["metode"]).upper(), h_kotak, pt)
    if d.get("resi"):
        y = kotak_label(k, x, y, w, "NO. RESI", d["resi"], h_kotak - 1.5, pt - 2)
    if str(d["metode"]).upper() == "COD" and d.get("nilai_cod"):
        y = kotak_label(k, x, y, w, "TAGIH (COD)", rp(d["nilai_cod"]), h_kotak, pt - 1,
                        gelap=True)
    return y


# ---- Faktur (A4) -----------------------------------------------------------
def render_faktur(d, pw=210, ph=297):
    """pw x ph dalam mm: A4 = 210 x 297, F4/Folio = 215 x 330."""
    k = Kertas(pw, ph, 200)
    M = 12
    R = pw - M
    W = pw - 2 * M
    u = d["usaha"]

    def kepala_lanjut(kk):
        kk.teks(M, M, f"{d['judul']}  {d['nomor']}  (lanjutan)", 10, True)
        return M + 9

    # header usaha + judul
    y = M
    x0 = M
    bawah_logo = y
    if u["logo"]:
        lw, lh_ = k.gambar(u["logo"], M, y, 34, 22)
        if lw:
            x0 = M + lw + 4
            bawah_logo = y + lh_
    lebar_nama = R - k.lebar(d["judul"], 16, True) - 5 - x0
    yy = k.paragraf(x0, y, lebar_nama, u["nama"], 13, True)
    yy = k.paragraf(x0, yy + 0.8, lebar_nama, u["alamat"], 8.5)
    if u["telp"]:
        k.teks(x0, yy, "Telp/HP: " + u["telp"], 8.5)
        yy += lh(8.5)
    k.teks(R, y, d["judul"], 16, True, "kanan")
    k.teks(R, y + 8, "No: " + d["nomor"], 10, True, "kanan")
    k.teks(R, y + 13.5, "Tanggal: " + tampil_tgl(d["tanggal"]), 9, False, "kanan")
    if d["jatuh_tempo"]:
        k.teks(R, y + 18.3, "Jatuh tempo: " + tampil_tgl(d["jatuh_tempo"]), 9, False, "kanan")
    yb = max(yy, bawah_logo, y + 23) + 2
    k.garis(M, yb, R, yb, 0.5)
    y = yb + 4

    # blok kiri: penerima / pengirim ; kanan: kotak label
    kw_ = 118
    yk = blok_pihak(k, M, y, kw_, "PENERIMA", d["penerima"], 9.5)
    if d["tagih"]:
        yk = blok_pihak(k, M, yk, kw_, "ALAMAT PENAGIHAN", dict(alamat=d["tagih"]), 9)
    yk = blok_pihak(k, M, yk, kw_, "PENGIRIM", d["pengirim"], 9.5)
    xk = M + kw_ + 6
    yr = kotak_label(k, xk, y, R - xk, "DIKIRIM MELALUI", d["kurir"], 14, 13)
    yr = kotak_label(k, xk, yr, R - xk, "PEMBAYARAN", str(d["metode"]).upper(), 14, 13)
    y = max(yk, yr) + 1

    if d["jenis"] == "JUAL" and (d["deskripsi"] or d["tgl_masuk"]):
        k.teks(M, y, "Barang diservis:", 9, True)
        y = k.paragraf(M + 30, y, W - 30, d["deskripsi"] or "-", 9)
        info = []
        if d["tgl_masuk"]:
            info.append("Tgl masuk servis: " + tampil_tgl(d["tgl_masuk"]))
        info.append("Status servis: " + d["status_servis"])
        k.teks(M, y, "     ".join(info), 9)
        y += lh(9) + 2.5

    kolom = [("No", 10, "tengah"), ("Deskripsi", None, "kiri"), ("Qty", 18, "kanan"),
             ("Harga", 32, "kanan"), ("Jumlah", 34, "kanan")]
    baris = [[str(i + 1), n, f"{q:g}", rp(h), rp(q * h)]
             for i, (n, q, h) in enumerate(d["items"])]
    y = tabel(k, M, y, W, kolom, baris, ph - M - 8, kepala_lanjut)

    if y > ph - M - 64:
        k.baru()
        y = kepala_lanjut(k)
    y += 4
    y0 = y
    xl = 120
    pasang = [("Subtotal", rp(d["subtotal"]))]
    if d["diskon"]:
        pasang.append(("Diskon", "- " + rp(d["diskon"])))
    if d["biaya_kirim"]:
        pasang.append(("Biaya kirim", rp(d["biaya_kirim"])))
    for lab, val in pasang:
        k.teks(xl, y, lab, 9.5)
        k.teks(R, y, val, 9.5, False, "kanan")
        y += 5.3
    k.garis(xl, y, R, y, 0.3)
    y += 1.8
    k.teks(xl, y, "TOTAL", 11.5, True)
    k.teks(R, y, rp(d["total"]), 11.5, True, "kanan")
    y += 7
    k.teks(xl, y, "Dibayar", 9.5)
    k.teks(R, y, rp(d["dibayar"]), 9.5, False, "kanan")
    y += 5.5
    sisa = max(d["total"] - d["dibayar"], 0)
    k.teks(xl, y, "SISA TAGIHAN", 10, True)
    k.teks(R, y, rp(sisa), 10, True, "kanan")
    y += 7

    # kiri bawah: catatan, rekening, stempel lunas
    yc = y0
    if d["total"] > 0 and sisa <= 0:
        k.kotak(M, yc, 34, 12, 0.9, None, "#1e8449")
        k.teks(M + 17, yc + 1.8, "LUNAS", 17, True, "tengah", "#1e8449")
        yc += 16
    if d["catatan"]:
        k.teks(M, yc, "Catatan:", 8.5, True)
        yc = k.paragraf(M, yc + lh(8.5), 100, d["catatan"], 8.5)
        yc += 1.5
    if d["footer"]:
        yc = k.paragraf(M, yc, 100, d["footer"], 8.5, False, "#333333")

    ys = max(y, yc) + 6
    if ys > ph - M - 30:
        k.baru()
        ys = M + 4
    k.teks(M + 22, ys, "Penerima,", 9, False, "tengah")
    k.teks(R - 28, ys, "Hormat kami," if d["jenis"] == "JUAL" else "Pemasok,", 9,
           False, "tengah")
    k.garis(M + 2, ys + 22, M + 42, ys + 22, 0.3)
    k.garis(R - 48, ys + 22, R - 8, ys + 22, 0.3)
    return k


# ---- Surat Jalan (A5 landscape) --------------------------------------------
def render_sj(d):
    k = Kertas(210, 148, 200)
    M = 8
    R = 210 - M
    W = 210 - 2 * M

    def kepala_lanjut(kk):
        kk.teks(M, M, f"SURAT JALAN  {d['nomor']}  (lanjutan)", 10, True)
        return M + 9

    k.teks(M, M, "SURAT JALAN", 16, True)
    k.teks(M, M + 8, d["usaha"]["nama"], 9)
    k.teks(R, M, "No: " + d["nomor"], 10, True, "kanan")
    k.teks(R, M + 5.5, "Tanggal: " + tampil_tgl(d["tanggal"]), 9, False, "kanan")
    if d["ref"]:
        k.teks(R, M + 10.5, "Ref. faktur: " + d["ref"], 8.5, False, "kanan")
    yb = M + 15
    k.garis(M, yb, R, yb, 0.5)
    y = yb + 3.5

    kw_ = 128
    yk = blok_pihak(k, M, y, kw_, "PENERIMA", d["penerima"], 9, maks_alamat=3)
    yk = blok_pihak(k, M, yk, kw_, "PENGIRIM", d["pengirim"], 8.5, maks_alamat=2)
    xk = M + kw_ + 6
    yr = kolom_kanan(k, xk, y, R - xk, d, logo_h=12, h_kotak=11.5, pt=11)
    y = max(yk, yr) + 1

    kolom = [("No", 10, "tengah"), ("Nama Barang", None, "kiri"), ("Qty", 20, "kanan"),
             ("Keterangan", 55, "kiri")]
    baris = [[str(i + 1), n, f"{q:g}", ket] for i, (n, q, ket) in enumerate(d["items"])]
    y = tabel(k, M, y, W, kolom, baris, 148 - M - 4, kepala_lanjut, pt=8.5)

    ket = []
    if d["berat"]:
        ket.append("Berat: " + d["berat"])
    if d["catatan"]:
        ket.append("Catatan: " + d["catatan"])
    y += 2
    if ket:
        y = k.paragraf(M, y, 120, "   ".join(ket), 8.5)
    ys = y + 3
    if ys > 148 - M - 24:
        k.baru()
        ys = M + 4
    k.teks(M + 25, ys, "Penerima,", 9, False, "tengah")
    k.teks(R - 30, ys, "Pengirim / Kurir,", 9, False, "tengah")
    k.garis(M + 5, ys + 16, M + 45, ys + 16, 0.3)
    k.garis(R - 50, ys + 16, R - 10, ys + 16, 0.3)
    return k


# ---- Label pengiriman (10 x 15 cm) -----------------------------------------
def render_label(d):
    k = Kertas(100, 150, 300)
    M = 4
    R = 100 - M
    k.kotak(1.5, 1.5, 97, 147, 0.5)
    k.teks(M + 1, M, d["nomor"], 8, True)
    k.teks(R - 1, M, tampil_tgl(d["tanggal"]), 8, False, "kanan")
    y = M + 5.5
    k.garis(M, y, R, y, 0.3)
    y += 2.5

    kw_ = 58
    yk = blok_pihak(k, M + 1, y, kw_ - 1, "PENERIMA", d["penerima"], 10, nama_pt=13,
                    maks_alamat=7)
    k.garis(M + 1, yk - 0.5, M + kw_ - 1, yk - 0.5, 0.2, "#999999")
    yk += 1
    yk = blok_pihak(k, M + 1, yk, kw_ - 1, "PENGIRIM", d["pengirim"], 8.5, maks_alamat=3)
    xk = M + kw_ + 2
    yr = kolom_kanan(k, xk, y, R - xk, d, logo_h=15, h_kotak=13, pt=11)

    y = max(yk, yr) + 1
    k.garis(M, y, R, y, 0.3)
    y += 2
    bawah = 150 - M - 3
    k.teks(M + 1, y, "ISI PAKET", 7, True, warna="#666666")
    y += 3.6
    tambahan = []
    if d["berat"]:
        tambahan.append("Berat: " + d["berat"])
    if d["catatan"]:
        tambahan.append("Catatan: " + d["catatan"])
    sisa_baris = int((bawah - y) / lh(8.5)) - (len(tambahan) + 1 if tambahan else 0)
    semua = []
    for n, q, _ket in d["items"]:
        semua += k.bungkus(f"{q:g}x {n}", R - M - 2, 8.5)
    kapasitas = max(1, sisa_baris)
    if len(semua) > kapasitas:
        semua = semua[:kapasitas - 1] + ["... (selengkapnya di surat jalan)"]
    for ln in semua:
        k.teks(M + 1, y, ln, 8.5)
        y += lh(8.5)
    y += 1
    for t in tambahan:
        y = k.paragraf(M + 1, y, R - M - 2, t, 8, False, "#222222", maks=2)
    return k


# ---- Nota thermal (lebar 80 / 58 mm, tinggi mengikuti isi) -------------------
def render_nota(d, w=80):
    W = w
    M = 4 if w >= 70 else 3
    R = W - M
    CX = W / 2
    sk = 1.0 if w >= 70 else 0.88      # huruf sedikit lebih kecil di kertas 58 mm
    k = Kertas(W, 3000, 203)
    u = d["usaha"]
    jual = d["jenis"] == "JUAL"
    pihak = d["penerima"] if jual else d["pengirim"]
    y = M

    def tengah(teks, pt, bold=False, warna="black"):
        nonlocal y
        pt *= sk
        for ln in k.bungkus(teks, W - 2 * M, pt, bold):
            k.teks(CX, y, ln, pt, bold, "tengah", warna)
            y += lh(pt)

    def putus():
        nonlocal y
        y += 1
        x = M
        while x < R:
            k.garis(x, y, min(x + 1.2, R), y, 0.25)
            x += 2.3
        y += 2

    def kv(label, nilai, pt=8.5, bold=False):
        nonlocal y
        pt *= sk
        k.teks(M, y, label, pt, bold)
        k.teks(R, y, nilai, pt, bold, "kanan")
        y += lh(pt)

    def baris(x, teks, pt, bold=False):
        nonlocal y
        k.teks(x, y, teks, pt * sk, bold)
        y += lh(pt * sk)

    def para(x, teks, pt, bold=False):
        nonlocal y
        y = k.paragraf(x, y, R - x, teks, pt * sk, bold)

    if u["logo"]:
        lw, lh_ = k.gambar(u["logo"], M, y, W - 2 * M, 16, rata="tengah")
        if lw:
            y += lh_ + 2
    tengah(u["nama"], 11, True)
    tengah(u["alamat"], 7.5)
    if u["telp"]:
        tengah("Telp/HP: " + u["telp"], 7.5)
    putus()
    tengah(d["judul"].replace("FAKTUR", "NOTA"), 9.5, True)
    y += 1
    kv("No", d["nomor"], 8.5, True)
    kv("Tanggal", tampil_tgl(d["tanggal"]))
    baris(M, "Pelanggan" if jual else "Pemasok", 8.5)
    para(M + 2, pihak.get("nama") or "-", 9, True)
    if pihak.get("telp"):
        baris(M + 2, "HP: " + pihak["telp"], 8.5)
    if d["deskripsi"]:
        y += 1
        baris(M, "Barang diservis:", 8.5)
        para(M + 2, d["deskripsi"], 8.5, True)
    if d["tgl_masuk"]:
        kv("Tgl masuk", tampil_tgl(d["tgl_masuk"]))
    putus()

    for nama, q, h in d["items"]:
        para(M, nama, 8.5)
        kv(f"  {q:g} x {rp(h)}", rp(q * h))
        y += 0.8
    putus()

    kv("Subtotal", rp(d["subtotal"]))
    if d["diskon"]:
        kv("Diskon", "- " + rp(d["diskon"]))
    if d["biaya_kirim"]:
        kv("Biaya kirim", rp(d["biaya_kirim"]))
    y += 0.8
    kv("TOTAL", rp(d["total"]), 11, True)
    kv("Dibayar", rp(d["dibayar"]), 9)
    sisa = max(d["total"] - d["dibayar"], 0)
    if d["total"] > 0 and sisa <= 0:
        y += 1.5
        tengah("*** LUNAS ***", 11, True)
    else:
        kv("SISA", rp(sisa), 10, True)
    putus()
    kv("Pembayaran", str(d["metode"]).upper(), 8)
    if d["kurir"]:
        kv("Dikirim via", d["kurir"], 8)
    if d["jatuh_tempo"] and sisa > 0:
        kv("Jatuh tempo", tampil_tgl(d["jatuh_tempo"]), 8)
    if d["catatan"]:
        y += 1
        para(M, "Catatan: " + d["catatan"], 7.5)
    y += 2
    if d["footer"]:
        tengah(d["footer"], 7.5)
        y += 1
    tengah("Terima kasih", 9, True)
    tengah("Simpan nota ini sebagai bukti.", 7)
    # potong kertas sesuai tinggi isi
    potong = k.img.crop((0, 0, k.img.width, min(k.img.height, k.px(y + M))))
    k.halaman[0] = k.img = potong
    return k


def simpan_dokumen(k, path):
    """Simpan ke PDF / PNG / JPG / BMP sesuai ekstensi. Return daftar file."""
    ext = os.path.splitext(path)[1].lower()
    if ext not in (".pdf", ".png", ".jpg", ".jpeg", ".bmp"):
        path += ".pdf"
        ext = ".pdf"
    hal = [h.convert("RGB") for h in k.halaman]
    if ext == ".pdf":
        hal[0].save(path, "PDF", resolution=float(k.dpi), save_all=True,
                    append_images=hal[1:])
        return [path]
    fmt = {".png": "PNG", ".jpg": "JPEG", ".jpeg": "JPEG", ".bmp": "BMP"}[ext]
    base, e = os.path.splitext(path)
    hasil = []
    for i, h in enumerate(hal, 1):
        p = path if len(hal) == 1 else f"{base}_{i}{e}"
        kw = dict(dpi=(k.dpi, k.dpi))
        if fmt == "JPEG":
            kw["quality"] = 92
        h.save(p, fmt, **kw)
        hasil.append(p)
    return hasil


# ----------------------------------------------------------------------------
# KOMPONEN UI UMUM
# ----------------------------------------------------------------------------
def F(key, label, kind="entry", opt=None):
    return (key, label, kind, opt)


def muncul(win):
    win.after(120, lambda: (win.lift(), win.focus_force()))


class FormDialog(ctk.CTkToplevel):
    """Dialog form generik. on_save(values) -> False agar dialog tetap terbuka."""

    def __init__(self, master, judul, fields, on_save, values=None, tombol_simpan="Simpan",
                 lebar=330):
        super().__init__(master)
        self.title(judul)
        self.on_save = on_save
        self.widgets = {}
        values = values or {}
        self.transient(master.winfo_toplevel())
        self.resizable(False, False)
        for i, (key, label, kind, opt) in enumerate(fields):
            ctk.CTkLabel(self, text=label, anchor="w").grid(
                row=i, column=0, padx=(16, 8), pady=5, sticky="nw")
            if kind == "combo":
                w = ctk.CTkComboBox(self, values=opt, width=lebar)
                w.set(str(values.get(key, opt[0] if opt else "")))
            elif kind == "text":
                w = ctk.CTkTextbox(self, width=lebar, height=opt if isinstance(opt, int) else 72,
                                   border_width=1, wrap="word")
                w.insert("1.0", str(values.get(key, "")))
            else:
                w = ctk.CTkEntry(self, width=lebar)
                w.insert(0, str(values.get(key, "")))
            w.grid(row=i, column=1, padx=(0, 16), pady=5, sticky="w")
            self.widgets[key] = w
        bar = ctk.CTkFrame(self, fg_color="transparent")
        bar.grid(row=len(fields), column=0, columnspan=2, pady=14)
        ctk.CTkButton(bar, text=tombol_simpan, width=110, command=self._simpan).pack(
            side="left", padx=6)
        ctk.CTkButton(bar, text="Batal", width=90, fg_color="gray50",
                      hover_color="gray40", command=self.destroy).pack(side="left", padx=6)
        self.after(150, self._grab)

    def _grab(self):
        try:
            self.grab_set()
            self.focus_force()
        except tk.TclError:
            pass

    def values(self):
        return {k: ambil(w) for k, w in self.widgets.items()}

    def _simpan(self):
        if self.on_save(self.values()) is not False:
            self.destroy()


def buat_tabel(parent, kolom, tinggi=None):
    """kolom: [(key, judul, lebar, anchor)]. Return (frame, treeview)."""
    frame = ctk.CTkFrame(parent, fg_color="transparent")
    tv = ttk.Treeview(frame, columns=[c[0] for c in kolom], show="headings",
                      selectmode="browse")
    if tinggi:
        tv.configure(height=tinggi)
    for key, judul, lebar, anchor in kolom:
        tv.heading(key, text=judul)
        tv.column(key, width=lebar, anchor=anchor, stretch=True)
    sb = ttk.Scrollbar(frame, orient="vertical", command=tv.yview)
    tv.configure(yscrollcommand=sb.set)
    tv.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")
    tv.tag_configure("jt", background="#fde2e2")
    tv.tag_configure("tg", background="#fff1cc")
    tv.tag_configure("lunas", background="#e3f4e6")
    tv.tag_configure("batal", foreground="#999999")
    return frame, tv


def terpilih(tv, pesan=True):
    sel = tv.selection()
    if not sel:
        if pesan:
            messagebox.showinfo("Pilih data", "Pilih satu baris data terlebih dahulu.")
        return None
    return int(sel[0])


def kosongkan(tv):
    for i in tv.get_children():
        tv.delete(i)


def tombol(parent, teks, cmd, warna=None, lebar=120):
    kw = {}
    if warna == "merah":
        kw = dict(fg_color="#c0392b", hover_color="#a93226")
    elif warna == "abu":
        kw = dict(fg_color="gray50", hover_color="gray40")
    elif warna == "hijau":
        kw = dict(fg_color="#27ae60", hover_color="#1e8449")
    return ctk.CTkButton(parent, text=teks, command=cmd, width=lebar, **kw)


# ----------------------------------------------------------------------------
# PENCETAKAN: tata letak, printer Windows, print ke file PDF
# ----------------------------------------------------------------------------
KERTAS_PRESET = {
    "A4 (210 x 297 mm)": (210, 297, 9),
    "A5 (148 x 210 mm)": (148, 210, 11),
    "F4 / Folio (216 x 330 mm)": (216, 330, 14),
    "Letter (216 x 279 mm)": (216, 279, 1),
}
KERTAS_CUSTOM = "Custom (ukuran manual)"
PENSKALAAN = ["Ukuran asli (100%)", "Pas ke halaman"]
PUTAR_MAP = {"Otomatis": "auto", "Tidak diputar": "tidak", "Putar 90°": "90"}
RATA_MAP = {"Kiri atas": "ka", "Tengah atas": "ta", "Tengah": "t"}


def desimal(s, default=0.0):
    """Angka desimal untuk ukuran mm ('2,5' atau '2.5')."""
    try:
        return float(str(s).strip().replace(",", "."))
    except ValueError:
        return default


def fmt_mm(v):
    v = round(float(v), 1)
    return str(int(v)) if v == int(v) else str(v)


def atur_ukuran(win, w, h):
    """Atur ukuran jendela (satuan CTk) dan batasi agar tidak melebihi layar,
    dengan memperhitungkan skala tampilan Windows (100% / 125% / 150%)."""
    try:
        sc = win._get_window_scaling()
    except Exception:
        sc = 1.0
    sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
    w = max(300, min(int(w), int((sw - 30) / sc)))
    h = max(250, min(int(h), int((sh - 90) / sc)))
    x = max(0, int((sw - w * sc) / 2))
    y = max(0, int((sh - h * sc) / 2 - 25))
    win.geometry(f"{w}x{h}+{x}+{y}")


def kertas_default(dw, dh):
    for nama, (w, h, _c) in KERTAS_PRESET.items():
        for a, b in ((w, h), (h, w)):
            if abs(dw - a) <= 2 and abs(dh - b) <= 2:
                return nama
    return KERTAS_CUSTOM


def tata_letak(dw, dh, pw, ph, mode="asli", skala=100.0, rata="ka", gx=0.0, gy=0.0,
               putar="auto"):
    """Hitung posisi dokumen (mm) di atas kertas. Return dict(x, y, w, h, rot)."""
    def pas(a, b):
        return min(pw / a, ph / b)

    if putar == "90":
        rot = True
    elif putar == "tidak":
        rot = False
    elif mode == "pas":
        rot = pas(dh, dw) > pas(dw, dh) * 1.001
    else:
        rot = (dw > pw + 0.5 or dh > ph + 0.5) and (dh <= pw + 0.5 and dw <= ph + 0.5)
    a, b = (dh, dw) if rot else (dw, dh)
    f = pas(a, b) if mode == "pas" else 1.0
    f *= max(1.0, skala) / 100.0
    w, h = a * f, b * f
    x = 0.0 if rata == "ka" else (pw - w) / 2
    y = (ph - h) / 2 if rata == "t" else 0.0
    return dict(x=x + gx, y=y + gy, w=w, h=h, rot=rot)


def komposisi(img, pw, ph, t, dpi, bingkai=False):
    """Letakkan gambar dokumen di atas kanvas kertas pw x ph (mm) sesuai tata letak t."""
    kw, kh = max(1, round(pw / 25.4 * dpi)), max(1, round(ph / 25.4 * dpi))
    kanvas = Image.new("RGB", (kw, kh), "white")
    src = img.convert("RGB")
    if t["rot"]:
        src = src.rotate(90, expand=True)
    tw, th = max(1, round(t["w"] / 25.4 * dpi)), max(1, round(t["h"] / 25.4 * dpi))
    mutu = Image.Resampling.LANCZOS if dpi >= 120 else Image.Resampling.BILINEAR
    src = src.resize((tw, th), mutu)
    px_, py_ = round(t["x"] / 25.4 * dpi), round(t["y"] / 25.4 * dpi)
    kanvas.paste(src, (px_, py_))
    if bingkai:
        d = ImageDraw.Draw(kanvas)
        d.rectangle([px_, py_, px_ + tw - 1, py_ + th - 1], outline="#c9c9c9")
        d.rectangle([0, 0, kw - 1, kh - 1], outline="#555555")
    return kanvas


def _win32():
    """Modul pywin32 (hanya Windows). None bila belum terpasang."""
    if not sys.platform.startswith("win"):
        return None
    try:
        import win32print
        import win32ui
        import win32con
        import win32gui
        return win32print, win32ui, win32con, win32gui
    except ImportError:
        return None


def daftar_printer():
    mod = _win32()
    if not mod:
        return [], ""
    win32print = mod[0]
    try:
        flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
        nama = [p[2] for p in win32print.EnumPrinters(flags)]
    except Exception:
        nama = []
    try:
        default = win32print.GetDefaultPrinter()
    except Exception:
        default = nama[0] if nama else ""
    return nama, default


def terapkan_kertas_devmode(dm, code, w_mm, h_mm, con):
    if code:
        dm.PaperSize = code
        dm.Fields |= con.DM_PAPERSIZE
    else:
        dm.PaperSize = 256  # DMPAPER_USER (ukuran custom)
        dm.PaperWidth = int(round(w_mm * 10))
        dm.PaperLength = int(round(h_mm * 10))
        dm.Fields |= con.DM_PAPERSIZE | con.DM_PAPERWIDTH | con.DM_PAPERLENGTH


def kirim_ke_printer(k, indeks, p, devmode, judul):
    """Cetak halaman dokumen ke printer Windows (GDI) sesuai tata letak p."""
    mod = _win32()
    if not mod:
        raise RuntimeError("pywin32 belum terpasang")
    win32print, win32ui, win32con, win32gui = mod
    from PIL import ImageWin

    hp = win32print.OpenPrinter(p["printer"])
    try:
        dm = devmode if devmode is not None else win32print.GetPrinter(hp, 2)["pDevMode"]
    finally:
        win32print.ClosePrinter(hp)
    if dm is None:
        raise RuntimeError("Driver printer tidak memberi pengaturan bawaan (DEVMODE).")
    terapkan_kertas_devmode(dm, p["code"], p["pw"], p["ph"], win32con)

    try:
        handle = win32gui.CreateDC("WINSPOOL", p["printer"], dm)
        hdc = win32ui.CreateDCFromHandle(handle)
    except Exception:  # cadangan: tanpa menerapkan ukuran kertas dari aplikasi
        hdc = win32ui.CreateDC()
        hdc.CreatePrinterDC(p["printer"])

    LOGX, LOGY, PHW, PHH, OFX, OFY = 88, 90, 110, 111, 112, 113
    dpx = hdc.GetDeviceCaps(LOGX) or 300
    dpy = hdc.GetDeviceCaps(LOGY) or 300
    phys_w = hdc.GetDeviceCaps(PHW)
    phys_h = hdc.GetDeviceCaps(PHH)
    offx = hdc.GetDeviceCaps(OFX)
    offy = hdc.GetDeviceCaps(OFY)
    pw = phys_w / dpx * 25.4 if phys_w else p["pw"]
    ph = phys_h / dpy * 25.4 if phys_h else p["ph"]

    try:
        hdc.StartDoc(judul)
        for _ in range(max(1, p["salinan"])):
            for i in indeks:
                im = k.halaman[i].convert("RGB")
                dw, dh = im.width / k.dpi * 25.4, im.height / k.dpi * 25.4
                t = tata_letak(dw, dh, pw, ph, p["mode"], p["skala"], p["rata"],
                               p["gx"], p["gy"], p["putar"])
                src = im.rotate(90, expand=True) if t["rot"] else im
                x0 = round(t["x"] / 25.4 * dpx) - offx
                y0 = round(t["y"] / 25.4 * dpy) - offy
                x1 = x0 + max(1, round(t["w"] / 25.4 * dpx))
                y1 = y0 + max(1, round(t["h"] / 25.4 * dpy))
                hdc.StartPage()
                ImageWin.Dib(src).draw(hdc.GetHandleOutput(), (x0, y0, x1, y1))
                hdc.EndPage()
        hdc.EndDoc()
    except Exception:
        try:
            hdc.AbortDoc()
        except Exception:
            pass
        raise
    finally:
        try:
            hdc.DeleteDC()
        except Exception:
            pass


# ----------------------------------------------------------------------------
# PRATINJAU CETAK (printer, ukuran kertas, posisi cetak)
# ----------------------------------------------------------------------------
class Pratinjau(ctk.CTkToplevel):
    def __init__(self, master, kertas, nama_dasar, profil="umum"):
        super().__init__(master)
        self.k = kertas
        self.nama = nama_aman(nama_dasar)
        self.profil = nama_aman(profil)
        self.i = 0
        self.devmode = None
        self.orient_drv = 1
        self._job = None
        self.w = {}
        self.opsi = {}
        self.w32 = _win32()
        self.printers, self.printer_default = daftar_printer()
        self.title("Pratinjau Cetak - " + nama_dasar)
        atur_ukuran(self, 1180, 800)
        self.minsize(760, 520)
        self.transient(master.winfo_toplevel())
        self.protocol("WM_DELETE_WINDOW", self.tutup)

        # tombol bawah (dipasang dulu supaya selalu terlihat)
        bawah = ctk.CTkFrame(self, fg_color="transparent")
        bawah.pack(side="bottom", fill="x", padx=10, pady=8)
        tombol(bawah, "Cetak ke Printer", self.cetak, "hijau", 150).pack(side="left", padx=3)
        tombol(bawah, "Print ke File PDF", self.print_pdf, "hijau", 150).pack(
            side="left", padx=3)
        tombol(bawah, "Simpan PDF / Gambar...", self.simpan, lebar=180).pack(
            side="left", padx=3)
        tombol(bawah, "Buka PDF", self.buka_pdf, "abu", 90).pack(side="left", padx=3)
        tombol(bawah, "Tutup", self.tutup, "abu", 80).pack(side="right", padx=3)

        main = ctk.CTkFrame(self, fg_color="transparent")
        main.pack(side="top", fill="both", expand=True, padx=10, pady=(10, 0))
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(0, weight=1)

        # ---- kiri: pratinjau kertas
        kiri = ctk.CTkFrame(main, fg_color="transparent")
        kiri.grid(row=0, column=0, sticky="nsew")
        nav = ctk.CTkFrame(kiri, fg_color="transparent")
        nav.pack(fill="x")
        tombol(nav, "◄", lambda: self.pindah(-1), "abu", 36).pack(side="left")
        self.lbl_hal = ctk.CTkLabel(nav, text="")
        self.lbl_hal.pack(side="left", padx=8)
        tombol(nav, "►", lambda: self.pindah(1), "abu", 36).pack(side="left")
        self.area = ctk.CTkFrame(kiri, fg_color="#d5d8dc", corner_radius=6)
        self.area.pack(fill="both", expand=True, pady=6)
        self.lbl = ctk.CTkLabel(self.area, text="")
        self.lbl.place(relx=0.5, rely=0.5, anchor="center")
        self.info = ctk.CTkLabel(kiri, text="", text_color="gray30", anchor="w")
        self.info.pack(fill="x")
        self.area.bind("<Configure>", lambda e: self.segarkan())

        # ---- kanan: pengaturan printer
        panel = ctk.CTkScrollableFrame(main, width=300, label_text="Pengaturan Printer")
        panel.grid(row=0, column=1, sticky="ns", padx=(10, 0))

        def judul(teks):
            ctk.CTkLabel(panel, text=teks, font=("Segoe UI", 12, "bold"), anchor="w").pack(
                fill="x", pady=(10, 2))

        def combo(key, values, lebar=270, cmd=None):
            w = ctk.CTkComboBox(panel, values=values, width=lebar, state="readonly",
                                command=cmd or (lambda v: self.segarkan()))
            w.pack(anchor="w", pady=2)
            self.w[key] = w
            self.opsi[key] = list(values)
            return w

        def pasang(label_a, key_a, label_b, key_b, lebar=80):
            fr = ctk.CTkFrame(panel, fg_color="transparent")
            fr.pack(anchor="w", pady=2)
            for lbl, key in ((label_a, key_a), (label_b, key_b)):
                if not key:
                    continue
                ctk.CTkLabel(fr, text=lbl, width=60, anchor="w").pack(side="left")
                e = ctk.CTkEntry(fr, width=lebar)
                e.pack(side="left", padx=(0, 10))
                e.bind("<KeyRelease>", lambda ev: self.segarkan())
                self.w[key] = e

        judul("PRINTER")
        nilai_printer = self.printers or ["(printer tidak terdeteksi)"]
        combo("printer", nilai_printer, 270, self.ganti_printer)
        tombol(panel, "Properti Printer... (dialog printer)", self.properti, lebar=270).pack(
            anchor="w", pady=3)
        self.lbl_driver = ctk.CTkLabel(panel, text="", text_color="gray35", anchor="w",
                                       justify="left", wraplength=270)
        self.lbl_driver.pack(fill="x")
        if not self.w32:
            self.lbl_driver.configure(
                text="Cetak langsung memerlukan Windows + pywin32.\n"
                     "Install: python -m pip install pywin32\n"
                     "Sementara gunakan 'Print ke File PDF' atau 'Buka PDF'.")

        judul("UKURAN KERTAS")
        combo("kertas", list(KERTAS_PRESET) + [KERTAS_CUSTOM], 270, self.ganti_kertas)
        pasang("Lebar mm", "lebar", "Tinggi mm", "tinggi", 70)

        judul("UKURAN & POSISI CETAK")
        combo("mode", PENSKALAAN)
        pasang("Skala %", "skala", None, None, 70)
        combo("putar", list(PUTAR_MAP))
        combo("rata", list(RATA_MAP))
        pasang("Geser X mm", "gx", "Geser Y mm", "gy", 60)
        pad = ctk.CTkFrame(panel, fg_color="transparent")
        pad.pack(anchor="w", pady=4)
        for teks, dx, dy in (("◄", -1, 0), ("►", 1, 0), ("▲", 0, -1), ("▼", 0, 1)):
            tombol(pad, teks, lambda a=dx, b=dy: self.geser(a, b), "abu", 44).pack(
                side="left", padx=3)
        ctk.CTkLabel(pad, text="  geser 1 mm", text_color="gray35").pack(side="left")

        judul("CETAK")
        pasang("Salinan", "salinan", None, None, 70)
        combo("halaman", ["Semua halaman", "Halaman ini saja"])
        tombol(panel, "Reset Pengaturan", self.reset, "abu", 270).pack(anchor="w", pady=(12, 4))

        self.muat_profil(self._default())
        self.segarkan()
        muncul(self)

    # ------------------------------------------------------------ util
    def dok_mm(self, i=None):
        im = self.k.halaman[self.i if i is None else i]
        return im.width / self.k.dpi * 25.4, im.height / self.k.dpi * 25.4

    def _tulis(self, w, teks):
        w.configure(state="normal")
        w.delete(0, "end")
        w.insert(0, str(teks))

    def _default(self):
        dw, dh = self.dok_mm(0)
        return {"printer": self.printer_default, "kertas": kertas_default(dw, dh),
                "lebar": fmt_mm(dw), "tinggi": fmt_mm(dh), "mode": PENSKALAAN[0],
                "skala": "100", "putar": "Otomatis", "rata": "Kiri atas",
                "gx": "0", "gy": "0", "salinan": "1", "halaman": "Semua halaman"}

    def muat_profil(self, data):
        try:
            tersimpan = json.loads(db.get_set("cetak_" + self.profil) or "{}")
        except ValueError:
            tersimpan = {}
        data = dict(data)
        data.update({k: v for k, v in tersimpan.items() if k in data})
        for key, val in data.items():
            w = self.w[key]
            if isinstance(w, ctk.CTkComboBox):
                if val in self.opsi[key]:
                    w.set(val)
            else:
                self._tulis(w, val)
        self._kunci_dim()

    def simpan_profil(self):
        try:
            data = {k: w.get().strip() for k, w in self.w.items()}
            db.set_set("cetak_" + self.profil, json.dumps(data))
        except Exception:
            pass

    def reset(self):
        self.devmode = None
        self.orient_drv = 1
        self.lbl_driver.configure(text="")
        d = self._default()
        for key, val in d.items():
            w = self.w[key]
            if isinstance(w, ctk.CTkComboBox):
                if val in self.opsi[key]:
                    w.set(val)
            else:
                self._tulis(w, val)
        self._kunci_dim()
        self.segarkan()

    def _kunci_dim(self):
        nama = self.w["kertas"].get()
        if nama in KERTAS_PRESET:
            w, h, _c = KERTAS_PRESET[nama]
            self._tulis(self.w["lebar"], fmt_mm(w))
            self._tulis(self.w["tinggi"], fmt_mm(h))
            self.w["lebar"].configure(state="disabled")
            self.w["tinggi"].configure(state="disabled")
        else:
            self.w["lebar"].configure(state="normal")
            self.w["tinggi"].configure(state="normal")

    def ganti_kertas(self, _v=None):
        nama = self.w["kertas"].get()
        if nama == KERTAS_CUSTOM:
            self.w["lebar"].configure(state="normal")
            self.w["tinggi"].configure(state="normal")
            if not self.w["lebar"].get().strip():
                dw, dh = self.dok_mm()
                self._tulis(self.w["lebar"], fmt_mm(dw))
                self._tulis(self.w["tinggi"], fmt_mm(dh))
        else:
            self._kunci_dim()
        self.segarkan()

    def ganti_printer(self, _v=None):
        self.devmode = None
        self.orient_drv = 1
        self.lbl_driver.configure(text="")
        self.segarkan()

    def geser(self, dx, dy):
        for key, d in (("gx", dx), ("gy", dy)):
            if d:
                self._tulis(self.w[key], fmt_mm(desimal(self.w[key].get()) + d))
        self.segarkan()

    def baca(self):
        g = lambda key: self.w[key].get().strip()
        nama = g("kertas")
        if nama in KERTAS_PRESET:
            pw, ph, code = KERTAS_PRESET[nama]
        else:
            pw = max(10.0, desimal(g("lebar"), 80))
            ph = max(10.0, desimal(g("tinggi"), 100))
            code = None
        return dict(
            printer=g("printer") if self.printers else "", nama_kertas=nama,
            pw=pw, ph=ph, code=code,
            mode="pas" if g("mode") == PENSKALAAN[1] else "asli",
            skala=desimal(g("skala"), 100) or 100,
            putar=PUTAR_MAP.get(g("putar"), "auto"), rata=RATA_MAP.get(g("rata"), "ka"),
            gx=desimal(g("gx")), gy=desimal(g("gy")),
            salinan=max(1, int(desimal(g("salinan"), 1))), halaman=g("halaman"))

    def kertas_mm(self, p):
        return (p["ph"], p["pw"]) if self.orient_drv == 2 else (p["pw"], p["ph"])

    def _indeks(self, p):
        if p["halaman"].startswith("Halaman ini"):
            return [self.i]
        return list(range(len(self.k.halaman)))

    # ------------------------------------------------------------ tampilan
    def pindah(self, n):
        self.i = max(0, min(len(self.k.halaman) - 1, self.i + n))
        self.segarkan()

    def segarkan(self, *_):
        if self._job is not None:
            try:
                self.after_cancel(self._job)
            except Exception:
                pass
        self._job = self.after(80, self.gambar_ulang)

    def gambar_ulang(self):
        self._job = None
        if not self.winfo_exists():
            return
        p = self.baca()
        pw, ph = self.kertas_mm(p)
        dw, dh = self.dok_mm()
        t = tata_letak(dw, dh, pw, ph, p["mode"], p["skala"], p["rata"], p["gx"],
                       p["gy"], p["putar"])
        try:
            sc = self._get_window_scaling()
        except Exception:
            sc = 1.0
        aw = max(120, self.area.winfo_width() - 24)
        ah = max(120, self.area.winfo_height() - 24)
        px_mm = min(aw / pw, ah / ph)          # piksel layar per mm
        im = komposisi(self.k.halaman[self.i], pw, ph, t, px_mm * 25.4, bingkai=True)
        self._img = ctk.CTkImage(light_image=im, dark_image=im,
                                 size=(im.width / sc, im.height / sc))
        self.lbl.configure(image=self._img, text="")
        n = len(self.k.halaman)
        self.lbl_hal.configure(text=f"Halaman {self.i + 1} / {n}")
        terpotong = (t["x"] < -0.2 or t["y"] < -0.2 or t["x"] + t["w"] > pw + 0.2 or
                     t["y"] + t["h"] > ph + 0.2)
        teks = (f"Kertas {fmt_mm(pw)} x {fmt_mm(ph)} mm   |   Dokumen {fmt_mm(dw)} x "
                f"{fmt_mm(dh)} mm   |   Cetak {fmt_mm(t['w'])} x {fmt_mm(t['h'])} mm"
                f"{' (diputar)' if t['rot'] else ''}   |   Posisi X {fmt_mm(t['x'])}, "
                f"Y {fmt_mm(t['y'])} mm")
        if terpotong:
            teks += "   (!) sebagian di luar kertas"
        self.info.configure(text=teks, text_color="#b03a2e" if terpotong else "gray30")

    # ------------------------------------------------------------ printer
    def properti(self):
        """Buka dialog properti printer (dialog bawaan driver) untuk mengatur kertas, dll."""
        if not self.w32 or not self.printers:
            messagebox.showinfo(
                "pywin32 diperlukan",
                "Dialog printer memerlukan Windows dan pywin32.\n"
                "Install: python -m pip install pywin32", parent=self)
            return
        win32print, _ui, con, _gui = self.w32
        nama = self.w["printer"].get().strip()
        p = self.baca()
        try:
            hp = win32print.OpenPrinter(nama)
            try:
                dm = self.devmode if self.devmode is not None else \
                    win32print.GetPrinter(hp, 2)["pDevMode"]
                if dm is None:
                    raise RuntimeError("Driver tidak menyediakan pengaturan (DEVMODE).")
                terapkan_kertas_devmode(dm, p["code"], p["pw"], p["ph"], con)
                try:
                    import ctypes
                    hwnd = ctypes.windll.user32.GetParent(self.winfo_id()) or self.winfo_id()
                except Exception:
                    hwnd = 0
                hasil = win32print.DocumentProperties(
                    hwnd, hp, nama, dm, dm,
                    con.DM_IN_BUFFER | con.DM_OUT_BUFFER | con.DM_IN_PROMPT)
            finally:
                win32print.ClosePrinter(hp)
        except Exception as e:
            messagebox.showerror("Gagal membuka dialog printer", str(e), parent=self)
            return
        if hasil == con.IDOK:
            self.devmode = dm
            self.sinkron_devmode()

    def sinkron_devmode(self):
        dm = self.devmode
        if dm is None:
            return
        self.orient_drv = int(getattr(dm, "Orientation", 1) or 1)
        code = int(getattr(dm, "PaperSize", 0) or 0)
        nama = next((n for n, (_w, _h, c) in KERTAS_PRESET.items() if c == code), None)
        if nama:
            self.w["kertas"].set(nama)
            self._kunci_dim()
        else:
            lebar = int(getattr(dm, "PaperWidth", 0) or 0)
            tinggi = int(getattr(dm, "PaperLength", 0) or 0)
            if lebar and tinggi:
                self.w["kertas"].set(KERTAS_CUSTOM)
                self._tulis(self.w["lebar"], fmt_mm(lebar / 10))
                self._tulis(self.w["tinggi"], fmt_mm(tinggi / 10))
                self._kunci_dim()
        self.lbl_driver.configure(
            text=f"Dari driver: kertas {self.w['kertas'].get()}, "
                 f"{'Lanskap' if self.orient_drv == 2 else 'Potret'}")
        self.segarkan()

    def cetak(self):
        if not self.w32 or not self.printers:
            messagebox.showinfo(
                "pywin32 diperlukan",
                "Cetak langsung ke printer memerlukan Windows dan pywin32.\n\n"
                "Install di Command Prompt:\n    python -m pip install pywin32\n\n"
                "Sementara, gunakan 'Print ke File PDF' atau 'Buka PDF'.", parent=self)
            return
        p = self.baca()
        self.simpan_profil()
        try:
            kirim_ke_printer(self.k, self._indeks(p), p, self.devmode, self.nama)
        except Exception as e:
            messagebox.showerror(
                "Gagal mencetak",
                f"{e}\n\nPeriksa: printer menyala & terhubung, tidak dalam mode offline, "
                "dan ukuran kertas yang dipilih didukung printer.", parent=self)
            return
        messagebox.showinfo("Cetak", f"Dokumen dikirim ke printer:\n{p['printer']}",
                            parent=self)

    # ------------------------------------------------------------ file
    def print_pdf(self):
        """'Print' ke file PDF dengan ukuran kertas & posisi sesuai pengaturan di panel."""
        p = self.baca()
        pw, ph = self.kertas_mm(p)
        path = filedialog.asksaveasfilename(
            parent=self, defaultextension=".pdf", initialfile=self.nama + "_cetak",
            filetypes=[("PDF", "*.pdf")])
        if not path:
            return
        if not path.lower().endswith(".pdf"):
            path += ".pdf"
        self.simpan_profil()
        try:
            hal = []
            for i in self._indeks(p):
                dw, dh = self.dok_mm(i)
                t = tata_letak(dw, dh, pw, ph, p["mode"], p["skala"], p["rata"],
                               p["gx"], p["gy"], p["putar"])
                hal.append(komposisi(self.k.halaman[i], pw, ph, t, self.k.dpi))
            hal[0].save(path, "PDF", resolution=float(self.k.dpi), save_all=True,
                        append_images=hal[1:])
        except Exception as e:
            messagebox.showerror("Gagal membuat PDF", str(e), parent=self)
            return
        messagebox.showinfo("Tersimpan", "PDF tersimpan:\n" + path, parent=self)

    def simpan(self):
        path = filedialog.asksaveasfilename(
            parent=self, defaultextension=".pdf", initialfile=self.nama,
            filetypes=[("PDF", "*.pdf"), ("PNG", "*.png"), ("JPG", "*.jpg"),
                       ("Bitmap (BMP)", "*.bmp")])
        if not path:
            return
        try:
            hasil = simpan_dokumen(self.k, path)
        except Exception as e:
            messagebox.showerror("Gagal menyimpan", str(e), parent=self)
            return
        messagebox.showinfo("Tersimpan", "File tersimpan:\n" + "\n".join(hasil), parent=self)

    def buka_pdf(self):
        os.makedirs(CETAK_DIR, exist_ok=True)
        path = os.path.join(CETAK_DIR, self.nama + ".pdf")
        try:
            simpan_dokumen(self.k, path)
        except Exception as e:
            messagebox.showerror("Gagal membuat PDF", str(e), parent=self)
            return
        buka_file(path)

    def tutup(self):
        if self._job is not None:
            try:
                self.after_cancel(self._job)
            except Exception:
                pass
            self._job = None
        self.simpan_profil()
        self.destroy()


def tampilkan_dok(master, fungsi, nama):
    try:
        k = fungsi()
    except ImportError:
        messagebox.showerror("Pillow belum terpasang",
                             "Jalankan di Command Prompt:\npython -m pip install pillow")
        return
    except Exception as e:
        messagebox.showerror("Gagal membuat dokumen", str(e))
        return
    Pratinjau(master, k, nama)


class DialogEkspor(ctk.CTkToplevel):
    """Pilih ukuran/bentuk kertas, lalu Pratinjau/Cetak atau Simpan sebagai PDF/PNG/JPG/BMP.
    pilihan: [(label, akhiran_nama_file, fungsi_render)]"""

    def __init__(self, master, judul, pilihan, nama_dasar, awal=0):
        super().__init__(master)
        self.pilihan = pilihan
        self.nama_dasar = nama_dasar
        self.title(judul)
        self.transient(master.winfo_toplevel())
        self.resizable(False, False)
        ctk.CTkLabel(self, text=judul, font=("Segoe UI", 14, "bold")).pack(
            padx=24, pady=(18, 4))
        ctk.CTkLabel(self, text="Pilih ukuran / bentuk kertas:", anchor="w").pack(
            fill="x", padx=24, pady=(8, 2))
        self.combo = ctk.CTkComboBox(self, values=[p[0] for p in pilihan], width=390,
                                     state="readonly")
        self.combo.set(pilihan[awal][0])
        self.combo.pack(padx=24)
        ctk.CTkLabel(self, text="Hasil bisa disimpan sebagai PDF, PNG, JPG, atau BMP.",
                     text_color="gray40").pack(padx=24, pady=(6, 10))
        tombol(self, "Pratinjau / Cetak", self.pratinjau, "hijau", 390).pack(padx=24, pady=4)
        tombol(self, "Simpan PDF / Gambar...", self.simpan, "hijau", 390).pack(padx=24, pady=4)
        tombol(self, "Tutup", self.destroy, "abu", 390).pack(padx=24, pady=(4, 18))
        self.after(150, lambda: (self.lift(), self.focus_force()))

    def _buat(self):
        label = self.combo.get()
        akhiran, fungsi = next(((a, f) for l, a, f in self.pilihan if l == label),
                               (self.pilihan[0][1], self.pilihan[0][2]))
        try:
            return akhiran, fungsi()
        except ImportError:
            messagebox.showerror("Pillow belum terpasang",
                                 "Jalankan di Command Prompt:\npython -m pip install pillow",
                                 parent=self)
        except Exception as e:
            messagebox.showerror("Gagal membuat dokumen", str(e), parent=self)
        return akhiran, None

    def pratinjau(self):
        akhiran, k = self._buat()
        if k is not None:
            Pratinjau(self, k, f"{self.nama_dasar}_{akhiran}", akhiran)

    def simpan(self):
        akhiran, k = self._buat()
        if k is None:
            return
        path = filedialog.asksaveasfilename(
            parent=self, defaultextension=".pdf",
            initialfile=nama_aman(f"{self.nama_dasar}_{akhiran}"),
            filetypes=[("PDF", "*.pdf"), ("PNG", "*.png"), ("JPG", "*.jpg"),
                       ("Bitmap (BMP)", "*.bmp")])
        if not path:
            return
        try:
            hasil = simpan_dokumen(k, path)
        except Exception as e:
            messagebox.showerror("Gagal menyimpan", str(e), parent=self)
            return
        messagebox.showinfo("Tersimpan", "File tersimpan:\n" + "\n".join(hasil), parent=self)


def cetak_faktur(master, fid):
    """Faktur: A4, F4, thermal 80 mm, thermal 58 mm -> pratinjau/cetak atau simpan PDF/gambar."""
    nomor = db.one("SELECT nomor FROM faktur WHERE id=?", (fid,))["nomor"]
    pilihan = [
        ("Faktur A4  (210 x 297 mm)", "A4",
         lambda: render_faktur(dok_faktur(fid), 210, 297)),
        ("Faktur F4 / Folio  (215 x 330 mm)", "F4",
         lambda: render_faktur(dok_faktur(fid), 215, 330)),
        ("Nota Thermal 80 mm  (printer kasir)", "Thermal80",
         lambda: render_nota(dok_faktur(fid), 80)),
        ("Nota Thermal 58 mm  (printer mini)", "Thermal58",
         lambda: render_nota(dok_faktur(fid), 58)),
    ]
    DialogEkspor(master, "Cetak / Simpan " + nomor, pilihan, nomor)


def cetak_sj(master, sid, awal=0):
    """Surat jalan (A5 landscape) atau label pengiriman (thermal 100 x 150 mm)."""
    nomor = db.one("SELECT nomor FROM surat_jalan WHERE id=?", (sid,))["nomor"]
    pilihan = [
        ("Surat Jalan  (A5 landscape, 210 x 148 mm)", "SuratJalan",
         lambda: render_sj(dok_sj(sid))),
        ("Label Pengiriman  (thermal 100 x 150 mm)", "Label",
         lambda: render_label(dok_sj(sid))),
    ]
    DialogEkspor(master, "Cetak / Simpan " + nomor, pilihan, nomor, awal)


class PilihPelanggan(ctk.CTkToplevel):
    def __init__(self, master, tipe, on_pilih):
        super().__init__(master)
        self.on_pilih = on_pilih
        self.title("Pilih dari Data Pelanggan")
        atur_ukuran(self, 760, 440)
        self.transient(master.winfo_toplevel())
        bar = ctk.CTkFrame(self, fg_color="transparent")
        bar.pack(fill="x", padx=12, pady=(12, 4))
        self.cari = ctk.CTkEntry(bar, width=240, placeholder_text="Cari nama / HP ...")
        self.cari.pack(side="left")
        self.cari.bind("<KeyRelease>", lambda e: self.refresh())
        self.tipe = ctk.CTkComboBox(bar, values=["Semua", "Pelanggan", "Pemasok"], width=130,
                                    command=lambda v: self.refresh())
        self.tipe.set(tipe)
        self.tipe.pack(side="left", padx=8)
        fr, self.tv = buat_tabel(self, [
            ("nama", "Nama", 190, "w"), ("tipe", "Tipe", 80, "w"), ("telp", "No. HP", 110, "w"),
            ("alamat", "Alamat Pengiriman", 330, "w")])
        fr.pack(fill="both", expand=True, padx=12, pady=6)
        self.tv.bind("<Double-1>", lambda e: self.pilih())
        b = ctk.CTkFrame(self, fg_color="transparent")
        b.pack(pady=(0, 10))
        tombol(b, "Pilih", self.pilih, "hijau", 100).pack(side="left", padx=5)
        tombol(b, "Batal", self.destroy, "abu", 90).pack(side="left", padx=5)
        self.refresh()
        self.after(150, lambda: (self.grab_set(), self.focus_force()))

    def refresh(self):
        kw = f"%{self.cari.get().strip()}%"
        sql = "SELECT * FROM pelanggan WHERE (nama LIKE ? OR telp LIKE ?)"
        par = [kw, kw]
        if self.tipe.get() != "Semua":
            sql += " AND tipe=?"
            par.append(self.tipe.get())
        kosongkan(self.tv)
        for r in db.q(sql + " ORDER BY nama", par):
            self.tv.insert("", "end", iid=str(r["id"]), values=(
                r["nama"], r["tipe"], r["telp"], r["alamat_kirim"].replace("\n", ", ")))

    def pilih(self):
        pid = terpilih(self.tv)
        if pid is None:
            return
        p = dict(db.one("SELECT * FROM pelanggan WHERE id=?", (pid,)))
        self.destroy()
        self.on_pilih(p)


class PilihFaktur(ctk.CTkToplevel):
    def __init__(self, master, on_pilih):
        super().__init__(master)
        self.on_pilih = on_pilih
        self.title("Pilih Faktur untuk disalin ke Surat Jalan")
        atur_ukuran(self, 780, 440)
        self.transient(master.winfo_toplevel())
        self.cari = ctk.CTkEntry(self, width=260, placeholder_text="Cari nomor / nama ...")
        self.cari.pack(anchor="w", padx=12, pady=(12, 4))
        self.cari.bind("<KeyRelease>", lambda e: self.refresh())
        fr, self.tv = buat_tabel(self, [
            ("nomor", "No. Faktur", 140, "w"), ("jenis", "Jenis", 80, "w"),
            ("tgl", "Tanggal", 90, "w"), ("nama", "Nama", 200, "w"),
            ("total", "Total", 110, "e")])
        fr.pack(fill="both", expand=True, padx=12, pady=6)
        self.tv.bind("<Double-1>", lambda e: self.pilih())
        b = ctk.CTkFrame(self, fg_color="transparent")
        b.pack(pady=(0, 10))
        tombol(b, "Salin ke Surat Jalan", self.pilih, "hijau", 160).pack(side="left", padx=5)
        tombol(b, "Batal", self.destroy, "abu", 90).pack(side="left", padx=5)
        self.refresh()
        self.after(150, lambda: (self.grab_set(), self.focus_force()))

    def refresh(self):
        kosongkan(self.tv)
        for r in daftar_faktur(self.cari.get().strip())[:300]:
            self.tv.insert("", "end", iid=str(r["id"]), values=(
                r["nomor"], JENIS_NAMA[r["jenis"]], tampil_tgl(r["tanggal"]), r["nama"],
                rp(r["total"])))

    def pilih(self):
        fid = terpilih(self.tv)
        if fid is None:
            return
        self.destroy()
        self.on_pilih(fid)


# ----------------------------------------------------------------------------
# MODUL 1: PELANGGAN
# ----------------------------------------------------------------------------
class PagePelanggan(ctk.CTkFrame):
    def __init__(self, master):
        super().__init__(master, fg_color="transparent")
        ctk.CTkLabel(self, text="Data Pelanggan / Pemasok",
                     font=("Segoe UI", 20, "bold")).pack(anchor="w", padx=16, pady=(14, 6))
        bar = ctk.CTkFrame(self, fg_color="transparent")
        bar.pack(fill="x", padx=16, pady=4)
        self.cari = ctk.CTkEntry(bar, width=260, placeholder_text="Cari nama / HP ...")
        self.cari.pack(side="left")
        self.cari.bind("<KeyRelease>", lambda e: self.refresh())
        tombol(bar, "Tambah", self.tambah, "hijau", 100).pack(side="left", padx=(12, 4))
        tombol(bar, "Edit", self.edit, lebar=90).pack(side="left", padx=4)
        tombol(bar, "Hapus", self.hapus, "merah", 90).pack(side="left", padx=4)
        fr, self.tv = buat_tabel(self, [
            ("nama", "Nama", 190, "w"), ("tipe", "Tipe", 80, "w"), ("telp", "No. HP", 120, "w"),
            ("kirim", "Alamat Pengiriman", 280, "w"), ("tagih", "Alamat Penagihan", 280, "w")])
        fr.pack(fill="both", expand=True, padx=16, pady=10)
        self.tv.bind("<Double-1>", lambda e: self.edit())
        self.refresh()

    def refresh(self):
        kw = f"%{self.cari.get().strip()}%"
        kosongkan(self.tv)
        for r in db.q("SELECT * FROM pelanggan WHERE nama LIKE ? OR telp LIKE ? "
                      "ORDER BY nama", (kw, kw)):
            self.tv.insert("", "end", iid=str(r["id"]), values=(
                r["nama"], r["tipe"], r["telp"], r["alamat_kirim"].replace("\n", ", "),
                r["alamat_tagih"].replace("\n", ", ")))

    FIELDS = [F("tipe", "Tipe", "combo", ["Pelanggan", "Pemasok"]), F("nama", "Nama"),
              F("telp", "No. HP"), F("alamat_kirim", "Alamat Pengiriman", "text"),
              F("alamat_tagih", "Alamat Penagihan\n(kosong = sama)", "text")]

    def _simpan(self, pid, v):
        if not v["nama"]:
            messagebox.showwarning("Wajib diisi", "Nama harus diisi.")
            return False
        tagih = v["alamat_tagih"] or v["alamat_kirim"]
        if pid is None:
            db.x("INSERT INTO pelanggan(tipe,nama,telp,alamat_kirim,alamat_tagih) "
                 "VALUES(?,?,?,?,?)", (v["tipe"], v["nama"], v["telp"], v["alamat_kirim"], tagih))
        else:
            db.x("UPDATE pelanggan SET tipe=?,nama=?,telp=?,alamat_kirim=?,alamat_tagih=? "
                 "WHERE id=?", (v["tipe"], v["nama"], v["telp"], v["alamat_kirim"], tagih, pid))
        self.refresh()

    def tambah(self):
        FormDialog(self, "Tambah Pelanggan / Pemasok", self.FIELDS,
                   lambda v: self._simpan(None, v))

    def edit(self):
        pid = terpilih(self.tv)
        if pid is None:
            return
        r = dict(db.one("SELECT * FROM pelanggan WHERE id=?", (pid,)))
        FormDialog(self, "Edit Pelanggan / Pemasok", self.FIELDS,
                   lambda v: self._simpan(pid, v), r)

    def hapus(self):
        pid = terpilih(self.tv)
        if pid is None:
            return
        if messagebox.askyesno("Hapus", "Hapus data ini?\n(Faktur lama tetap menyimpan "
                                        "salinan nama & alamatnya.)"):
            db.x("UPDATE faktur SET pelanggan_id=NULL WHERE pelanggan_id=?", (pid,))
            db.x("DELETE FROM pelanggan WHERE id=?", (pid,))
            self.refresh()


# ----------------------------------------------------------------------------
# MODUL 2: EDITOR FAKTUR
# ----------------------------------------------------------------------------
class FakturEditor(ctk.CTkToplevel):
    def __init__(self, master, fid, jenis, on_close):
        super().__init__(master)
        self.fid = fid
        self.on_close = on_close
        row = db.one("SELECT * FROM faktur WHERE id=?", (fid,)) if fid else None
        self.jenis = row["jenis"] if row else jenis
        jual = self.jenis == "JUAL"
        self.jual = jual
        self.pid = row["pelanggan_id"] if row else None
        self.sudah_tanya = False
        self.items = []
        if fid:
            self.items = [dict(nama=i["nama"], qty=i["qty"], harga=i["harga"]) for i in
                          db.q("SELECT * FROM faktur_item WHERE faktur_id=? ORDER BY id", (fid,))]
        self.title(("Faktur Penjualan" if jual else "Faktur Pembelian") +
                   (f" - {row['nomor']}" if row else " (baru)"))
        atur_ukuran(self, 1060, 800)
        self.transient(master.winfo_toplevel())
        self.protocol("WM_DELETE_WINDOW", self.tutup)

        body = ctk.CTkScrollableFrame(self)
        body.pack(fill="both", expand=True, padx=8, pady=(8, 0))
        self.e = {}

        def fld(parent, r, c, key, label, width=220, kind="entry", opsi=None, span=1):
            ctk.CTkLabel(parent, text=label, anchor="w").grid(
                row=r, column=c * 2, padx=(10, 6), pady=5,
                sticky="nw" if kind == "text" else "w")
            if kind == "combo":
                w = ctk.CTkComboBox(parent, values=opsi, width=width)
            elif kind == "text":
                w = ctk.CTkTextbox(parent, width=width, height=64, border_width=1)
            else:
                w = ctk.CTkEntry(parent, width=width)
            w.grid(row=r, column=c * 2 + 1, columnspan=span, padx=(0, 10), pady=5, sticky="w")
            self.e[key] = w
            return w

        # --- identitas faktur
        s1 = ctk.CTkFrame(body)
        s1.pack(fill="x", pady=4)
        fld(s1, 0, 0, "nomor", "No. Faktur")
        fld(s1, 0, 1, "tanggal", "Tanggal")
        fld(s1, 1, 0, "jatuh_tempo", "Jatuh Tempo")
        if jual:
            fld(s1, 1, 1, "tgl_masuk", "Tgl Masuk Servis")

        # --- pihak
        s2 = ctk.CTkFrame(body)
        s2.pack(fill="x", pady=4)
        label_pihak = "Pelanggan" if jual else "Pemasok"
        fld(s2, 0, 0, "nama", "Nama " + label_pihak)
        tombol(s2, "Pilih dari Data Pelanggan", self.pilih_pelanggan, lebar=200).grid(
            row=0, column=2, columnspan=2, padx=10, sticky="w")
        fld(s2, 1, 0, "telp", "No. HP")
        fld(s2, 2, 0, "alamat_kirim", "Alamat Pengiriman", 330, "text")
        fld(s2, 2, 1, "alamat_tagih", "Alamat Penagihan", 330, "text")

        # --- servis & pengiriman
        s3 = ctk.CTkFrame(body)
        s3.pack(fill="x", pady=4)
        r_ = 0
        if jual:
            fld(s3, 0, 0, "deskripsi", "Barang yang diservis", 330)
            fld(s3, 0, 1, "status_servis", "Status Servis", 220, "combo", STATUS_SERVIS)
            r_ = 1
        fld(s3, r_, 0, "kurir", "Dikirim melalui", 330, "combo", daftar_kurir())
        fld(s3, r_, 1, "metode_bayar", "Pembayaran", 220, "combo", METODE_FAKTUR)

        # --- item
        s4 = ctk.CTkFrame(body)
        s4.pack(fill="x", pady=4)
        hb = ctk.CTkFrame(s4, fg_color="transparent")
        hb.pack(fill="x", padx=10, pady=(8, 2))
        ctk.CTkLabel(hb, text="Rincian Barang / Jasa", font=("Segoe UI", 14, "bold")).pack(
            side="left")
        tombol(hb, "Hapus", self.hapus_item, "merah", 80).pack(side="right")
        tombol(hb, "Edit", self.edit_item, lebar=80).pack(side="right", padx=4)
        tombol(hb, "+ Tambah", self.tambah_item, "hijau", 100).pack(side="right", padx=4)
        fr, self.tv = buat_tabel(s4, [
            ("no", "No", 40, "center"), ("nama", "Deskripsi", 400, "w"),
            ("qty", "Qty", 70, "e"), ("harga", "Harga", 130, "e"),
            ("sub", "Jumlah", 140, "e")], tinggi=6)
        fr.pack(fill="x", padx=10, pady=(2, 2))
        self.tv.bind("<Double-1>", lambda e: self.edit_item())
        self.tv.bind("<<TreeviewSelect>>", self.tampil_detail)
        self.lbl_detail = ctk.CTkLabel(s4, text="", anchor="w", justify="left",
                                       wraplength=860, text_color="gray30")
        self.lbl_detail.pack(fill="x", padx=12, pady=(0, 8))

        # --- total & pembayaran
        s5 = ctk.CTkFrame(body)
        s5.pack(fill="x", pady=4)
        fld(s5, 0, 0, "diskon", "Diskon (Rp)", 150)
        fld(s5, 0, 1, "biaya_kirim", "Biaya Kirim (Rp)", 150)
        fld(s5, 1, 0, "dibayar", "Sudah Dibayar (Rp)", 150)
        tombol(s5, "Lunasi", self.lunasi, "hijau", 90).grid(row=1, column=2, sticky="w", padx=4)
        for k_ in ("diskon", "biaya_kirim", "dibayar", "jatuh_tempo"):
            self.e[k_].bind("<KeyRelease>", lambda ev: self.hitung())
        self.lbl_sum = ctk.CTkLabel(s5, text="", font=("Segoe UI", 13, "bold"), anchor="w")
        self.lbl_sum.grid(row=2, column=0, columnspan=4, padx=10, pady=(4, 8), sticky="w")

        # --- catatan
        s6 = ctk.CTkFrame(body)
        s6.pack(fill="x", pady=4)
        fld(s6, 0, 0, "catatan", "Catatan (ikut tercetak)", 640, "text")

        # --- lampiran gambar (tidak ikut dicetak)
        s7 = ctk.CTkFrame(body)
        s7.pack(fill="x", pady=4)
        hb2 = ctk.CTkFrame(s7, fg_color="transparent")
        hb2.pack(fill="x", padx=10, pady=(8, 2))
        ctk.CTkLabel(hb2, text="Lampiran Gambar  (data tambahan - TIDAK ikut dicetak)",
                     font=("Segoe UI", 14, "bold")).pack(side="left")
        tombol(hb2, "Hapus", self.hapus_lampiran, "merah", 80).pack(side="right")
        tombol(hb2, "Buka", self.buka_lampiran, lebar=80).pack(side="right", padx=4)
        tombol(hb2, "+ Tambah Gambar", self.tambah_lampiran, "hijau", 140).pack(
            side="right", padx=4)
        isi_l = ctk.CTkFrame(s7, fg_color="transparent")
        isi_l.pack(fill="x", padx=10, pady=(2, 8))
        fr2, self.tv_l = buat_tabel(isi_l, [("nama", "Nama File", 380, "w")], tinggi=4)
        fr2.pack(side="left", fill="x", expand=True)
        self._kosong = ctk.CTkImage(Image.new("RGBA", (1, 1), (0, 0, 0, 0)), size=(1, 1)) \
            if Image else None
        self.lbl_prev = ctk.CTkLabel(isi_l, text="(pratinjau)", width=240, height=160)
        self.lbl_prev.pack(side="left", padx=10)
        self.tv_l.bind("<<TreeviewSelect>>", self.pratinjau_lampiran)

        # --- tombol bawah
        bawah = ctk.CTkFrame(self, fg_color="transparent")
        bawah.pack(pady=8)
        tombol(bawah, "Simpan", self.simpan_klik, lebar=100).pack(side="left", padx=4)
        tombol(bawah, "Cetak / Simpan PDF-Gambar", self.cetak, "hijau", 210).pack(side="left", padx=4)
        tombol(bawah, "Salin ke Surat Jalan", self.ke_sj, lebar=170).pack(side="left", padx=4)
        tombol(bawah, "Tutup", self.tutup, "abu", 90).pack(side="left", padx=4)

        # --- isi nilai awal
        if row:
            isi(self.e["nomor"], row["nomor"])
            isi(self.e["tanggal"], tampil_tgl(row["tanggal"]))
            isi(self.e["jatuh_tempo"], tampil_tgl(row["jatuh_tempo"]))
            isi(self.e["nama"], row["nama"])
            isi(self.e["telp"], row["telp"])
            isi(self.e["alamat_kirim"], row["alamat_kirim"])
            isi(self.e["alamat_tagih"], row["alamat_tagih"])
            if jual:
                isi(self.e["tgl_masuk"], tampil_tgl(row["tgl_masuk"]))
                isi(self.e["deskripsi"], row["deskripsi"])
                isi(self.e["status_servis"], row["status_servis"])
            isi(self.e["kurir"], row["kurir"])
            isi(self.e["metode_bayar"], row["metode_bayar"])
            isi(self.e["diskon"], f"{row['diskon']:g}")
            isi(self.e["biaya_kirim"], f"{row['biaya_kirim']:g}")
            isi(self.e["dibayar"], f"{row['dibayar']:g}")
            isi(self.e["catatan"], row["catatan"])
        else:
            hr = datetime.date.today()
            isi(self.e["nomor"], nomor_baru("FJ" if jual else "FB", "faktur"))
            isi(self.e["tanggal"], tampil_tgl(hari_ini()))
            isi(self.e["jatuh_tempo"], tampil_tgl(
                (hr + datetime.timedelta(days=7)).strftime("%Y-%m-%d")))
            if jual:
                isi(self.e["tgl_masuk"], tampil_tgl(hari_ini()))
                isi(self.e["status_servis"], "Belum Diservis")
            isi(self.e["kurir"], "Ambil Sendiri" if jual else "")
            isi(self.e["metode_bayar"], "Tunai")
            for k_ in ("diskon", "biaya_kirim", "dibayar"):
                isi(self.e[k_], "0")
        self.muat_items()
        self.muat_lampiran()
        muncul(self)

    # ---- pelanggan
    def pilih_pelanggan(self):
        PilihPelanggan(self, "Pelanggan" if self.jual else "Pemasok", self.isi_pelanggan)

    def isi_pelanggan(self, p):
        self.pid = p["id"]
        isi(self.e["nama"], p["nama"])
        isi(self.e["telp"], p["telp"])
        isi(self.e["alamat_kirim"], p["alamat_kirim"])
        isi(self.e["alamat_tagih"], p["alamat_tagih"] or p["alamat_kirim"])

    # ---- item
    def muat_items(self):
        kosongkan(self.tv)
        for i, it in enumerate(self.items):
            self.tv.insert("", "end", iid=str(i), values=(
                i + 1, satu_baris(it["nama"]), f"{it['qty']:g}", rp(it["harga"]),
                rp(it["qty"] * it["harga"])))
        self.lbl_detail.configure(text="")
        self.hitung()

    def _dialog_item(self, idx):
        nilai = {"qty": "1", "harga": "0"}
        if idx is not None:
            it = self.items[idx]
            nilai = dict(nama=it["nama"], qty=f"{it['qty']:g}", harga=f"{it['harga']:g}")

        def simpan(v):
            if not v["nama"]:
                messagebox.showwarning("Wajib diisi", "Deskripsi harus diisi.", parent=self)
                return False
            qty = num(v["qty"])
            if qty <= 0:
                messagebox.showwarning("Qty salah", "Qty harus lebih dari 0.", parent=self)
                return False
            it = dict(nama=v["nama"], qty=qty, harga=num(v["harga"]))
            if idx is None:
                self.items.append(it)
            else:
                self.items[idx] = it
            self.muat_items()
        FormDialog(self, "Item Faktur",
                   [F("nama", "Deskripsi Barang / Jasa\n(boleh panjang, bisa\nbeberapa baris)",
                      "text", 200),
                    F("qty", "Qty"), F("harga", "Harga Satuan (Rp)")],
                   simpan, nilai, lebar=560)

    def tambah_item(self):
        self._dialog_item(None)

    def edit_item(self):
        idx = terpilih(self.tv)
        if idx is not None:
            self._dialog_item(idx)

    def tampil_detail(self, _e=None):
        """Tampilkan teks lengkap item yang dipilih di bawah tabel."""
        idx = terpilih(self.tv, pesan=False)
        ada = idx is not None and idx < len(self.items)
        self.lbl_detail.configure(text=self.items[idx]["nama"] if ada else "")

    def hapus_item(self):
        idx = terpilih(self.tv)
        if idx is not None:
            del self.items[idx]
            self.muat_items()

    # ---- hitung
    def angka(self):
        sub = sum(i["qty"] * i["harga"] for i in self.items)
        total = sub - num(ambil(self.e["diskon"])) + num(ambil(self.e["biaya_kirim"]))
        return sub, total, num(ambil(self.e["dibayar"]))

    def hitung(self):
        sub, total, dibayar = self.angka()
        sisa = total - dibayar
        jt = norm_tgl(ambil(self.e["jatuh_tempo"])) or ""
        st = status_bayar(dict(jatuh_tempo=jt, status_servis=(
            ambil(self.e["status_servis"]) if self.jual else "-")), sisa, masa_tenggang())
        self.lbl_sum.configure(
            text=f"Subtotal {rp(sub)}   |   Total {rp(total)}   |   "
                 f"Dibayar {rp(dibayar)}   |   Sisa {rp(max(sisa, 0))}   |   Status: {st}")

    def lunasi(self):
        isi(self.e["dibayar"], f"{self.angka()[1]:g}")
        self.hitung()

    # ---- simpan
    def simpan(self, diam=False):
        e = self.e
        nomor = ambil(e["nomor"])
        tgl = norm_tgl(ambil(e["tanggal"]))
        jt = norm_tgl(ambil(e["jatuh_tempo"]))
        tm = norm_tgl(ambil(e["tgl_masuk"])) if self.jual else ""
        if not nomor:
            messagebox.showwarning("Wajib diisi", "No. faktur harus diisi.", parent=self)
            return False
        if not tgl or jt is None or tm is None:
            messagebox.showwarning("Tanggal salah", "Gunakan format dd-mm-yyyy, "
                                                    "contoh 18-12-2026.", parent=self)
            return False
        if not ambil(e["nama"]):
            messagebox.showwarning("Wajib diisi", "Nama pelanggan / pemasok harus diisi.",
                                   parent=self)
            return False
        if db.one("SELECT 1 FROM faktur WHERE nomor=? AND id IS NOT ?", (nomor, self.fid)):
            messagebox.showwarning("Nomor dobel", "No. faktur sudah dipakai.", parent=self)
            return False
        if self.pid is None and not self.sudah_tanya:
            self.sudah_tanya = True
            if messagebox.askyesno("Data baru", f"'{ambil(e['nama'])}' belum ada di Data "
                                                "Pelanggan.\nSimpan sebagai data baru?",
                                   parent=self):
                tagih = ambil(e["alamat_tagih"]) or ambil(e["alamat_kirim"])
                self.pid = db.x(
                    "INSERT INTO pelanggan(tipe,nama,telp,alamat_kirim,alamat_tagih) "
                    "VALUES(?,?,?,?,?)",
                    ("Pelanggan" if self.jual else "Pemasok", ambil(e["nama"]),
                     ambil(e["telp"]), ambil(e["alamat_kirim"]), tagih))
        cols = ["jenis", "nomor", "tanggal", "jatuh_tempo", "pelanggan_id", "nama", "telp",
                "alamat_kirim", "alamat_tagih", "tgl_masuk", "status_servis", "deskripsi",
                "kurir", "metode_bayar", "diskon", "biaya_kirim", "dibayar", "catatan"]
        vals = [self.jenis, nomor, tgl, jt, self.pid, ambil(e["nama"]), ambil(e["telp"]),
                ambil(e["alamat_kirim"]), ambil(e["alamat_tagih"]), tm,
                ambil(e["status_servis"]) if self.jual else "-",
                ambil(e["deskripsi"]) if self.jual else "",
                ambil(e["kurir"]), ambil(e["metode_bayar"]), num(ambil(e["diskon"])),
                num(ambil(e["biaya_kirim"])), num(ambil(e["dibayar"])), ambil(e["catatan"])]
        if self.fid is None:
            self.fid = db.x(f"INSERT INTO faktur({','.join(cols)}) "
                            f"VALUES({','.join('?' * len(cols))})", vals)
        else:
            db.x(f"UPDATE faktur SET {','.join(c + '=?' for c in cols)} WHERE id=?",
                 vals + [self.fid])
        db.x("DELETE FROM faktur_item WHERE faktur_id=?", (self.fid,))
        for it in self.items:
            db.x("INSERT INTO faktur_item(faktur_id,nama,qty,harga) VALUES(?,?,?,?)",
                 (self.fid, it["nama"], it["qty"], it["harga"]))
        if not diam:
            messagebox.showinfo("Tersimpan", "Faktur berhasil disimpan.", parent=self)
        return True

    def simpan_klik(self):
        if self.simpan():
            self.on_close()

    def cetak(self):
        if self.simpan(diam=True) is False:
            return
        self.on_close()
        cetak_faktur(self, self.fid)

    def ke_sj(self):
        if self.simpan(diam=True) is False:
            return
        self.on_close()
        sid = buat_sj_dari_faktur(self.fid)
        SJEditor(self, sid, lambda: None)

    def tutup(self):
        self.on_close()
        self.destroy()

    # ---- lampiran
    def muat_lampiran(self):
        kosongkan(self.tv_l)
        if not self.fid:
            return
        for l in db.q("SELECT * FROM faktur_lampiran WHERE faktur_id=? ORDER BY id",
                      (self.fid,)):
            self.tv_l.insert("", "end", iid=str(l["id"]), values=(l["nama_asli"],))

    def tambah_lampiran(self):
        if self.simpan(diam=True) is False:
            return
        paths = filedialog.askopenfilenames(
            parent=self, title="Pilih gambar",
            filetypes=[("Gambar", "*.png *.jpg *.jpeg *.bmp *.gif *.webp"),
                       ("Semua file", "*.*")])
        os.makedirs(LAMPIRAN_DIR, exist_ok=True)
        for p in paths:
            ext = os.path.splitext(p)[1].lower()
            nama = f"{self.fid}_{uuid.uuid4().hex[:8]}{ext}"
            shutil.copy2(p, os.path.join(LAMPIRAN_DIR, nama))
            db.x("INSERT INTO faktur_lampiran(faktur_id,nama_asli,path) VALUES(?,?,?)",
                 (self.fid, os.path.basename(p), nama))
        self.muat_lampiran()

    def _path_lampiran(self):
        lid = terpilih(self.tv_l, pesan=False)
        if lid is None:
            messagebox.showinfo("Pilih data", "Pilih satu gambar dulu.", parent=self)
            return None, None
        r = db.one("SELECT * FROM faktur_lampiran WHERE id=?", (lid,))
        return lid, os.path.join(LAMPIRAN_DIR, r["path"])

    def buka_lampiran(self):
        lid, p = self._path_lampiran()
        if lid is not None:
            buka_file(p)

    def hapus_lampiran(self):
        lid, p = self._path_lampiran()
        if lid is not None and messagebox.askyesno("Hapus", "Hapus lampiran ini?", parent=self):
            try:
                os.remove(p)
            except OSError:
                pass
            db.x("DELETE FROM faktur_lampiran WHERE id=?", (lid,))
            self.muat_lampiran()
            self._set_prev(None)

    def pratinjau_lampiran(self, _ev=None):
        lid = terpilih(self.tv_l, pesan=False)
        if lid is None:
            self._set_prev(None)
            return
        r = db.one("SELECT path FROM faktur_lampiran WHERE id=?", (lid,))
        self._set_prev(os.path.join(LAMPIRAN_DIR, r["path"]) if r else None)

    def _set_prev(self, path):
        try:
            if not path or Image is None:
                raise ValueError
            im = Image.open(path)
            im.thumbnail((240, 160))
            self._pv = ctk.CTkImage(light_image=im, dark_image=im, size=im.size)
            self.lbl_prev.configure(image=self._pv, text="")
        except Exception:
            if self._kosong is not None:
                self.lbl_prev.configure(image=self._kosong, text="(pratinjau)")


# ----------------------------------------------------------------------------
# MODUL 2b: EDITOR SURAT JALAN / LABEL
# ----------------------------------------------------------------------------
class SJEditor(ctk.CTkToplevel):
    def __init__(self, master, sid, on_close):
        super().__init__(master)
        self.sid = sid
        self.on_close = on_close
        row = db.one("SELECT * FROM surat_jalan WHERE id=?", (sid,)) if sid else None
        self.items = []
        if sid:
            self.items = [dict(nama=i["nama"], qty=i["qty"], ket=i["keterangan"]) for i in
                          db.q("SELECT * FROM sj_item WHERE sj_id=? ORDER BY id", (sid,))]
        self.faktur_id = row["faktur_id"] if row else None
        self.title("Surat Jalan / Label" + (f" - {row['nomor']}" if row else " (baru)"))
        atur_ukuran(self, 1000, 760)
        self.transient(master.winfo_toplevel())
        self.protocol("WM_DELETE_WINDOW", self.tutup)
        body = ctk.CTkScrollableFrame(self)
        body.pack(fill="both", expand=True, padx=8, pady=(8, 0))
        self.e = {}

        def fld(parent, r, c, key, label, width=220, kind="entry", opsi=None):
            ctk.CTkLabel(parent, text=label, anchor="w").grid(
                row=r, column=c * 2, padx=(10, 6), pady=5,
                sticky="nw" if kind == "text" else "w")
            if kind == "combo":
                w = ctk.CTkComboBox(parent, values=opsi, width=width)
            elif kind == "text":
                w = ctk.CTkTextbox(parent, width=width, height=64, border_width=1)
            else:
                w = ctk.CTkEntry(parent, width=width)
            w.grid(row=r, column=c * 2 + 1, padx=(0, 10), pady=5, sticky="w")
            self.e[key] = w

        s1 = ctk.CTkFrame(body)
        s1.pack(fill="x", pady=4)
        fld(s1, 0, 0, "nomor", "No. Surat Jalan")
        fld(s1, 0, 1, "tanggal", "Tanggal")
        s2 = ctk.CTkFrame(body)
        s2.pack(fill="x", pady=4)
        ctk.CTkLabel(s2, text="PENERIMA", font=("Segoe UI", 13, "bold")).grid(
            row=0, column=0, padx=10, pady=(8, 0), sticky="w")
        tombol(s2, "Pilih dari Data Pelanggan", self.pilih_pelanggan, lebar=190).grid(
            row=0, column=1, padx=10, pady=(8, 0), sticky="w")
        ctk.CTkLabel(s2, text="PENGIRIM", font=("Segoe UI", 13, "bold")).grid(
            row=0, column=2, padx=10, pady=(8, 0), sticky="w")
        tombol(s2, "Isi dari Data Usaha", self.pengirim_usaha, "abu", 170).grid(
            row=0, column=3, padx=10, pady=(8, 0), sticky="w")
        fld(s2, 1, 0, "penerima_nama", "Nama", 250)
        fld(s2, 1, 1, "pengirim_nama", "Nama", 250)
        fld(s2, 2, 0, "penerima_telp", "No. HP", 250)
        fld(s2, 2, 1, "pengirim_telp", "No. HP", 250)
        fld(s2, 3, 0, "penerima_alamat", "Alamat", 250, "text")
        fld(s2, 3, 1, "pengirim_alamat", "Alamat", 250, "text")
        s3 = ctk.CTkFrame(body)
        s3.pack(fill="x", pady=4)
        fld(s3, 0, 0, "kurir", "Dikirim melalui", 220, "combo", daftar_kurir())
        fld(s3, 0, 1, "resi", "No. Resi", 220)
        fld(s3, 1, 0, "metode_bayar", "Pembayaran", 220, "combo", METODE_SJ)
        fld(s3, 1, 1, "nilai_cod", "Nilai COD / Tagihan (Rp)", 220)
        fld(s3, 2, 0, "berat", "Berat", 220)
        fld(s3, 2, 1, "catatan", "Catatan", 220)
        s4 = ctk.CTkFrame(body)
        s4.pack(fill="x", pady=4)
        hb = ctk.CTkFrame(s4, fg_color="transparent")
        hb.pack(fill="x", padx=10, pady=(8, 2))
        ctk.CTkLabel(hb, text="Isi Paket", font=("Segoe UI", 14, "bold")).pack(side="left")
        tombol(hb, "Hapus", self.hapus_item, "merah", 80).pack(side="right")
        tombol(hb, "Edit", self.edit_item, lebar=80).pack(side="right", padx=4)
        tombol(hb, "+ Tambah", self.tambah_item, "hijau", 100).pack(side="right", padx=4)
        fr, self.tv = buat_tabel(s4, [
            ("no", "No", 40, "center"), ("nama", "Nama Barang", 430, "w"),
            ("qty", "Qty", 70, "e"), ("ket", "Keterangan", 280, "w")], tinggi=7)
        fr.pack(fill="x", padx=10, pady=(2, 2))
        self.tv.bind("<Double-1>", lambda e: self.edit_item())
        self.tv.bind("<<TreeviewSelect>>", self.tampil_detail)
        self.lbl_detail = ctk.CTkLabel(s4, text="", anchor="w", justify="left",
                                       wraplength=860, text_color="gray30")
        self.lbl_detail.pack(fill="x", padx=12, pady=(0, 8))

        bawah = ctk.CTkFrame(self, fg_color="transparent")
        bawah.pack(pady=8)
        tombol(bawah, "Simpan", self.simpan_klik, lebar=100).pack(side="left", padx=4)
        tombol(bawah, "Cetak / Simpan Surat Jalan", lambda: self.cetak("sj"), "hijau",
               210).pack(side="left", padx=4)
        tombol(bawah, "Cetak / Simpan Label", lambda: self.cetak("label"), "hijau",
               180).pack(side="left", padx=4)
        tombol(bawah, "Tutup", self.tutup, "abu", 90).pack(side="left", padx=4)

        if row:
            for k_ in ("nomor", "penerima_nama", "penerima_telp", "penerima_alamat",
                       "pengirim_nama", "pengirim_telp", "pengirim_alamat", "kurir", "resi",
                       "metode_bayar", "berat", "catatan"):
                isi(self.e[k_], row[k_])
            isi(self.e["tanggal"], tampil_tgl(row["tanggal"]))
            isi(self.e["nilai_cod"], f"{row['nilai_cod']:g}")
        else:
            isi(self.e["nomor"], nomor_baru("SJ", "surat_jalan"))
            isi(self.e["tanggal"], tampil_tgl(hari_ini()))
            isi(self.e["metode_bayar"], "COD")
            isi(self.e["nilai_cod"], "0")
            self.pengirim_usaha()
        self.muat_items()
        muncul(self)

    def pilih_pelanggan(self):
        PilihPelanggan(self, "Semua", self.isi_pelanggan)

    def isi_pelanggan(self, p):
        isi(self.e["penerima_nama"], p["nama"])
        isi(self.e["penerima_telp"], p["telp"])
        isi(self.e["penerima_alamat"], p["alamat_kirim"])

    def pengirim_usaha(self):
        u = ambil_usaha()
        isi(self.e["pengirim_nama"], u["nama"])
        isi(self.e["pengirim_telp"], u["telp"])
        isi(self.e["pengirim_alamat"], u["alamat"])

    def muat_items(self):
        kosongkan(self.tv)
        for i, it in enumerate(self.items):
            self.tv.insert("", "end", iid=str(i), values=(
                i + 1, satu_baris(it["nama"]), f"{it['qty']:g}", it["ket"]))
        self.lbl_detail.configure(text="")

    def _dialog_item(self, idx):
        nilai = {"qty": "1"}
        if idx is not None:
            it = self.items[idx]
            nilai = dict(nama=it["nama"], qty=f"{it['qty']:g}", ket=it["ket"])

        def simpan(v):
            if not v["nama"]:
                messagebox.showwarning("Wajib diisi", "Nama barang harus diisi.", parent=self)
                return False
            qty = num(v["qty"])
            if qty <= 0:
                messagebox.showwarning("Qty salah", "Qty harus lebih dari 0.", parent=self)
                return False
            it = dict(nama=v["nama"], qty=qty, ket=v["ket"])
            if idx is None:
                self.items.append(it)
            else:
                self.items[idx] = it
            self.muat_items()
        FormDialog(self, "Item Paket",
                   [F("nama", "Nama Barang\n(boleh panjang, bisa\nbeberapa baris)", "text", 140),
                    F("qty", "Qty"), F("ket", "Keterangan")], simpan, nilai, lebar=520)

    def tambah_item(self):
        self._dialog_item(None)

    def edit_item(self):
        idx = terpilih(self.tv)
        if idx is not None:
            self._dialog_item(idx)

    def tampil_detail(self, _e=None):
        """Tampilkan teks lengkap item yang dipilih di bawah tabel."""
        idx = terpilih(self.tv, pesan=False)
        ada = idx is not None and idx < len(self.items)
        self.lbl_detail.configure(text=self.items[idx]["nama"] if ada else "")

    def hapus_item(self):
        idx = terpilih(self.tv)
        if idx is not None:
            del self.items[idx]
            self.muat_items()

    def simpan(self, diam=False):
        e = self.e
        nomor = ambil(e["nomor"])
        tgl = norm_tgl(ambil(e["tanggal"]))
        if not nomor or not tgl:
            messagebox.showwarning("Data salah", "No. surat jalan wajib diisi dan tanggal "
                                                 "berformat dd-mm-yyyy.", parent=self)
            return False
        if db.one("SELECT 1 FROM surat_jalan WHERE nomor=? AND id IS NOT ?", (nomor, self.sid)):
            messagebox.showwarning("Nomor dobel", "No. surat jalan sudah dipakai.", parent=self)
            return False
        cols = ["nomor", "tanggal", "faktur_id", "penerima_nama", "penerima_telp",
                "penerima_alamat", "pengirim_nama", "pengirim_telp", "pengirim_alamat",
                "kurir", "resi", "metode_bayar", "nilai_cod", "berat", "catatan"]
        vals = [nomor, tgl, self.faktur_id] + [ambil(e[c]) for c in cols[3:12]] + [
            num(ambil(e["nilai_cod"])), ambil(e["berat"]), ambil(e["catatan"])]
        if self.sid is None:
            self.sid = db.x(f"INSERT INTO surat_jalan({','.join(cols)}) "
                            f"VALUES({','.join('?' * len(cols))})", vals)
        else:
            db.x(f"UPDATE surat_jalan SET {','.join(c + '=?' for c in cols)} WHERE id=?",
                 vals + [self.sid])
        db.x("DELETE FROM sj_item WHERE sj_id=?", (self.sid,))
        for it in self.items:
            db.x("INSERT INTO sj_item(sj_id,nama,qty,keterangan) VALUES(?,?,?,?)",
                 (self.sid, it["nama"], it["qty"], it["ket"]))
        if not diam:
            messagebox.showinfo("Tersimpan", "Surat jalan berhasil disimpan.", parent=self)
        return True

    def simpan_klik(self):
        if self.simpan():
            self.on_close()

    def cetak(self, mode):
        if self.simpan(diam=True) is False:
            return
        self.on_close()
        cetak_sj(self, self.sid, 0 if mode == "sj" else 1)

    def tutup(self):
        self.on_close()
        self.destroy()


class PageSJ(ctk.CTkFrame):
    def __init__(self, master):
        super().__init__(master, fg_color="transparent")
        ctk.CTkLabel(self, text="Surat Jalan / Label Pengiriman",
                     font=("Segoe UI", 20, "bold")).pack(anchor="w", padx=16, pady=(14, 6))
        bar = ctk.CTkFrame(self, fg_color="transparent")
        bar.pack(fill="x", padx=16, pady=4)
        self.cari = ctk.CTkEntry(bar, width=220, placeholder_text="Cari nomor / penerima / resi")
        self.cari.pack(side="left")
        self.cari.bind("<KeyRelease>", lambda e: self.refresh())
        tombol(bar, "+ Baru", self.baru, "hijau", 80).pack(side="left", padx=(12, 4))
        tombol(bar, "Salin dari Faktur...", self.dari_faktur, lebar=160).pack(side="left", padx=4)
        tombol(bar, "Buka / Edit", self.buka, lebar=100).pack(side="left", padx=4)
        tombol(bar, "Hapus", self.hapus, "merah", 80).pack(side="left", padx=4)
        bar2 = ctk.CTkFrame(self, fg_color="transparent")
        bar2.pack(fill="x", padx=16, pady=(2, 4))
        tombol(bar2, "Cetak / Simpan Surat Jalan", lambda: self.cetak("sj"), "hijau",
               210).pack(side="left", padx=(0, 6))
        tombol(bar2, "Cetak / Simpan Label", lambda: self.cetak("label"), "hijau",
               190).pack(side="left", padx=4)
        fr, self.tv = buat_tabel(self, [
            ("nomor", "No. Surat Jalan", 140, "w"), ("tgl", "Tanggal", 90, "w"),
            ("penerima", "Penerima", 200, "w"), ("kurir", "Kurir", 110, "w"),
            ("bayar", "Pembayaran", 100, "w"), ("resi", "No. Resi", 140, "w"),
            ("ref", "Ref. Faktur", 140, "w")])
        fr.pack(fill="both", expand=True, padx=16, pady=10)
        self.tv.bind("<Double-1>", lambda e: self.buka())
        self.refresh()

    def refresh(self):
        kw = f"%{self.cari.get().strip()}%"
        kosongkan(self.tv)
        for r in db.q("""SELECT s.*, f.nomor AS ref FROM surat_jalan s
                         LEFT JOIN faktur f ON f.id=s.faktur_id
                         WHERE s.nomor LIKE ? OR s.penerima_nama LIKE ? OR s.resi LIKE ?
                         ORDER BY s.id DESC""", (kw, kw, kw)):
            self.tv.insert("", "end", iid=str(r["id"]), values=(
                r["nomor"], tampil_tgl(r["tanggal"]), r["penerima_nama"], r["kurir"],
                r["metode_bayar"], r["resi"], r["ref"] or ""))

    def baru(self):
        SJEditor(self, None, self.refresh)

    def dari_faktur(self):
        def pilih(fid):
            sid = buat_sj_dari_faktur(fid)
            self.refresh()
            SJEditor(self, sid, self.refresh)
        PilihFaktur(self, pilih)

    def buka(self):
        sid = terpilih(self.tv)
        if sid is not None:
            SJEditor(self, sid, self.refresh)

    def cetak(self, mode):
        sid = terpilih(self.tv)
        if sid is None:
            return
        cetak_sj(self, sid, 0 if mode == "sj" else 1)

    def hapus(self):
        sid = terpilih(self.tv)
        if sid is not None and messagebox.askyesno("Hapus", "Hapus surat jalan ini?"):
            hapus_sj(sid)
            self.refresh()


# ----------------------------------------------------------------------------
# MODUL 4: BERANDA - DAFTAR FAKTUR PER STATUS
# ----------------------------------------------------------------------------
class PageFaktur(ctk.CTkFrame):
    WARNA_KARTU = {"Semua": "#34495e", "Jatuh Tempo": "#c0392b", "Masa Tenggang": "#d68910",
                   "Belum Jatuh Tempo": "#2874a6", "Lunas": "#1e8449"}

    def __init__(self, master):
        super().__init__(master, fg_color="transparent")
        atas = ctk.CTkFrame(self, fg_color="transparent")
        atas.pack(fill="x", padx=16, pady=(12, 2))
        ctk.CTkLabel(atas, text="Beranda - Daftar Faktur",
                     font=("Segoe UI", 20, "bold")).pack(side="left")
        tombol(atas, "+ Faktur Pembelian", lambda: self.baru("BELI"), "abu", 150).pack(
            side="right", padx=4)
        tombol(atas, "+ Faktur Penjualan", lambda: self.baru("JUAL"), "hijau", 150).pack(
            side="right", padx=4)

        f1 = ctk.CTkFrame(self, fg_color="transparent")
        f1.pack(fill="x", padx=16, pady=3)
        self.cari = ctk.CTkEntry(f1, width=230, placeholder_text="Cari nama / nomor / barang ...")
        self.cari.pack(side="left")
        self.cari.bind("<KeyRelease>", lambda e: self.refresh())
        ctk.CTkLabel(f1, text="Jenis").pack(side="left", padx=(12, 4))
        self.f_jenis = ctk.CTkComboBox(f1, values=list(JENIS_MAP), width=115,
                                       command=lambda v: self.refresh())
        self.f_jenis.set("Penjualan")
        self.f_jenis.pack(side="left")
        ctk.CTkLabel(f1, text="Status Bayar").pack(side="left", padx=(12, 4))
        self.f_bayar = ctk.CTkComboBox(f1, values=["Semua"] + STATUS_BAYAR, width=160,
                                       command=lambda v: self.refresh())
        self.f_bayar.set("Semua")
        self.f_bayar.pack(side="left")
        ctk.CTkLabel(f1, text="Status Servis").pack(side="left", padx=(12, 4))
        self.f_servis = ctk.CTkComboBox(f1, values=["Semua"] + STATUS_SERVIS, width=150,
                                        command=lambda v: self.refresh())
        self.f_servis.set("Semua")
        self.f_servis.pack(side="left")

        f2 = ctk.CTkFrame(self, fg_color="transparent")
        f2.pack(fill="x", padx=16, pady=3)
        ctk.CTkLabel(f2, text="Tgl masuk servis  dari").pack(side="left")
        self.dari = ctk.CTkEntry(f2, width=105, placeholder_text="dd-mm-yyyy")
        self.dari.pack(side="left", padx=5)
        ctk.CTkLabel(f2, text="sampai").pack(side="left")
        self.sampai = ctk.CTkEntry(f2, width=105, placeholder_text="dd-mm-yyyy")
        self.sampai.pack(side="left", padx=5)
        for e in (self.dari, self.sampai):
            e.bind("<KeyRelease>", lambda ev: self.refresh(diam=True))
        tombol(f2, "Hari Ini", lambda: self.rentang(0), "abu", 75).pack(side="left", padx=(10, 3))
        tombol(f2, "7 Hari", lambda: self.rentang(6), "abu", 75).pack(side="left", padx=3)
        tombol(f2, "Bulan Ini", lambda: self.rentang(-1), "abu", 85).pack(side="left", padx=3)
        tombol(f2, "Semua Tanggal", lambda: self.rentang(None), "abu", 120).pack(
            side="left", padx=3)
        tombol(f2, "Reset Filter", self.reset, "abu", 100).pack(side="left", padx=(10, 0))

        fk = ctk.CTkFrame(self, fg_color="transparent")
        fk.pack(fill="x", padx=16, pady=6)
        self.kartu = {}
        for n in KARTU_BAYAR:
            b = ctk.CTkButton(fk, text=n, height=66, width=185, font=("Segoe UI", 12, "bold"),
                              fg_color=self.WARNA_KARTU[n], border_color="#000000",
                              border_width=0, command=lambda x=n: self.set_bayar(x))
            b.pack(side="left", padx=(0, 8))
            self.kartu[n] = b

        f3 = ctk.CTkFrame(self, fg_color="transparent")
        f3.pack(fill="x", padx=16, pady=(2, 0))
        tombol(f3, "Buka / Edit", self.buka, lebar=100).pack(side="left", padx=(0, 4))
        tombol(f3, "Cetak / Simpan PDF-Gambar", self.cetak, "hijau", 210).pack(side="left", padx=4)
        tombol(f3, "Salin ke Surat Jalan", self.ke_sj, lebar=160).pack(side="left", padx=4)
        tombol(f3, "Hapus", self.hapus, "merah", 80).pack(side="left", padx=4)

        fr, self.tv = buat_tabel(self, [
            ("nomor", "No. Faktur", 118, "w"), ("jenis", "Jenis", 72, "w"),
            ("tgl", "Tgl Masuk", 82, "w"), ("nama", "Pelanggan", 150, "w"),
            ("barang", "Barang yang Diservis / Item", 220, "w"),
            ("servis", "Status Servis", 105, "w"), ("bayar", "Status Bayar", 118, "w"),
            ("tempo", "Jatuh Tempo", 85, "w"), ("total", "Total", 100, "e"),
            ("sisa", "Sisa", 100, "e")])
        fr.pack(fill="both", expand=True, padx=16, pady=6)
        self.tv.bind("<Double-1>", lambda e: self.buka())
        self.lbl = ctk.CTkLabel(self, text="", font=("Segoe UI", 13, "bold"), anchor="w")
        self.lbl.pack(fill="x", padx=18, pady=(0, 10))
        self.refresh()

    def _tgl(self, entry, diam):
        t = norm_tgl(entry.get())
        if t is None:
            if not diam:
                messagebox.showwarning("Format tanggal", "Gunakan format dd-mm-yyyy.")
            return None
        return t

    def rentang(self, hari):
        for e in (self.dari, self.sampai):
            e.delete(0, "end")
        today = datetime.date.today()
        if hari is not None:
            if hari < 0:
                awal = today.replace(day=1)
            else:
                awal = today - datetime.timedelta(days=hari)
            self.dari.insert(0, tampil_tgl(awal.strftime("%Y-%m-%d")))
            self.sampai.insert(0, tampil_tgl(today.strftime("%Y-%m-%d")))
        self.refresh()

    def reset(self):
        self.cari.delete(0, "end")
        self.f_jenis.set("Penjualan")
        self.f_bayar.set("Semua")
        self.f_servis.set("Semua")
        self.rentang(None)

    def set_bayar(self, n):
        self.f_bayar.set(n)
        self.refresh()

    def refresh(self, diam=False):
        dari = self._tgl(self.dari, diam)
        sampai = self._tgl(self.sampai, diam)
        if dari is None or sampai is None:
            return
        sv = self.f_servis.get()
        rows = daftar_faktur(self.cari.get().strip(), JENIS_MAP[self.f_jenis.get()],
                             "" if sv == "Semua" else sv, dari, sampai)

        # kartu ringkasan (mengikuti semua filter kecuali status bayar)
        agr = {n: [0, 0.0] for n in KARTU_BAYAR}
        for r in rows:
            if r["st_bayar"] == "Batal":
                continue
            for n in (r["st_bayar"], "Semua"):
                agr[n][0] += 1
                agr[n][1] += r["total"] if n == "Lunas" else max(r["sisa"], 0)
        fb = self.f_bayar.get()
        for n, b in self.kartu.items():
            jml, uang = agr[n]
            label = "Total" if n == "Lunas" else "Sisa"
            b.configure(text=f"{n}\n{jml} faktur\n{label} {rp(uang)}",
                        border_width=3 if n == fb else 0)

        tampil = [r for r in rows if fb == "Semua" or r["st_bayar"] == fb]
        kosongkan(self.tv)
        tag_map = {"Jatuh Tempo": "jt", "Masa Tenggang": "tg", "Lunas": "lunas",
                   "Batal": "batal"}
        for r in tampil:
            tag = (tag_map[r["st_bayar"]],) if r["st_bayar"] in tag_map else ()
            self.tv.insert("", "end", iid=str(r["id"]), tags=tag, values=(
                r["nomor"], JENIS_NAMA[r["jenis"]], tampil_tgl(r["tgl_efektif"]), r["nama"],
                satu_baris(r["deskripsi"] or r["ringkas"] or ""), r["status_servis"], r["st_bayar"],
                tampil_tgl(r["jatuh_tempo"]), rp(r["total"]), rp(max(r["sisa"], 0))))

        aktif = [r for r in tampil if r["st_bayar"] != "Batal"]
        tot = sum(r["total"] for r in aktif)
        dib = sum(r["dibayar"] for r in aktif)
        sisa = sum(max(r["sisa"], 0) for r in aktif)
        catatan = "   (faktur Batal tidak dihitung)" if len(aktif) != len(tampil) else ""
        self.lbl.configure(
            text=f"Ditampilkan {len(tampil)} faktur   |   Total tagihan {rp(tot)}   |   "
                 f"Sudah dibayar {rp(dib)}   |   Sisa {rp(sisa)}{catatan}")

    # ---- aksi
    def baru(self, jenis):
        FakturEditor(self, None, jenis, self.refresh)

    def buka(self):
        fid = terpilih(self.tv)
        if fid is not None:
            FakturEditor(self, fid, None, self.refresh)

    def cetak(self):
        fid = terpilih(self.tv)
        if fid is None:
            return
        cetak_faktur(self, fid)

    def ke_sj(self):
        fid = terpilih(self.tv)
        if fid is None:
            return
        sid = buat_sj_dari_faktur(fid)
        SJEditor(self, sid, lambda: None)

    def hapus(self):
        fid = terpilih(self.tv)
        if fid is not None and messagebox.askyesno(
                "Hapus faktur", "Hapus faktur ini beserta rincian dan lampirannya?"):
            hapus_faktur(fid)
            self.refresh()


# ----------------------------------------------------------------------------
# PENGATURAN USAHA
# ----------------------------------------------------------------------------
class PengaturanDialog(ctk.CTkToplevel):
    def __init__(self, master):
        super().__init__(master)
        self.title("Pengaturan Usaha")
        atur_ukuran(self, 560, 640)
        self.transient(master.winfo_toplevel())
        self.e = {}
        spec = [("nama_usaha", "Nama Usaha", "entry"), ("alamat_usaha", "Alamat", "text"),
                ("telp_usaha", "Telepon / HP", "entry"),
                ("masa_tenggang", "Masa tenggang sebelum\njatuh tempo (hari)", "entry"),
                ("kurir_list", "Daftar kurir\n(pisahkan dengan koma)", "text"),
                ("catatan_faktur", "Catatan kaki faktur\n(mis. no. rekening)", "text")]
        for i, (k, lbl, kind) in enumerate(spec):
            ctk.CTkLabel(self, text=lbl, anchor="w", justify="left").grid(
                row=i, column=0, padx=(16, 8), pady=6, sticky="nw")
            w = (ctk.CTkTextbox(self, width=320, height=70, border_width=1) if kind == "text"
                 else ctk.CTkEntry(self, width=320))
            w.grid(row=i, column=1, padx=(0, 16), pady=6, sticky="w")
            isi(w, db.get_set(k))
            self.e[k] = w
        r = len(spec)
        ctk.CTkLabel(self, text="Logo", anchor="w").grid(row=r, column=0, padx=(16, 8),
                                                         pady=6, sticky="nw")
        lf = ctk.CTkFrame(self, fg_color="transparent")
        lf.grid(row=r, column=1, sticky="w")
        tombol(lf, "Pilih Logo...", self.pilih_logo, lebar=110).pack(side="left")
        tombol(lf, "Hapus Logo", self.hapus_logo, "abu", 100).pack(side="left", padx=6)
        self.lbl_logo = ctk.CTkLabel(self, text="", width=200, height=90)
        self.lbl_logo.grid(row=r + 1, column=1, sticky="w", pady=4)
        self.tampil_logo()
        b = ctk.CTkFrame(self, fg_color="transparent")
        b.grid(row=r + 2, column=0, columnspan=2, pady=14)
        tombol(b, "Simpan", self.simpan, "hijau", 110).pack(side="left", padx=5)
        tombol(b, "Tutup", self.destroy, "abu", 90).pack(side="left", padx=5)
        self.after(150, lambda: (self.grab_set(), self.focus_force()))

    def tampil_logo(self):
        u = ambil_usaha()
        try:
            im = Image.open(u["logo"])
            im.thumbnail((200, 90))
            self._lg = ctk.CTkImage(light_image=im, dark_image=im, size=im.size)
            self.lbl_logo.configure(image=self._lg, text="")
        except Exception:
            self.lbl_logo.configure(image=ctk.CTkImage(
                Image.new("RGBA", (1, 1), (0, 0, 0, 0)), size=(1, 1)) if Image else None,
                text="(belum ada logo)")

    def pilih_logo(self):
        p = filedialog.askopenfilename(
            parent=self, filetypes=[("Gambar", "*.png *.jpg *.jpeg *.bmp *.gif *.webp")])
        if not p:
            return
        os.makedirs(LAMPIRAN_DIR, exist_ok=True)
        nama = "logo_" + uuid.uuid4().hex[:6] + os.path.splitext(p)[1].lower()
        shutil.copy2(p, os.path.join(LAMPIRAN_DIR, nama))
        lama = db.get_set("logo")
        db.set_set("logo", nama)
        if lama:
            try:
                os.remove(os.path.join(LAMPIRAN_DIR, lama))
            except OSError:
                pass
        self.tampil_logo()

    def hapus_logo(self):
        lama = db.get_set("logo")
        db.set_set("logo", "")
        if lama:
            try:
                os.remove(os.path.join(LAMPIRAN_DIR, lama))
            except OSError:
                pass
        self.tampil_logo()

    def simpan(self):
        for k, w in self.e.items():
            db.set_set(k, ambil(w))
        messagebox.showinfo("Tersimpan", "Pengaturan disimpan.", parent=self)


# ----------------------------------------------------------------------------
# APLIKASI UTAMA
# ----------------------------------------------------------------------------
class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Aplikasi Servis Elektronik")
        atur_ukuran(self, 1280, 760)
        self.minsize(900, 540)
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("Treeview", rowheight=26, font=("Segoe UI", 10))
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        side = ctk.CTkFrame(self, width=190, corner_radius=0)
        side.grid(row=0, column=0, sticky="nsew")
        side.grid_propagate(False)
        ctk.CTkLabel(side, text="SERVIS\nELEKTRONIK", font=("Segoe UI", 18, "bold")).pack(
            pady=(24, 20))
        self.area = ctk.CTkFrame(self, corner_radius=0, fg_color="transparent")
        self.area.grid(row=0, column=1, sticky="nsew")
        self.area.grid_rowconfigure(0, weight=1)
        self.area.grid_columnconfigure(0, weight=1)

        self.pages = {}
        for nama, cls in [("Beranda", PageFaktur), ("Pelanggan", PagePelanggan),
                          ("Surat Jalan / Label", PageSJ)]:
            pg = cls(self.area)
            pg.grid(row=0, column=0, sticky="nsew")
            self.pages[nama] = pg
            ctk.CTkButton(side, text=nama, height=40, anchor="w",
                          command=lambda n=nama: self.tampil(n)).pack(fill="x", padx=14, pady=4)
        ctk.CTkButton(side, text="Backup (ZIP)", height=34, fg_color="gray50",
                      hover_color="gray40", command=self.backup).pack(
            side="bottom", fill="x", padx=14, pady=(4, 16))
        ctk.CTkButton(side, text="Pengaturan Usaha", height=34, fg_color="gray50",
                      hover_color="gray40", command=lambda: PengaturanDialog(self)).pack(
            side="bottom", fill="x", padx=14, pady=4)
        self.tampil("Beranda")

    def tampil(self, nama):
        pg = self.pages[nama]
        pg.refresh()
        pg.tkraise()

    def backup(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".zip", initialfile=f"backup_servis_{datetime.date.today():%Y%m%d}.zip",
            filetypes=[("ZIP", "*.zip")])
        if not path:
            return
        tmp = os.path.join(tempfile.gettempdir(), "tmp_backup_servis.db")
        dst = sqlite3.connect(tmp)
        with dst:
            db.conn.backup(dst)
        dst.close()
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            z.write(tmp, "servis_elektronik.db")
            if os.path.isdir(LAMPIRAN_DIR):
                for fn in os.listdir(LAMPIRAN_DIR):
                    z.write(os.path.join(LAMPIRAN_DIR, fn), "lampiran/" + fn)
        os.remove(tmp)
        messagebox.showinfo("Backup", f"Backup (database + lampiran + logo) tersimpan di:\n{path}")


def main():
    global db
    os.makedirs(LAMPIRAN_DIR, exist_ok=True)
    os.makedirs(CETAK_DIR, exist_ok=True)
    db = Database(DB_FILE)
    ctk.set_appearance_mode("light")
    ctk.set_default_color_theme("blue")
    App().mainloop()


if __name__ == "__main__":
    main()
