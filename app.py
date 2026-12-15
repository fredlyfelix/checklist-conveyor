"""
Aplikasi Checklist Perawatan Mesin Conveyor Filling & Sealing — versi ONLINE
----------------------------------------------------------------------------
Data disimpan di Google Sheet dan foto di Google Drive, lewat Google Apps Script
(lihat file Code.gs). Aplikasi ini bisa dijalankan di Streamlit Community Cloud
sehingga bisa dibuka teknisi dari HP di depot mana pun.

Secrets yang dibutuhkan (Streamlit Cloud > App settings > Secrets):
    APPS_SCRIPT_URL = "https://script.google.com/macros/s/xxxx/exec"
    TOKEN = "token dari sheet Config"

    [auth]
    redirect_uri = "https://NAMA-APP.streamlit.app/oauth2callback"
    cookie_secret = "teks acak panjang"
    client_id = "....apps.googleusercontent.com"
    client_secret = "...."
    server_metadata_url = "https://accounts.google.com/.well-known/openid-configuration"

Login memakai akun Google; hanya email yang terdaftar di sheet "Users" yang bisa masuk.
"""
import base64
from datetime import date, datetime
from io import BytesIO
from pathlib import Path

import openpyxl
import pandas as pd
import requests
import streamlit as st
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from PIL import Image, ImageOps

try:  # agar foto HEIC/HEIF (iPhone) bisa dibaca
    from pillow_heif import register_heif_opener
    register_heif_opener()
except ImportError:
    pass

BASE = Path(__file__).parent
TEMPLATE = BASE / "template_checklist_conveyor.xlsx"

# ------------------------------------------------------------------ pengaturan
FOTO_WAJIB = "semua"     # "semua" = setiap item wajib foto | "NG" = hanya item NG | "tidak"
FOTO_MAKS_PX = 1024      # foto diperkecil (sisi terpanjang) agar hemat kapasitas Drive
FOTO_KUALITAS = 70       # kualitas JPEG (1-100)
HAPUS_FOTO_OK_HARI = 30  # hanya info di layar; pengaturan sebenarnya ada di Code.gs

# Pilihan posisi untuk pengguna email kantor yang tidak terdaftar di sheet Users.
# Hanya POSISI_PL yang boleh mengisi checklist harian.
POSISI_PL = "Production Leader"
POSISI_OPSI = [POSISI_PL, "Supervisor / Manager", "Barista / Crew", "Lainnya"]

NAMA_BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
              "Agustus", "September", "Oktober", "November", "Desember"]
PERIODE = {
    "harian": ("Harian", "Dail"),
    "mingguan": ("Mingguan", "Week"),
    "6bulan": ("6 Bulanan", "6 Mo"),
    "tahunan": ("Tahunan", "Year"),
}
LABEL_KE_PERIODE = {v[0]: k for k, v in PERIODE.items()}
STATUS = ["OK", "NG"]
FILL_OK = PatternFill("solid", fgColor="C6EFCE")
FILL_NG = PatternFill("solid", fgColor="FFC7CE")


# ================================================================== template
def _cari_sheet(wb, kunci):
    for ws in wb.worksheets:
        if kunci.lower() in ws.title.lower():
            return ws
    raise ValueError(f"Sheet dengan nama mengandung '{kunci}' tidak ditemukan di template.")


def _parse_sheet(ws):
    header = next(r for r in range(1, 40)
                  if str(ws.cell(r, 3).value or "").strip().lower() == "tindakan")
    items, kategori, r = [], None, header + 2
    while r < header + 200:
        a = str(ws.cell(r, 1).value or "").strip()
        b, c = ws.cell(r, 2).value, ws.cell(r, 3).value
        if a.upper() in ("PIC", "REMARKS") or (c is None and b is None):
            break
        if b:
            kategori = " ".join(str(b).split())
        if c:
            items.append({"baris": r, "kategori": kategori, "tindakan": " ".join(str(c).split())})
        r += 1
    return items


@st.cache_data
def muat_template(mtime):
    wb = openpyxl.load_workbook(TEMPLATE)
    return {p: _parse_sheet(_cari_sheet(wb, k)) for p, (_, k) in PERIODE.items()}


def items_periode(periode):
    return muat_template(TEMPLATE.stat().st_mtime)[periode]


def kunci_slot(periode, tgl: date, minggu=None):
    if periode == "harian":
        return tgl.year, tgl.month, tgl.day
    if periode == "mingguan":
        return tgl.year, tgl.month, minggu
    if periode == "6bulan":
        return tgl.year, 0, 1 if tgl.month <= 6 else 2
    return tgl.year, 0, 1


# ================================================================== backend (Apps Script)
class BackendError(Exception):
    pass


def _cfg():
    try:
        return st.secrets["APPS_SCRIPT_URL"], st.secrets["TOKEN"]
    except Exception:
        return None, None


def api(action, **kw):
    url, token = _cfg()
    try:
        r = requests.post(url, json={"token": token, "action": action, **kw}, timeout=300)
    except requests.RequestException as e:
        raise BackendError(f"Tidak bisa terhubung ke Google Sheet. Cek koneksi internet. ({e})")
    try:
        js = r.json()
    except ValueError:
        raise BackendError("Respons dari Google tidak valid. Pastikan Web App Apps Script sudah "
                           "di-deploy dengan akses 'Anyone' dan URL di Secrets benar.")
    if not js.get("ok"):
        raise BackendError(js.get("error") or "Terjadi kesalahan di Google Apps Script.")
    return js["data"]


@st.cache_data(ttl=300, show_spinner=False)
def api_depots():
    return api("depots")


@st.cache_data(ttl=60, show_spinner="Memuat data...")
def api_data(tahun, bulan=None, depot=None):
    return api("data", tahun=int(tahun), bulan=bulan, depot=depot)


@st.cache_data(ttl=60, show_spinner="Memuat temuan NG...")
def api_ng(depot=None):
    return api("ng", depot=depot)


@st.cache_data(ttl=120, show_spinner=False)
def api_cek(periode, depot, tahun, bulan, slot):
    return api("cek", periode=periode, depot=depot, tahun=tahun, bulan=bulan, slot=slot)


@st.cache_data(ttl=3600, show_spinner="Memuat foto...", max_entries=300)
def api_foto(ids: tuple):
    out = {}
    for i in range(0, len(ids), 30):
        for f in api("foto", ids=list(ids[i:i + 30])):
            if f.get("b64"):
                out[f["id"]] = base64.b64decode(f["b64"])
    return out


@st.cache_data(ttl=300, show_spinner=False)
def api_foto_inspeksi(folder):
    return api("foto_inspeksi", folder=folder)


def refresh_data():
    for f in (api_data, api_ng, api_cek, api_foto_inspeksi):
        f.clear()


def _buka(upload):
    if hasattr(upload, "seek"):
        upload.seek(0)
    return ImageOps.exif_transpose(Image.open(upload)).convert("RGB")


def foto_valid(upload):
    try:
        _buka(upload)
        return True
    except Exception:
        return False


@st.cache_data(max_entries=400, show_spinner=False)
def _thumb_bytes(data: bytes):
    try:
        img = _buka(BytesIO(data))
        img.thumbnail((240, 240))
        buf = BytesIO()
        img.save(buf, "JPEG", quality=70)
        return buf.getvalue()
    except Exception:
        return None


# ------------------------------------------------------------------ kamera belakang
KAMERA_CSS = """
.kam {display:flex; flex-direction:column; gap:.5rem; font-family:inherit;}
.kam video {width:100%; max-height:60vh; background:#000; border-radius:10px; object-fit:cover;}
.kam .baris {display:flex; gap:.5rem;}
.kam button {flex:1; padding:.75rem .5rem; border-radius:10px; border:1px solid #D9DCE1; background:#fff; color:#1F2937; font-size:1rem; font-weight:600; cursor:pointer; font-family:inherit;}
.kam button.utama {background:#C62828; color:#fff; border-color:#C62828; font-weight:600;}
.kam .info {font-size:.85rem; color:#666;}
"""

KAMERA_JS = """
export default function(component) {
    const { parentElement, setTriggerValue } = component;
    const box = document.createElement('div');
    box.className = 'kam';
    box.innerHTML = `
        <video playsinline autoplay muted></video>
        <div class="info">Membuka kamera belakang...</div>
        <div class="baris">
            <button class="utama potret" type="button"><svg width="18" height="18" viewBox="0 0 24 24" fill="currentColor" style="vertical-align:-3px;margin-right:6px"><path d="M9 3 7.2 5H4a2 2 0 0 0-2 2v11a2 2 0 0 0 2 2h16a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-3.2L15 3H9zm3 5a5 5 0 1 1 0 10 5 5 0 0 1 0-10zm0 2a3 3 0 1 0 0 6 3 3 0 0 0 0-6z"/></svg>Potret</button>
            <button class="ganti" type="button"><svg width="18" height="18" viewBox="0 0 24 24" fill="currentColor" style="vertical-align:-3px;margin-right:6px"><path d="M12 4V1L8 5l4 4V6a6 6 0 0 1 6 6h2a8 8 0 0 0-8-8zm-6 8H4a8 8 0 0 0 8 8v3l4-4-4-4v3a6 6 0 0 1-6-6z"/></svg>Ganti kamera</button>
        </div>`;
    parentElement.appendChild(box);
    const video = box.querySelector('video');
    const info = box.querySelector('.info');
    let arah = 'environment';
    let stream = null;

    async function mulai() {
        if (stream) stream.getTracks().forEach(t => t.stop());
        try {
            stream = await navigator.mediaDevices.getUserMedia({
                audio: false,
                video: { facingMode: { ideal: arah }, width: { ideal: 1920 }, height: { ideal: 1080 } }
            });
            video.srcObject = stream;
            info.textContent = arah === 'environment' ? 'Kamera belakang aktif' : 'Kamera depan aktif';
        } catch (e) {
            info.textContent = 'Kamera tidak bisa dibuka: ' + e.message +
                '. Izinkan akses kamera di browser, atau pakai tombol Upload.';
        }
    }

    box.querySelector('.ganti').onclick = () => {
        arah = arah === 'environment' ? 'user' : 'environment';
        mulai();
    };
    box.querySelector('.potret').onclick = () => {
        if (!video.videoWidth) return;
        const c = document.createElement('canvas');
        c.width = video.videoWidth;
        c.height = video.videoHeight;
        c.getContext('2d').drawImage(video, 0, 0);
        info.textContent = 'Menyimpan foto...';
        setTriggerValue('foto', c.toDataURL('image/jpeg', 0.85));
    };
    mulai();
    return () => { if (stream) stream.getTracks().forEach(t => t.stop()); };
}
"""

_kamera = st.components.v2.component("checklist_kamera_belakang", css=KAMERA_CSS, js=KAMERA_JS)


def kamera_belakang(key):
    """Kamera di dalam halaman, default kamera belakang. Return bytes JPEG atau None."""
    hasil = _kamera(key=key, on_foto_change=lambda: None)
    data = getattr(hasil, "foto", None)
    if data and "," in data:
        return base64.b64decode(data.split(",", 1)[1])
    return None


def kompres_foto(upload):
    img = _buka(upload)
    img.thumbnail((FOTO_MAKS_PX, FOTO_MAKS_PX))
    buf = BytesIO()
    img.save(buf, "JPEG", quality=FOTO_KUALITAS, optimize=True)
    return base64.b64encode(buf.getvalue()).decode()


def ke_df(rows, ng_rows=()):
    """Ubah data per checklist menjadi tabel per item."""
    ket = {(n["inspeksi_id"], n["kategori"], n["tindakan"]): n["keterangan"] for n in ng_rows}
    rec = []
    for r in rows:
        for label, stt in r["items"].items():
            kat, tin = label.split(" | ", 1)
            rec.append({"inspeksi_id": r["id"], "periode": r["periode"], "depot": r["depot"],
                        "tanggal": str(r["tanggal"])[:10], "slot": int(r["slot"]),
                        "teknisi": r["teknisi"], "catatan": r["catatan"], "kategori": kat,
                        "tindakan": tin, "status": stt, "keterangan": ket.get((r["id"], kat, tin), "")})
    cols = ["inspeksi_id", "periode", "depot", "tanggal", "slot", "teknisi", "catatan",
            "kategori", "tindakan", "status", "keterangan"]
    return pd.DataFrame(rec, columns=cols)


# ================================================================== pengguna
def user():
    return st.session_state.get("user")


CEK_ULANG_MENIT = 10   # akses dicek ulang ke sheet Users setiap 10 menit


def _auth_siap():
    try:
        return bool(st.secrets["auth"]["client_id"])
    except Exception:
        return False


def pastikan_user():
    """Cocokkan email Google yang login dengan sheet Users. Return True jika boleh masuk."""
    if not st.user.is_logged_in:
        st.session_state.pop("user", None)
        return False
    email = str(st.user.get("email") or "").strip().lower()
    if st.user.get("email_verified") is False:
        st.session_state["login_error"] = "Email Google ini belum terverifikasi."
        return False
    u = st.session_state.get("user")
    segar = u and u.get("email") == email and \
        (datetime.now() - st.session_state.get("user_dicek", datetime.min)).total_seconds() < CEK_ULANG_MENIT * 60
    if segar:
        return True
    try:
        u = api("login", email=email, nama=str(st.user.get("name") or ""))
        if u.get("role") == "produksi":
            # PL sering berpindah depot: selalu pilih sendiri (tidak pernah dikunci)
            u["depot"] = st.session_state.get("depot_produksi") or st.query_params.get("depot", "")
        st.session_state["user"] = u
        st.session_state["user_dicek"] = datetime.now()
        st.session_state.pop("login_error", None)
        return True
    except BackendError as e:
        st.session_state.pop("user", None)
        st.session_state["login_error"] = str(e)
        return False


def keluar():
    st.session_state.clear()
    st.logout()


def is_admin():
    return (user() or {}).get("role") == "admin"


def is_produksi():
    return (user() or {}).get("role") == "produksi"


def boleh_tandai_selesai():
    """Hanya teknisi (depotnya sendiri) dan admin yang boleh menutup NG."""
    return (user() or {}).get("role") in ("teknisi", "admin")


def periode_boleh():
    """Produksi leader: harian. Teknisi: mingguan, 6 bulanan, tahunan. Admin: semua."""
    role = (user() or {}).get("role")
    if role == "produksi":
        return ["harian"]
    if role == "teknisi":
        return ["mingguan", "6bulan", "tahunan"]
    return list(PERIODE)


INGAT_JS = """
export default function(component) {
    const { data, setStateValue } = component;
    const K = 'checklist_conveyor_depot_terakhir';
    try { if (data && data.simpan) localStorage.setItem(K, data.simpan); } catch (e) {}
    let v = '';
    try { v = localStorage.getItem(K) || ''; } catch (e) {}
    setStateValue('terakhir', v);
}
"""
_ingat = st.components.v2.component("checklist_ingat_depot", js=INGAT_JS)


def depot_terakhir_di_hp():
    """Depot terakhir yang dipakai di HP ini (disimpan di browser)."""
    hasil = _ingat(key="ingat_depot_baca", data={}, on_terakhir_change=lambda: None)
    return getattr(hasil, "terakhir", None) or ""


def simpan_depot_di_hp(depot):
    _ingat(key=f"ingat_depot_tulis_{depot}", data={"simpan": depot}, on_terakhir_change=lambda: None)


@st.dialog("Konfirmasi depot", icon=":material/location_on:")
def dialog_konfirmasi_depot(pilih, terakhir):
    if terakhir and terakhir != pilih:
        st.warning(f"Biasanya Anda mengisi di **{terakhir}**.  \nYakin hari ini di **{pilih}**?",
                   icon=":material/warning:")
    st.markdown(f"Posisi: **{POSISI_PL}**  \nAnda bertugas di depot ini hari ini?")
    st.markdown(f'<div style="font-size:1.6rem;font-weight:700;color:#B71C1C;text-align:center;'
                f'padding:.6rem;border:2px solid #C62828;border-radius:12px;margin:.4rem 0 1rem">'
                f'{pilih}</div>', unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    if c1.button("Ya, benar", type="primary", width="stretch", icon=":material/check:"):
        st.session_state["depot_produksi"] = pilih
        st.session_state["user"]["depot"] = pilih
        st.session_state["posisi"] = POSISI_PL
        st.query_params["depot"] = pilih   # tetap ingat walau halaman di-refresh
        st.query_params["posisi"] = "pl"
        st.rerun()
    if c2.button("Pilih ulang", width="stretch", icon=":material/undo:"):
        st.rerun()


def halaman_pilih_depot():
    _, tengah, _ = st.columns([1, 1.6, 1])
    with tengah:
        banner("📍 Pilih depot", f"Halo {user()['nama']}, di depot mana Anda bertugas hari ini?")
        depots = api_depots()
        if not depots:
            st.error("Daftar depot belum diisi admin (sheet Depot).")
            return
        terakhir = depot_terakhir_di_hp()
        idx = depots.index(terakhir) if terakhir in depots else None
        pilih = st.selectbox("Depot", depots, index=idx, placeholder="Ketik atau pilih nama depot")
        if terakhir in depots:
            st.caption(f"Terakhir dipakai di HP ini: **{terakhir}**")
        posisi = st.radio("Posisi Anda", POSISI_OPSI, key="pilih_posisi",
                          index=0 if st.session_state.get("posisi") == POSISI_PL else None)
        bukan_pl = posisi is not None and posisi != POSISI_PL
        if bukan_pl:
            st.error(f"Checklist harian hanya diisi oleh **{POSISI_PL}**. Jika Anda teknisi, minta admin "
                     "mendaftarkan email Anda di daftar pengguna.", icon=":material/block:")
            st.button("Keluar", on_click=keluar, width="stretch", icon=":material/logout:")
            return
        if st.button("Lanjut", type="primary", width="stretch", icon=":material/arrow_forward:",
                     disabled=pilih is None or posisi is None):
            dialog_konfirmasi_depot(pilih, terakhir if terakhir in depots else "")
        st.caption("Depot bisa diganti lewat tombol *Ganti depot* di menu samping.")


def ganti_depot():
    st.session_state.pop("depot_produksi", None)
    st.query_params.pop("depot", None)
    if st.session_state.get("user"):
        st.session_state["user"]["depot"] = ""


def pilih_depot(container, key, boleh_semua=True):
    """Admin memilih depot; teknisi otomatis depotnya sendiri. Return None = semua depot."""
    if not is_admin():
        container.text_input("Depot", value=user()["depot"], disabled=True, key=f"{key}_fix")
        return user()["depot"]
    depots = api_depots()
    opsi = (["Semua depot"] if boleh_semua else []) + depots
    pilih = container.selectbox("Depot", opsi, key=key)
    return None if pilih == "Semua depot" else pilih


def pilih_bulan(c_tahun, c_bulan, key):
    hari_ini = date.today()
    tahun = c_tahun.number_input("Tahun", 2020, 2100, hari_ini.year, step=1, key=f"{key}_th")
    bulan = c_bulan.selectbox("Bulan", range(1, 13), index=hari_ini.month - 1, key=f"{key}_bl",
                              format_func=lambda b: NAMA_BULAN[b - 1])
    return int(tahun), int(bulan)


# ================================================================== export Excel
def _tulis_status(cell, status, keterangan=None):
    cell.value = status
    cell.fill = FILL_NG if status == "NG" else FILL_OK
    cell.font = Font(bold=status == "NG", color="9C0006" if status == "NG" else "006100", size=9)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    if keterangan:
        cell.comment = Comment(keterangan, "Checklist App", width=220, height=80)


def export_excel(depot, tahun, bulan, df):
    wb = openpyxl.load_workbook(TEMPLATE)
    nama_bulan = f"{NAMA_BULAN[bulan - 1]} {tahun}"
    for periode, (_, kunci) in PERIODE.items():
        ws = _cari_sheet(wb, kunci)
        peta = {(it["kategori"], it["tindakan"]): it["baris"] for it in items_periode(periode)}
        for r in range(1, 9):
            v = str(ws.cell(r, 2).value or "")
            if v.startswith("Depot"):
                ws.cell(r, 2).value = f"Depot : {depot}"
            elif v.startswith("Bulan"):
                ws.cell(r, 2).value = (f"Bulan : {nama_bulan}" if periode in ("harian", "mingguan")
                                       else f"Tahun : {tahun}")
            elif v.startswith("Tahun"):
                ws.cell(r, 2).value = f"Tahun : {tahun}"
        if periode == "6bulan":
            for col in range(4, 8):
                if "Semester 2" in str(ws.cell(9, col).value or ""):
                    ws.cell(9, col).value = "Semester 2 (Jul - Des)"

        sub = df[df["periode"] == periode]
        teknisi_set = []
        for _, r in sub.iterrows():
            baris = peta.get((r["kategori"], r["tindakan"]))
            if baris is None:
                continue
            ket = r["keterangan"] or None
            if periode in ("harian", "mingguan"):
                _tulis_status(ws.cell(baris, 3 + r["slot"]), r["status"], ket)
            elif periode == "6bulan":
                kol = 4 if r["slot"] == 1 else 6
                _tulis_status(ws.cell(baris, kol), r["status"])
                ws.cell(baris, kol + 1).value = ket
                ws.cell(baris, kol + 1).alignment = Alignment(wrap_text=True, vertical="center")
            else:
                _tulis_status(ws.cell(baris, 4), r["status"], ket)
            if r["teknisi"] not in teknisi_set:
                teknisi_set.append(r["teknisi"])

        if periode == "harian":
            pic_row = next((rr for rr in range(1, 80)
                            if str(ws.cell(rr, 1).value or "").strip().upper() == "PIC"), None)
            if pic_row:
                for slot, g in sub.groupby("slot"):
                    cell = ws.cell(pic_row, 3 + int(slot))
                    cell.value = g["teknisi"].iloc[0]
                    cell.alignment = Alignment(text_rotation=90, horizontal="center",
                                               vertical="center", wrap_text=True)
                    cell.font = Font(size=8)
        elif teknisi_set:
            for rr in range(1, 9):
                if str(ws.cell(rr, 2).value or "").startswith("PIC"):
                    ws.cell(rr, 2).value = f"PIC : Teknisi ({', '.join(teknisi_set)})"

        if periode == "mingguan":
            rem = next((rr for rr in range(1, 80)
                        if str(ws.cell(rr, 1).value or "").strip().upper() == "REMARKS"), None)
            if rem:
                cat = sub.drop_duplicates("slot")
                teks = "; ".join(f"Mg {int(x.slot)}: {x.catatan}" for x in cat.itertuples() if x.catatan)
                if teks:
                    ws.cell(rem, 4).value = teks
                    ws.cell(rem, 4).alignment = Alignment(wrap_text=True, vertical="top")
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ================================================================== tampilan
CSS = """
<style>
.block-container {padding-top: 2.6rem; max-width: 1200px;}
/* header merah */
.banner {background: linear-gradient(120deg,#B71C1C 0%,#D32F2F 55%,#F4511E 100%);
         color:white; padding:1rem 1.3rem; border-radius:16px; margin-bottom:1rem;
         box-shadow:0 6px 18px rgba(183,28,28,.18);}
.banner h2 {color:white; margin:0; font-size:1.45rem; font-weight:700; letter-spacing:.2px;}
.banner p {margin:.15rem 0 0; opacity:.92; font-size:.92rem;}
/* kartu angka */
.kartu {border-radius:14px; padding:.9rem 1rem; color:white; height:100%; margin-bottom:.6rem;
        box-shadow:0 3px 10px rgba(0,0,0,.08);}
.kartu .judul {font-size:.82rem; opacity:.92;}
.kartu .nilai {font-size:1.6rem; font-weight:700; margin-top:.1rem;}
.kartu .sub {font-size:.78rem; opacity:.92;}
.hijau {background:#2E7D32;} .merah {background:#C62828;} .abu {background:#607D8B;}
.biru {background:#1E63B5;} .oranye {background:#E8710A;}
/* blok kategori & kotak bergaris tampil sebagai kartu putih */
div[data-testid="stExpander"] details, div[data-testid="stVerticalBlockBorderWrapper"] {
    background:#FFFFFF; border-radius:14px !important; box-shadow:0 2px 8px rgba(17,24,39,.05);}
div[data-testid="stExpander"] summary {font-size:1rem; padding-top:.8rem; padding-bottom:.8rem;}
.item-teks {font-size:.98rem; font-weight:600; color:#1F2937; padding-top:.3rem; line-height:1.35;}
/* tombol lebih nyaman disentuh di HP */
div[data-testid="stButton"] button, div[data-testid="stDownloadButton"] button,
div[data-testid="stPopover"] button {min-height:2.75rem; font-weight:600;}
div[data-testid="stButtonGroup"] button {min-height:2.6rem; min-width:4.6rem; font-weight:600;}
div[data-testid="stFileUploaderDropzone"] {background:#FAFBFC; padding:.6rem .8rem;}
@media (max-width: 640px) {
  .block-container {padding-left:.8rem; padding-right:.8rem; padding-top:3.4rem;}
  .banner {padding:.85rem 1rem; border-radius:14px;}
  .banner h2 {font-size:1.25rem;}
  .banner p {font-size:.85rem;}
}
</style>
"""


def banner(judul, sub=""):
    st.markdown(f'<div class="banner"><h2>{judul}</h2><p>{sub}</p></div>', unsafe_allow_html=True)


def kartu(col, judul, nilai, sub="", warna="biru"):
    col.markdown(f'<div class="kartu {warna}"><div class="judul">{judul}</div>'
                 f'<div class="nilai">{nilai}</div><div class="sub">{sub}</div></div>',
                 unsafe_allow_html=True)


def umur_hari(tgl):
    try:
        return (date.today() - date.fromisoformat(str(tgl)[:10])).days
    except ValueError:
        return 0


# ================================================================== halaman: login
def halaman_login():
    _, tengah, _ = st.columns([1, 1.4, 1])
    with tengah:
        banner("🛠️ Checklist Perawatan", "Mesin Conveyor Filling & Sealing")
        if st.user.is_logged_in:
            st.error(st.session_state.get("login_error") or "Akses ditolak.", icon="🚫")
            st.caption(f"Anda masuk sebagai **{st.user.get('email', '-')}**. Jika ini akun yang salah, "
                       "keluar lalu masuk dengan akun Google yang didaftarkan.")
            st.button("Keluar / ganti akun", on_click=keluar, width="stretch")
        else:
            st.markdown("Masuk memakai **akun Google** (Gmail pribadi) yang sudah didaftarkan oleh admin.")
            st.button("Masuk dengan Google", on_click=st.login, type="primary", width="stretch",
                      icon=":material/login:")
            st.caption("Hanya email yang terdaftar di daftar pengguna yang bisa membuka aplikasi ini.")


# ================================================================== halaman: dashboard
def halaman_dashboard():
    banner("🏠 Dashboard", "Pantau kepatuhan checklist dan temuan NG di seluruh depot")
    c1, c2, c3 = st.columns([2, 1, 1])
    depot = pilih_depot(c1, "dash_depot")
    tahun, bulan = pilih_bulan(c2, c3, "dash")
    rows = api_data(tahun, bulan, depot)
    ng_all = api_ng(depot)
    depots = [depot] if depot else api_depots()
    hari_ini = date.today()

    harian = [r for r in rows if r["periode"] == "harian"]
    sudah = {r["depot"] for r in harian if str(r["tanggal"])[:10] == str(hari_ini)}
    ng_open = [n for n in ng_all if n["status"] == "Open"]
    ng_lama = [n for n in ng_open if umur_hari(n["tanggal"]) > 7]
    bln = f"{tahun}-{bulan:02d}"
    selesai_bln = [n for n in ng_all if n["status"] == "Selesai" and str(n["tgl_selesai"])[:7] == bln]
    durasi = [umur_hari(n["tanggal"]) - umur_hari(str(n["tgl_selesai"])[:10])
              for n in ng_all if n["status"] == "Selesai" and n["tgl_selesai"]]

    k = st.columns(4)
    kartu(k[0], "Checklist harian hari ini", f"{len(sudah)} / {len(depots)}", "depot sudah mengisi",
          "hijau" if len(sudah) == len(depots) else "oranye")
    kartu(k[1], "NG belum diperbaiki", len(ng_open), f"{len(ng_lama)} temuan lebih dari 7 hari",
          "merah" if ng_open else "hijau")
    kartu(k[2], f"NG selesai {NAMA_BULAN[bulan-1]}", len(selesai_bln), "sudah ditandai selesai", "biru")
    kartu(k[3], "Rata-rata waktu perbaikan",
          f"{sum(durasi) / len(durasi):.1f} hari" if durasi else "-", "sejak NG ditemukan", "abu")

    if ng_open:
        st.page_link(st.session_state["_halaman_ng"], label=f"Lihat & tandai {len(ng_open)} NG yang belum diperbaiki",
                     icon=":material/build:")

    st.markdown("&nbsp;")
    g1, g2 = st.columns(2)
    with g1:
        if depot is None:
            st.markdown("##### 🔴 NG belum diperbaiki per depot")
            if ng_open:
                s = pd.Series([n["depot"] for n in ng_open]).value_counts().sort_values()
                st.bar_chart(s, color="#C62828", horizontal=True, height=max(220, 28 * len(s)))
            else:
                st.success("Tidak ada NG terbuka 🎉")
        else:
            st.markdown("##### 🔴 NG belum diperbaiki per kategori")
            if ng_open:
                s = pd.Series([n["kategori"] for n in ng_open]).value_counts().sort_values()
                st.bar_chart(s, color="#C62828", horizontal=True)
            else:
                st.success("Tidak ada NG terbuka 🎉")
    with g2:
        st.markdown("##### ⏱️ Umur NG yang belum diperbaiki")
        if ng_open:
            kel = ["0–2 hari", "3–7 hari", "> 7 hari"]
            u = [kel[0] if umur_hari(n["tanggal"]) <= 2 else kel[1] if umur_hari(n["tanggal"]) <= 7
                 else kel[2] for n in ng_open]
            s = pd.Series(u).value_counts().reindex(kel, fill_value=0)
            st.bar_chart(pd.DataFrame({"Jumlah": s.values}, index=pd.Index(kel, name="Umur")),
                         color="#EF6C00")
        else:
            st.caption("—")

    df = ke_df(rows)
    g3, g4 = st.columns(2)
    with g3:
        st.markdown(f"##### 📈 Temuan NG per hari — {NAMA_BULAN[bulan-1]} {tahun}")
        ng_bln = df[df.status == "NG"]
        if ng_bln.empty:
            st.success("Tidak ada temuan NG bulan ini 🎉")
        else:
            hari_bulan = pd.Period(bln).days_in_month
            s = ng_bln.groupby(ng_bln.tanggal.str[8:10].astype(int)).size()
            s = s.reindex(range(1, hari_bulan + 1), fill_value=0)
            st.bar_chart(pd.DataFrame({"NG": s.values}, index=pd.Index(s.index, name="Tanggal")),
                         color="#C62828")
    with g4:
        st.markdown("##### 🧩 Temuan NG per kategori (bulan ini)")
        if df[df.status == "NG"].empty:
            st.caption("—")
        else:
            st.bar_chart(df[df.status == "NG"].kategori.value_counts().sort_values(),
                         color="#B71C1C", horizontal=True)

    # peta kepatuhan depot x hari
    st.markdown(f"##### 🗓️ Peta checklist harian — {NAMA_BULAN[bulan-1]} {tahun}")
    st.caption("✓ hijau = semua OK · NG merah = ada temuan NG · kosong = belum diisi")
    hari_bulan = pd.Period(bln).days_in_month
    peta = pd.DataFrame("", index=pd.Index(depots, name="Depot"),
                        columns=[str(d) for d in range(1, hari_bulan + 1)])
    for r in harian:
        if r["depot"] in peta.index:
            peta.loc[r["depot"], str(int(r["slot"]))] = "NG" if r["n_ng"] else "✓"
    terisi = (peta != "").sum(axis=1)
    batas = hari_ini.day if (tahun, bulan) == (hari_ini.year, hari_ini.month) else hari_bulan
    peta.insert(0, "Kepatuhan", (terisi / max(batas, 1) * 100).clip(upper=100).round().astype(int).astype(str) + "%")

    def warna(v):
        if v == "NG":
            return "background-color:#FFC7CE;color:#9C0006;font-weight:bold;text-align:center"
        if v == "✓":
            return "background-color:#C6EFCE;color:#006100;text-align:center"
        return ""
    st.dataframe(peta.style.map(warna), width="stretch", height=min(60 + 35 * len(peta), 600))

    if depot is None:
        belum = [d for d in depots if d not in sudah]
        if belum:
            with st.expander(f"⏳ {len(belum)} depot belum mengisi checklist harian hari ini"):
                st.write(", ".join(belum))

    if ng_open:
        st.markdown("##### ⚠️ NG terlama yang belum diperbaiki")
        top = sorted(ng_open, key=lambda n: str(n["tanggal"]))[:10]
        st.dataframe(pd.DataFrame([{
            "Umur (hari)": umur_hari(n["tanggal"]), "Depot": n["depot"], "Tanggal": str(n["tanggal"])[:10],
            "Kategori": n["kategori"], "Tindakan": n["tindakan"], "Keterangan": n["keterangan"],
            "Teknisi": n["teknisi"]} for n in top]), hide_index=True, width="stretch")


# ================================================================== halaman: isi checklist
def status_periode(depot, tgl, minggu=None):
    """Checklist yang sudah tersimpan untuk tanggal ini, per periode (None = belum diisi)."""
    rows = api_data(tgl.year, tgl.month, depot) if depot else []
    minggu = minggu or min((tgl.day - 1) // 7 + 1, 4)
    out = {}
    for p in PERIODE:
        _, bl, sl = kunci_slot(p, tgl, minggu)
        out[p] = next((r for r in rows if r["periode"] == p and int(r["slot"]) == sl
                       and (p in ("6bulan", "tahunan") or int(r["bulan"]) == bl)), None)
    return out


def kartu_sudah_diisi(r, judul, info):
    jam = str(r.get("disimpan") or "")[11:16]
    ng = [lbl.split(" | ", 1)[1] for lbl, v in r["items"].items() if v == "NG"]
    warna = "#2E7D32"
    daftar_ng = "".join(f"<li>{x}</li>" for x in ng)
    st.markdown(f"""
    <div style="background:{warna};color:white;border-radius:14px;padding:1.1rem 1.3rem;margin:.6rem 0">
      <div style="font-size:1.35rem;font-weight:700">✅ Checklist {judul} SUDAH DIISI</div>
      <div style="opacity:.95;margin-top:.2rem">{info}</div>
      <div style="margin-top:.6rem;font-size:1rem">👷 {r['teknisi']} · 📅 {str(r['tanggal'])[:10]}
        {('· 🕑 pukul ' + jam) if jam else ''}</div>
      <div style="margin-top:.3rem;font-size:1.05rem;font-weight:600">
        {int(r['n_ok'])} OK · {int(r['n_ng'])} NG</div>
      {f'<div style="margin-top:.6rem;background:#fff;color:#B71C1C;border-radius:10px;padding:.5rem .8rem">'
       f'<b>🔴 {len(ng)} item NG:</b><ul style="margin:.2rem 0 0 1.1rem">{daftar_ng}</ul></div>'
       if ng else ''}
    </div>""", unsafe_allow_html=True)


@st.dialog("Kirim checklist?", icon=":material/send:")
def dialog_konfirmasi_kirim(depot, jenis, info):
    st.markdown(f"Checklist **{jenis}** ({info}) akan dikirim untuk depot:")
    st.markdown(f'<div style="font-size:1.6rem;font-weight:700;color:#B71C1C;text-align:center;'
                f'padding:.6rem;border:2px solid #C62828;border-radius:12px;margin:.4rem 0 1rem">'
                f'{depot}</div>', unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    if c1.button("Ya, kirim", type="primary", width="stretch", icon=":material/send:"):
        st.session_state["kirim_dikonfirmasi"] = True
        st.rerun()
    if c2.button("Batal", width="stretch", icon=":material/close:"):
        st.rerun()


def halaman_isi():
    banner("📝 Isi Checklist", "Checklist perawatan mesin Conveyor Filling & Sealing")
    # status pengisian untuk tanggal & depot yang sedang dipilih (untuk tanda ✅ / ⏳)
    depot_aktif = user()["depot"] if not is_admin() else st.session_state.get("isi_depot")
    if is_admin() and not depot_aktif:
        depot_aktif = (api_depots() or [None])[0]
    tgl_aktif = st.session_state.get("h_tgl", date.today())
    status = status_periode(depot_aktif, tgl_aktif, st.session_state.get("h_minggu"))
    opsi_periode = periode_boleh()
    if st.session_state.get("pilih_periode") not in opsi_periode:
        st.session_state.pop("pilih_periode", None)
    periode = st.segmented_control(
        "Jenis checklist", opsi_periode, default=opsi_periode[0], key="pilih_periode",
        format_func=lambda p: PERIODE[p][0] + (" ✅" if status.get(p) else " ⏳")) or opsi_periode[0]
    st.caption("✅ sudah diisi · ⏳ belum diisi (untuk tanggal yang dipilih)")
    area_status = st.container()   # kartu "sudah diisi" tampil di sini, tepat di bawah pilihan periode

    baru_simpan = "pesan" in st.session_state
    if baru_simpan:
        tipe, teks = st.session_state.pop("pesan")
        (st.success if tipe == "ok" else st.warning)(teks, icon="✅" if tipe == "ok" else "⚠️")

    if is_produksi():
        simpan_depot_di_hp(user()["depot"])
        st.markdown(f'<div style="background:#FFF4F4;border:2px solid #C62828;border-radius:14px;'
                    f'padding:.7rem 1rem;margin:.3rem 0 .8rem;text-align:center">'
                    f'<div style="font-size:.85rem;color:#7F1D1D">Anda mengisi checklist untuk</div>'
                    f'<div style="font-size:1.5rem;font-weight:700;color:#B71C1C">📍 {user()["depot"]}</div>'
                    f'</div>', unsafe_allow_html=True)
        if not user().get("depot_terkunci"):
            st.button("Bukan depot ini? Ganti depot", on_click=ganti_depot, icon=":material/swap_horiz:")
    with st.container(border=True):
        c1, c2, c3, c4 = st.columns(4)
        depot = pilih_depot(c1, "isi_depot", boleh_semua=False)
        tgl = c2.date_input("Tanggal pengisian", value=date.today(), key="h_tgl",
                            format="DD/MM/YYYY", max_value=date.today())
        c3.text_input("PIC", value=user()["nama"], disabled=True)
        minggu = None
        if periode == "mingguan":
            minggu = c4.selectbox("Minggu ke-", [1, 2, 3, 4], index=min((tgl.day - 1) // 7, 3), key="h_minggu")
        tahun, bulan, slot = kunci_slot(periode, tgl, minggu)
        info = {
            "harian": f"Hari ke-{slot}, {NAMA_BULAN[tgl.month - 1]} {tahun}",
            "mingguan": f"Minggu ke-{slot}, {NAMA_BULAN[tgl.month - 1]} {tahun}",
            "6bulan": f"Semester {slot} ({'Jan–Jun' if slot == 1 else 'Jul–Des'}) {tahun}",
            "tahunan": f"Overhaul tahun {tahun}",
        }[periode]
        if periode != "mingguan":
            c4.text_input("Tercatat di kolom", value=info, disabled=True)

    sudah = status_periode(depot, tgl, minggu)[periode]
    kunci_revisi = f"revisi_{periode}_{depot}_{tahun}_{bulan}_{slot}"
    if sudah and not st.session_state.get(kunci_revisi):
        with area_status:
            kartu_sudah_diisi(sudah, PERIODE[periode][0], info)
            if int(sudah["n_ng"]):
                st.page_link(st.session_state["_halaman_ng"], label="Lihat & tindak lanjuti item NG", icon=":material/build:")
            st.caption("Checklist ini sudah dikirim, tidak perlu diisi lagi. Untuk mengisi tanggal lain, ubah "
                       "**Tanggal pengisian** di bawah. Jika ada kesalahan, tekan *Isi ulang*.")
            if st.button("Isi ulang (ganti data lama)", icon=":material/edit:"):
                st.session_state[kunci_revisi] = True
                st.rerun()
        return
    if sudah:
        area_status.warning("**Mode isi ulang.** Menyimpan akan **menggantikan** data & foto yang sudah dikirim "
                   f"oleh {sudah['teknisi']}.", icon="✏️")
        if area_status.button("Batal isi ulang"):
            st.session_state.pop(kunci_revisi, None)
            st.rerun()

    items = items_periode(periode)
    nonce = st.session_state.setdefault("nonce", 0)   # diganti setiap simpan/reset agar form benar-benar kosong
    keys = [f"{periode}_s_{i}_{nonce}" for i in range(len(items))]
    fkeys = [f"{periode}_f_{i}_{nonce}" for i in range(len(items))]

    def perlu_foto(s):
        return FOTO_WAJIB == "semua" or (FOTO_WAJIB == "NG" and s == "NG")

    n_isi = sum(st.session_state.get(k) is not None for k in keys)
    n_ng = sum(st.session_state.get(k) == "NG" for k in keys)
    cams = st.session_state.setdefault(f"{periode}_kamera_{nonce}", {})   # foto dari tombol kamera

    def ada_foto(i):
        return bool(st.session_state.get(fkeys[i])) or bool(cams.get(i))

    n_foto = sum(ada_foto(i) for i in range(len(items)))
    p1, p2, p3 = st.columns([4, 1.2, 1])
    teks = f"**{n_isi} / {len(items)}** item terisi · {n_foto} item berfoto"
    if n_ng:
        teks += f" · 🔴 {n_ng} NG"
    p1.progress(n_isi / len(items), text=teks)
    if p2.button("Tandai semua OK", width="stretch", icon=":material/done_all:"):
        for k in keys:
            if st.session_state.get(k) is None:
                st.session_state[k] = "OK"
        st.rerun()
    if p3.button("Reset", width="stretch", icon=":material/restart_alt:"):
        for k in [k for k in st.session_state if k.startswith(f"{periode}_")]:
            del st.session_state[k]
        st.session_state["nonce"] = nonce + 1
        st.session_state.pop("kamera_buka", None)
        st.rerun()
    if FOTO_WAJIB != "tidak":
        st.caption(":material/photo_camera: Foto bukti wajib untuk " + ("**setiap item**" if FOTO_WAJIB == "semua" else "**item NG**")
                   + f". Foto item OK otomatis dihapus setelah {HAPUS_FOTO_OK_HARI} hari; foto NG disimpan "
                   "sampai perbaikan ditandai selesai. Pakai tombol **Ambil foto** untuk memotret langsung, "
                   "atau **Upload** untuk memilih dari galeri.")

    jawaban = []
    for kat in dict.fromkeys(it["kategori"] for it in items):
        grup = [(j, it) for j, it in enumerate(items) if it["kategori"] == kat]
        lengkap = sum(st.session_state.get(keys[j]) is not None and
                      (ada_foto(j) or not perlu_foto(st.session_state.get(keys[j])))
                      for j, _ in grup)
        ng_kat = sum(st.session_state.get(keys[j]) == "NG" for j, _ in grup)
        tanda = "🔴" if ng_kat else ("🟢" if lengkap == len(grup) else "⚪")
        with st.expander(f"{tanda} **{kat}** — {lengkap}/{len(grup)}", expanded=lengkap < len(grup) or ng_kat > 0):
            for j, it in grup:
                a, b = st.columns([5, 2])
                a.markdown(f'<div class="item-teks">{it["tindakan"]}</div>', unsafe_allow_html=True)
                s = b.segmented_control(it["tindakan"], STATUS, key=keys[j], label_visibility="collapsed",
                                        format_func=lambda v: "✅ OK" if v == "OK" else "❌ NG")
                k = ""
                if s == "NG":
                    k = st.text_input("Keterangan NG *", key=f"{periode}_k_{j}_{nonce}",
                                      placeholder="Jelaskan kondisi yang ditemukan")
                st.caption(":material/photo_camera: Foto bukti" + (" (wajib)" if perlu_foto(s) else " (opsional)"))
                f1, f2 = st.columns([2, 3])
                kode_kam = (periode, j, nonce)
                if st.session_state.get("kamera_buka") == kode_kam:
                    with f1:
                        shot = kamera_belakang(key=f"{periode}_shot_{j}_{nonce}")
                        if shot:
                            cams.setdefault(j, []).append(shot)
                            st.session_state.pop("kamera_buka", None)
                            st.rerun()
                        if st.button("Tutup kamera", key=f"{periode}_tutup_{j}_{nonce}", width="stretch",
                                     icon=":material/close:"):
                            st.session_state.pop("kamera_buka", None)
                            st.rerun()
                else:
                    if f1.button("Ambil foto", key=f"{periode}_kambtn_{j}_{nonce}", width="stretch",
                                 icon=":material/photo_camera:"):
                        st.session_state["kamera_buka"] = kode_kam
                        st.rerun()
                foto = f1.file_uploader("Upload dari galeri", accept_multiple_files=True, key=fkeys[j],
                                        label_visibility="collapsed")
                semua = list(foto or []) + [BytesIO(b) for b in cams.get(j, [])]
                thumbs = [t for t in (_thumb_bytes(f.getvalue()) for f in semua) if t]
                if thumbs:
                    f2.image(thumbs, width=110)
                    if cams.get(j) and f2.button(f"Hapus {len(cams[j])} foto kamera",
                                                 key=f"{periode}_hapuskam_{j}_{nonce}", icon=":material/delete:"):
                        cams[j] = []
                        st.rerun()
                st.markdown('<hr style="margin:.4rem 0 .6rem;border:none;border-top:1px dashed #ddd">',
                            unsafe_allow_html=True)
                jawaban.append({**it, "status": s, "keterangan": (k or "").strip(), "foto": semua})

    catatan = st.text_area("Catatan / Remarks", key=f"{periode}_catatan_{nonce}")
    tekan = st.button("Simpan Checklist", type="primary", width="stretch", icon=":material/send:")
    dikonfirmasi = st.session_state.pop("kirim_dikonfirmasi", False)
    if not (tekan or dikonfirmasi):
        return

    err = []
    belum = [j["tindakan"] for j in jawaban if j["status"] is None]
    if belum:
        err.append(f"{len(belum)} item belum dipilih OK/NG:\n- " + "\n- ".join(belum))
    ng_kosong = [j["tindakan"] for j in jawaban if j["status"] == "NG" and not j["keterangan"]]
    if ng_kosong:
        err.append("Item NG wajib diberi keterangan:\n- " + "\n- ".join(ng_kosong))
    tanpa_foto = [j["tindakan"] for j in jawaban
                  if j["status"] is not None and perlu_foto(j["status"]) and not j["foto"]]
    if tanpa_foto:
        err.append(f"{len(tanpa_foto)} item belum ada foto bukti:\n- " + "\n- ".join(tanpa_foto))
    rusak = [f"{j['tindakan']} ({getattr(f, 'name', 'foto kamera')})" for j in jawaban for f in j["foto"]
             if not foto_valid(f)]
    if rusak:
        err.append("File ini bukan foto yang bisa dibaca, hapus lalu upload ulang:\n- " + "\n- ".join(rusak))
    if err:
        for e in err:
            st.error(e)
        return
    if is_produksi() and not dikonfirmasi:
        dialog_konfirmasi_kirim(depot, PERIODE[periode][0], info)
        return

    with st.spinner("Mengirim checklist & foto ke Google Drive... (bisa 10–60 detik, jangan tutup halaman)"):
        try:
            payload = [{"kategori": j["kategori"], "tindakan": j["tindakan"], "status": j["status"],
                        "keterangan": j["keterangan"],
                        "fotos": [{"b64": kompres_foto(f), "mime": "image/jpeg"} for f in j["foto"]]}
                       for j in jawaban]
            hasil = api("simpan", periode=periode, depot=depot, tanggal=str(tgl), tahun=tahun, bulan=bulan,
                        slot=slot, teknisi=user()["nama"], catatan=catatan.strip(), items=payload)
        except BackendError as e:
            st.error(f"Gagal menyimpan: {e}")
            return
    refresh_data()
    n_ng = hasil["n_ng"]
    teks = f"Checklist {PERIODE[periode][0]} ({info}) tersimpan."
    if n_ng:
        teks += f" Ada **{n_ng} item NG** — sudah tercatat di menu Temuan NG."
    st.session_state["pesan"] = ("warn" if n_ng else "ok", teks)
    for k in [k for k in st.session_state if k.startswith(f"{periode}_")]:
        del st.session_state[k]
    st.session_state["nonce"] = nonce + 1
    st.session_state.pop("kamera_buka", None)
    st.session_state.pop(kunci_revisi, None)
    st.rerun()


# ================================================================== halaman: temuan NG
def halaman_ng():
    banner("🔧 Temuan NG", "Daftar item NG dan tindak lanjut perbaikannya")
    if "pesan_ng" in st.session_state:
        st.success(st.session_state.pop("pesan_ng"), icon="✅")
    f1, f2 = st.columns(2)
    depot = pilih_depot(f1, "ng_depot")
    data = api_ng(depot)
    kats = sorted({n["kategori"] for n in data})
    kat = f2.selectbox("Kategori", ["Semua kategori"] + kats)
    if kat != "Semua kategori":
        data = [n for n in data if n["kategori"] == kat]
    terbuka = sorted([n for n in data if n["status"] == "Open"], key=lambda n: str(n["tanggal"]))
    selesai = sorted([n for n in data if n["status"] == "Selesai"], key=lambda n: str(n["tgl_selesai"]),
                     reverse=True)

    t1, t2 = st.tabs([f"🔴 Belum diperbaiki ({len(terbuka)})", f"✅ Sudah diperbaiki ({len(selesai)})"])
    with t1:
        if not terbuka:
            st.success("Tidak ada NG yang belum diperbaiki 🎉")
        else:
            per_hal = 10
            n_hal = (len(terbuka) - 1) // per_hal + 1
            hal = st.number_input(f"Halaman (1–{n_hal})", 1, n_hal, 1) if n_hal > 1 else 1
            tampil = terbuka[(hal - 1) * per_hal: hal * per_hal]
            fotos = api_foto(tuple(i for n in tampil for i in n["foto_ids"]))
            for n in tampil:
                umur = umur_hari(n["tanggal"])
                with st.container(border=True):
                    a, b, c = st.columns([2.2, 4, 1.8])
                    imgs = [fotos[i] for i in n["foto_ids"] if i in fotos]
                    if imgs:
                        a.image(imgs, width=150)
                    else:
                        a.caption("Tidak ada foto")
                    b.markdown(f"**{n['tindakan']}**  \n{n['kategori']} · {n['periode']}")
                    b.markdown(f":red[**NG:** {n['keterangan'] or '-'}]")
                    b.caption(f"📍 {n['depot']} · 📅 {str(n['tanggal'])[:10]} · 👷 {n['teknisi']}")
                    warna = "red" if umur > 7 else "orange" if umur > 2 else "gray"
                    c.markdown(f":{warna}-badge[⏱️ {umur} hari belum diperbaiki]")
                    if not boleh_tandai_selesai():
                        c.caption("Ditandai selesai oleh teknisi depot.")
                        continue
                    with c.popover("Tandai selesai", type="primary", width="stretch", icon=":material/task_alt:"):
                        cat = st.text_area("Catatan perbaikan *", key=f"cp_{n['id']}",
                                           placeholder="Apa yang sudah diperbaiki / diganti?")
                        st.caption("⚠️ Foto NG akan **dihapus** setelah ditandai selesai.")
                        if st.button("Konfirmasi perbaikan selesai", key=f"ok_{n['id']}", type="primary"):
                            if not cat.strip():
                                st.error("Catatan perbaikan wajib diisi.")
                            else:
                                try:
                                    with st.spinner("Menyimpan..."):
                                        api("markdone", id=n["id"], oleh=user()["nama"], catatan=cat.strip())
                                    refresh_data()
                                    st.session_state["pesan_ng"] = (
                                        f"NG '{n['tindakan']}' di {n['depot']} ditandai selesai.")
                                    st.rerun()
                                except BackendError as e:
                                    st.error(str(e))
    with t2:
        if not selesai:
            st.caption("Belum ada perbaikan yang ditandai selesai.")
        else:
            st.dataframe(pd.DataFrame([{
                "Selesai": n["tgl_selesai"], "Depot": n["depot"], "Tgl NG": str(n["tanggal"])[:10],
                "Lama (hari)": umur_hari(n["tanggal"]) - umur_hari(str(n["tgl_selesai"])[:10]),
                "Kategori": n["kategori"], "Tindakan": n["tindakan"], "Keterangan NG": n["keterangan"],
                "Diperbaiki oleh": n["oleh"], "Catatan perbaikan": n["catatan_perbaikan"]}
                for n in selesai]), hide_index=True, width="stretch")


# ================================================================== halaman: rekap
def _matriks(sub, items, kolom):
    idx = pd.MultiIndex.from_tuples([(it["kategori"], it["tindakan"]) for it in items],
                                    names=["Kategori", "Tindakan"])
    m = pd.DataFrame("", index=idx, columns=kolom)
    for r in sub.itertuples():
        if (r.kategori, r.tindakan) in m.index and r.slot in kolom:
            m.loc[(r.kategori, r.tindakan), r.slot] = r.status
    m.columns = [str(c) for c in m.columns]
    return m


def _warna(v):
    if v == "NG":
        return "background-color:#FFC7CE;color:#9C0006;font-weight:bold"
    if v == "OK":
        return "background-color:#C6EFCE;color:#006100"
    return ""


def halaman_rekap():
    banner("📊 Rekap & Export", "Rekap seperti form Excel, per depot per bulan")
    c1, c2, c3 = st.columns([2, 1, 1])
    depot = pilih_depot(c1, "rk_depot", boleh_semua=False)
    tahun, bulan = pilih_bulan(c2, c3, "rk")
    rows = api_data(tahun, bulan, depot)
    df = ke_df(rows, api_ng(depot))

    hari_bulan = pd.Period(f"{tahun}-{bulan:02d}").days_in_month
    m = st.columns(3)
    kartu(m[0], "Hari terisi (harian)", f"{df[df.periode == 'harian'].slot.nunique()} / {hari_bulan}", "", "biru")
    kartu(m[1], "Minggu terisi", f"{df[df.periode == 'mingguan'].slot.nunique()} / 4", "", "abu")
    kartu(m[2], "Temuan NG", int((df.status == "NG").sum()), "bulan ini + 6 bulanan/tahunan", "merah")

    st.download_button("Download Excel (format form asli)", icon=":material/download:", data=export_excel(depot, tahun, bulan, df),
                       file_name=f"Checklist_Conveyor_{depot}_{tahun}-{bulan:02d}.xlsx".replace(" ", "_"),
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")

    kolom = {"harian": list(range(1, hari_bulan + 1)), "mingguan": [1, 2, 3, 4], "6bulan": [1, 2], "tahunan": [1]}
    for tab, p in zip(st.tabs([PERIODE[p][0] for p in PERIODE]), PERIODE):
        with tab:
            mm = _matriks(df[df.periode == p], items_periode(p), kolom[p])
            if p == "6bulan":
                mm.columns = ["Semester 1", "Semester 2"]
            elif p == "tahunan":
                mm.columns = [f"Overhaul {tahun}"]
            st.dataframe(mm.style.map(_warna), width="stretch", height=min(40 + 35 * len(mm), 800))


# ================================================================== halaman: riwayat
def _index_foto(nama):
    try:
        return int(nama.removeprefix("NG_").split("_")[0]) - 1
    except ValueError:
        return -1


def halaman_riwayat():
    banner("🗂️ Riwayat", "Detail setiap checklist beserta foto buktinya")
    c1, c2, c3 = st.columns([2, 1, 1])
    depot = pilih_depot(c1, "rw_depot")
    tahun, bulan = pilih_bulan(c2, c3, "rw")
    rows = sorted(api_data(tahun, bulan, depot), key=lambda r: str(r["disimpan"]), reverse=True)
    if not rows:
        st.info("Belum ada checklist pada periode ini.")
        return
    st.dataframe(pd.DataFrame([{
        "Periode": PERIODE[r["periode"]][0], "Depot": r["depot"], "Tanggal": str(r["tanggal"])[:10],
        "Kolom": r["slot"], "PIC": r["teknisi"], "OK": r["n_ok"], "NG": r["n_ng"],
        "Foto": "Hanya NG" if r["status_foto"] == "Foto OK dihapus" else "Lengkap",
        "Catatan": r["catatan"], "Disimpan": r["disimpan"]} for r in rows]),
        hide_index=True, width="stretch")

    label = {r["id"]: f"{PERIODE[r['periode']][0]} – {r['depot']} – {str(r['tanggal'])[:10]} – {r['teknisi']}"
             for r in rows}
    st.markdown("##### 🔍 Detail & foto bukti")
    pilih = st.selectbox("Pilih checklist", list(label), format_func=label.get)
    r = next(x for x in rows if x["id"] == pilih)
    ket = {(n["kategori"], n["tindakan"]): n for n in api_ng(r["depot"]) if n["inspeksi_id"] == r["id"]}
    files = api_foto_inspeksi(r["folder"])
    fotos = api_foto(tuple(f["id"] for f in files)) if files else {}
    per_item = {}
    for f in files:
        if f["id"] in fotos:
            per_item.setdefault(_index_foto(f["nama"]), []).append(fotos[f["id"]])
    if r["status_foto"] == "Foto OK dihapus":
        st.caption(f"ℹ️ Foto item OK sudah otomatis dihapus (lebih dari {HAPUS_FOTO_OK_HARI} hari).")

    items = items_periode(r["periode"])
    for kat in dict.fromkeys(it["kategori"] for it in items):
        with st.expander(f"**{kat}**", expanded=True):
            for i, it in enumerate(items):
                if it["kategori"] != kat:
                    continue
                stt = r["items"].get(f"{it['kategori']} | {it['tindakan']}", "-")
                a, b, c = st.columns([3, 0.8, 4])
                teks = it["tindakan"]
                n = ket.get((it["kategori"], it["tindakan"]))
                if n:
                    teks += f"  \n:red[_{n['keterangan']}_]"
                    if n["status"] == "Selesai":
                        teks += f"  \n:green[✔ Diperbaiki {n['tgl_selesai']} oleh {n['oleh']}: {n['catatan_perbaikan']}]"
                a.markdown(teks)
                b.markdown(":green-badge[OK]" if stt == "OK" else ":red-badge[NG]" if stt == "NG" else "-")
                if per_item.get(i):
                    c.image(per_item[i], width=130)
                else:
                    c.caption("— foto tidak tersedia —")

    if is_admin():
        st.markdown("##### 🗑️ Hapus checklist ini")
        yakin = st.checkbox("Saya yakin ingin menghapus checklist ini beserta foto & temuan NG-nya")
        if st.button("Hapus", disabled=not yakin, icon=":material/delete:"):
            try:
                api("hapus", periode=r["periode"], id=r["id"])
                refresh_data()
                st.success("Checklist dihapus.")
                st.rerun()
            except BackendError as e:
                st.error(str(e))


# ================================================================== main
def main():
    st.set_page_config(page_title="Checklist Conveyor", page_icon="🛠️", layout="wide")
    st.markdown(CSS, unsafe_allow_html=True)
    url, token = _cfg()
    if not url or not token:
        st.error("Aplikasi belum terhubung ke Google Sheet. Isi **APPS_SCRIPT_URL** dan **TOKEN** di Secrets "
                 "(Streamlit Cloud: App settings › Secrets; lokal: file `.streamlit/secrets.toml`).")
        st.stop()
    if not TEMPLATE.exists():
        st.error(f"File template tidak ditemukan: {TEMPLATE.name}")
        st.stop()
    if not _auth_siap():
        st.error("Login Google belum diatur. Tambahkan bagian **[auth]** (client_id, client_secret, "
                 "redirect_uri, cookie_secret, server_metadata_url) di Secrets.")
        st.stop()

    try:
        boleh = pastikan_user()
    except BackendError as e:
        st.error(f"⚠️ {e}")
        st.stop()
    if not boleh:
        halaman_login()
        return

    if is_produksi():
        depot_url = st.query_params.get("depot", "")
        if not user().get("depot") and depot_url in api_depots():
            user()["depot"] = depot_url
        if user().get("depot"):
            st.session_state["depot_produksi"] = user()["depot"]
        if st.query_params.get("posisi") == "pl":
            st.session_state["posisi"] = POSISI_PL
        if not user().get("depot") or st.session_state.get("posisi") != POSISI_PL:
            halaman_pilih_depot()
            return
        if depot_url != user()["depot"]:
            st.query_params["depot"] = user()["depot"]
        if st.query_params.get("posisi") != "pl":
            st.query_params["posisi"] = "pl"

    hal_ng = st.Page(halaman_ng, title="Temuan NG", icon=":material/build:", url_path="temuan-ng")
    st.session_state["_halaman_ng"] = hal_ng
    admin = is_admin()
    hal_isi = st.Page(halaman_isi, title="Isi Checklist", icon=":material/fact_check:", default=not admin,
                      **({"url_path": "isi"} if admin else {}))
    if is_produksi():
        halaman = [hal_isi, hal_ng]
    else:
        halaman = [
            st.Page(halaman_dashboard, title="Dashboard", icon=":material/dashboard:", default=admin,
                    **({} if admin else {"url_path": "dashboard"})),
            hal_isi, hal_ng,
            st.Page(halaman_rekap, title="Rekap & Export", icon=":material/bar_chart:", url_path="rekap"),
            st.Page(halaman_riwayat, title="Riwayat", icon=":material/history:", url_path="riwayat"),
        ]
    nav = st.navigation(halaman)
    with st.sidebar:
        st.markdown("### 🛠️ Checklist Perawatan")
        st.caption("Mesin Conveyor Filling & Sealing")
        u = user()
        peran = {"admin": "Admin · semua depot", "teknisi": "Teknisi", "produksi": "Produksi leader"}
        st.markdown(f"👤 **{u['nama']}**  \n{peran.get(u.get('role'), '')}"
                    + ("" if is_admin() else f"  \n📍 {u['depot']}"))
        st.caption(u.get("email", ""))
        if is_produksi() and not u.get("depot_terkunci"):
            st.button("Ganti depot", width="stretch", on_click=ganti_depot, icon=":material/swap_horiz:")
        b1, b2 = st.columns(2)
        if b1.button("Muat ulang", width="stretch", help="Ambil data terbaru dari Google Sheet",
                     icon=":material/refresh:"):
            refresh_data()
            api_depots.clear()
            st.rerun()
        b2.button("Keluar", width="stretch", on_click=keluar, icon=":material/logout:")
    try:
        nav.run()
    except BackendError as e:
        st.error(f"⚠️ {e}")


if __name__ == "__main__":
    main()
