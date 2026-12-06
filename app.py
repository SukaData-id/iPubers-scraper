import io
import time
from collections import defaultdict
from datetime import timedelta

import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from wreq import Emulation
from wreq.blocking import Client

BASE_URL = "https://ipubers.pupuk-indonesia.com/webapi"
BASE_HEADERS = {
    "App-Version": "Hortikultura-2-0 (110)",
    "Device-Model": "WayDroid x86_64 Device",
    "Ram": "16",
    "Storage": "128",
    "Device-Name": "WayDroid x86_64 Device",
    "Os-Version": "13",
    "User-Agent": "okhttp/5.3.2",
}

PUPUK_MAP = [
    ("UN46", "Urea"),
    ("NPKP", "NPK Phonska"),
    ("NPKFK", "NPK FK"),
    ("ORGR", "Organik"),
    ("ASZA", "ZA"),
]


def login(client: Client, username: str, password: str) -> tuple[str, str]:
    payload = {
        "AndroidVersion": "33",
        "AppVersion": "HORTIKULTURA-2-0",
        "applicationId": "ipubers-online",
        "DeviceId": f"ipubers-web-{username}",
        "DeviceModel": "WayDroid x86_64 Device",
        "fcmToken": "",
        "grant_type": "Password",
        "LatLong": "0.0,0.0",
        "password": password,
        "userName": username,
    }
    headers = {**BASE_HEADERS, "Authorization": "Bearer "}
    with client.post(
        f"{BASE_URL}/auth/v2/login",
        headers=headers,
        json=payload,
        timeout=timedelta(seconds=30),
    ) as resp:
        resp.raise_for_status()
        body = resp.json()

    data = body.get("data") or {}
    token = data.get("accessToken")
    if not token:
        raise RuntimeError(body.get("statusDesc") or "Login gagal. Cek username/password.")
    nama_kios = (data.get("retailer") or {}).get("name") or username
    return token, nama_kios


def get_nik_prefixes(client: Client, headers: dict) -> tuple[list[str], int]:
    with client.get(
        f"{BASE_URL}/Alokasi/suggest",
        headers=headers,
        timeout=timedelta(seconds=30),
    ) as resp:
        resp.raise_for_status()
        suggest = resp.json().get("data") or []

    prefixes = sorted({
        str(item.get("farmer_nik", ""))[:2]
        for item in suggest
        if len(str(item.get("farmer_nik", ""))) >= 2
    })
    return prefixes or ["35"], len(suggest)


def fetch_all(client: Client, token: str, tahun: int, status_box) -> dict[str, list[dict]]:
    headers = {**BASE_HEADERS, "Authorization": f"Bearer {token}"}
    prefixes, total_suggest = get_nik_prefixes(client, headers)
    status_box.write(f"Terdaftar {total_suggest} petani (prefix NIK: {', '.join(prefixes)})...")

    grouped = defaultdict(list)
    seen = set()

    for prefix in prefixes:
        page = 1
        total_page = 1
        while page <= total_page:
            query = {
                "tahun": str(tahun),
                "pageNo": str(page),
                "pageSize": "100",
                "keyword": prefix,
            }
            with client.get(
                f"{BASE_URL}/Alokasi",
                headers=headers,
                query=query,
                timeout=timedelta(seconds=30),
            ) as resp:
                resp.raise_for_status()
                payload = resp.json()

            total_page = payload.get("totalPage", 1)
            petani_list = (payload.get("data") or {}).get("petani") or []
            status_box.write(f"Mengambil prefix {prefix} — halaman {page}/{total_page}...")

            for p in petani_list:
                nik = str(p.get("nik", ""))
                komoditas = (p.get("komoditas") or "LAINNYA").strip().upper()
                poktan = p.get("kelompokTani", "")
                key = (nik, komoditas, poktan)
                if key in seen:
                    continue
                seen.add(key)

                produk_by_kode = {prod.get("kodeProduk"): prod for prod in p.get("produk", [])}
                row = {
                    "Poktan": poktan,
                    "Desa": p.get("namaDesa", ""),
                    "NIK": nik,
                    "Nama Petani": p.get("namaPetani", ""),
                    "Status": p.get("isPetani", ""),
                    "Luas Tanam": p.get("luasTanam", 0),
                }
                for kode, label in PUPUK_MAP:
                    prod = produk_by_kode.get(kode, {})
                    row[f"{label} Ditebus (Kg)"] = prod.get("totalSalur", 0)
                    row[f"{label} Sisa (Kg)"] = prod.get("totalKg", 0)

                grouped[komoditas].append(row)

            page += 1
            time.sleep(0.25)

    return grouped


def build_excel_bytes(grouped: dict[str, list[dict]]) -> bytes:
    wb = Workbook()
    wb.remove(wb.active)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")

    order = sorted(
        grouped.keys(),
        key=lambda k: (0 if k == "PADI" else 1 if k == "JAGUNG" else 2, k),
    )

    for komoditas in order:
        rows = sorted(grouped[komoditas], key=lambda r: (r["Poktan"], r["Nama Petani"]))
        ws = wb.create_sheet(title=komoditas[:31])
        headers = list(rows[0].keys())
        ws.append(headers)

        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for row in rows:
            ws.append([row[h] for h in headers])
            ws.cell(row=ws.max_row, column=3).number_format = "@"

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        for col_idx, h in enumerate(headers, start=1):
            max_len = max(len(str(h)), *(len(str(r[h])) for r in rows[:200]))
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 3, 35)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# === UI ===
st.set_page_config(page_title="Export Alokasi iPubers", page_icon="🌾", layout="centered")
st.title("🌾 Export Alokasi iPubers ke Excel")
st.caption("Login akun kios tidak disimpan di server—hanya dipakai sesaat untuk mengunduh data.")

with st.form("login_form"):
    username = st.text_input("Username / Kode Kios", placeholder="cth. RT0000102815")
    password = st.text_input("Password iPubers", type="password")
    tahun = st.number_input("Tahun Alokasi", min_value=2024, max_value=2030, value=2026, step=1)
    submitted = st.form_submit_button("Ambil Data & Buat Excel", use_container_width=True)

if submitted:
    if not username.strip() or not password:
        st.error("Username dan password wajib diisi.")
    else:
        try:
            with st.status("Memproses...", expanded=True) as status:
                with Client(
                    emulation=Emulation.OkHttp5,
                    connect_timeout=timedelta(seconds=15),
                ) as client:
                    status.write("Login ke iPubers...")
                    token, nama_kios = login(client, username.strip(), password)
                    status.write(f"Berhasil login: **{nama_kios}**")
                    grouped = fetch_all(client, token, int(tahun), status)

                if not grouped:
                    status.update(label="Tidak ada data ditemukan.", state="error")
                else:
                    excel_bytes = build_excel_bytes(grouped)
                    status.update(label=f"Selesai! ({nama_kios})", state="complete")

                    summary = ", ".join(f"{k}: {len(v)} baris" for k, v in grouped.items())
                    st.success(f"Data siap diunduh — {summary}")

                    safe_name = "".join(c if c.isalnum() or c in "-_" else "_" for c in username.strip())
                    st.download_button(
                        label="⬇️ Download Excel (.xlsx)",
                        data=excel_bytes,
                        file_name=f"alokasi_ipubers_{safe_name}_{int(tahun)}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )
        except Exception as e:
            st.error(f"Gagal mengambil data: {e}")
