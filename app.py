import io
import random
import time
import urllib.request
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import timedelta

import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from wreq import Emulation, Proxy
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

PROXY_SOURCES = [
    "https://proxmint.com/api/free-proxies?country=ID&format=txt",
    "https://cdn.jsdelivr.net/gh/proxifly/free-proxy-list@main/proxies/countries/ID/data.txt",
]


class InvalidCredentialsError(RuntimeError):
    """Raised when iPubers explicitly rejects the username/password."""


def get_status_int(resp) -> int:
    """Safely extract integer HTTP status code across wreq-python versions."""
    s = getattr(resp, "status", None)
    if s is None:
        s = getattr(resp, "status_code", 0)
    if hasattr(s, "as_int"):
        return int(s.as_int())
    return int(s)


@st.cache_data(ttl=300, show_spinner=False)
def fetch_indonesia_proxies() -> list[str]:
    """Fetch fresh Indonesian proxy URLs from Proxmint & Proxifly (cached 5 min)."""
    found: list[str] = []
    seen: set[str] = set()

    for url in PROXY_SOURCES:
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "iPubers-Scraper/1.0"})
            with urllib.request.urlopen(req, timeout=10) as resp:
                text = resp.read().decode("utf-8", errors="ignore")
            for raw in text.splitlines():
                line = raw.strip()
                if not line or line.startswith("#") or ":" not in line:
                    continue
                if "://" not in line:
                    line = f"http://{line}"
                scheme = line.split("://", 1)[0].lower()
                if scheme not in ("http", "https", "socks5", "socks5h", "socks4"):
                    continue
                if line not in seen:
                    seen.add(line)
                    found.append(line)
        except Exception:
            continue

    preferred = [p for p in found if p.startswith(("socks5://", "socks5h://", "https://", "http://"))]
    fallback = [p for p in found if p.startswith("socks4://")]
    return preferred + fallback


def make_client(proxy_url: str | None, connect_timeout_sec: int = 12) -> Client:
    kwargs = {
        "emulation": Emulation.OkHttp5,
        "connect_timeout": timedelta(seconds=connect_timeout_sec),
    }
    if proxy_url:
        kwargs["proxies"] = [Proxy.all(proxy_url)]
    return Client(**kwargs)


def probe_proxy(proxy_url: str) -> tuple[str | None, int, str]:
    """
    Test if a proxy can reach the iPubers API without sending any credentials.
    Returns (proxy_url_or_None, latency_ms, reason).
    """
    t0 = time.monotonic()
    try:
        with make_client(proxy_url, connect_timeout_sec=8) as client:
            with client.get(
                f"{BASE_URL}/Alokasi/suggest",
                headers=BASE_HEADERS,
                timeout=timedelta(seconds=10),
            ) as resp:
                code = get_status_int(resp)
                # 401/400/200/404/405 means we reached the real iPubers API (not WAF 403 or proxy auth 407)
                if 200 <= code < 500 and code not in (403, 407):
                    latency_ms = int((time.monotonic() - t0) * 1000)
                    return proxy_url, latency_ms, f"HTTP {code}"
                return None, 0, f"HTTP {code}"
    except Exception as e:
        return None, 0, type(e).__name__


def find_working_indonesia_proxies(
    max_candidates: int,
    status_box,
    target_count: int = 3,
) -> list[tuple[str, int]]:
    """
    Find up to `target_count` working Indonesian proxies in parallel before logging in
    so we have automatic backups if the first proxy drops mid-connect.
    """
    working: list[tuple[str, int]] = []
    seen_urls: set[str] = set()

    cached = st.session_state.get("last_working_proxy")
    if cached:
        status_box.write("Mengecek proxy Indonesia terakhir yang aktif...")
        hit_url, latency_ms, _ = probe_proxy(cached)
        if hit_url:
            working.append((hit_url, latency_ms))
            seen_urls.add(hit_url)
        else:
            st.session_state.pop("last_working_proxy", None)

    if len(working) >= target_count:
        return working

    status_box.write("Mengambil daftar proxy Indonesia aktif...")
    proxies = [p for p in fetch_indonesia_proxies() if p not in seen_urls]
    if not proxies:
        if working:
            return working
        raise RuntimeError("Gagal mengambil daftar proxy Indonesia. Coba lagi beberapa saat.")

    sample = random.sample(proxies, min(max_candidates, len(proxies)))
    status_box.write(
        f"Ditemukan {len(proxies)} proxy Indonesia. Mengecek {len(sample)} proxy secara paralel (tanpa kirim login)..."
    )

    reasons: Counter[str] = Counter()
    executor = ThreadPoolExecutor(max_workers=min(12, len(sample)))
    futures = [executor.submit(probe_proxy, p) for p in sample]
    first_hit_time: float | None = time.monotonic() if working else None

    try:
        for fut in as_completed(futures):
            hit_url, latency_ms, reason = fut.result()
            if hit_url is not None and hit_url not in seen_urls:
                working.append((hit_url, latency_ms))
                seen_urls.add(hit_url)
                if first_hit_time is None:
                    first_hit_time = time.monotonic()
                if len(working) >= target_count:
                    break
            else:
                reasons[reason] += 1

            # Don't stall too long waiting for extra backups once we already have a working proxy
            if first_hit_time is not None and (time.monotonic() - first_hit_time) >= 2.0:
                break
    finally:
        executor.shutdown(wait=False, cancel_futures=True)

    if working:
        working.sort(key=lambda item: item[1])
        return working

    summary = ", ".join(f"{k}: {v}" for k, v in reasons.most_common(4))
    raise RuntimeError(
        f"Tidak ada proxy Indonesia yang aktif dari {len(sample)} percobaan ({summary}). "
        "Klik ulang untuk mencoba batch proxy lain."
    )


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
        timeout=timedelta(seconds=25),
    ) as resp:
        body = None
        try:
            body = resp.json()
        except Exception:
            body = None

        if isinstance(body, dict):
            data = body.get("data") or {}
            token = data.get("accessToken")
            if token:
                nama_kios = (data.get("retailer") or {}).get("name") or username
                return token, nama_kios
            raise InvalidCredentialsError(
                body.get("statusDesc") or "Login gagal. Cek username/password."
            )

        resp.raise_for_status()
        raise RuntimeError(f"Respon login tidak dikenali (HTTP {get_status_int(resp)}).")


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


def run_export(
    username: str,
    password: str,
    tahun: int,
    proxy_mode: str,
    custom_proxy: str,
    max_candidates: int,
    status_box,
) -> tuple[str, dict[str, list[dict]]]:
    if proxy_mode == "Tanpa Proxy (Direct)":
        verified_proxies: list[tuple[str | None, int]] = [(None, 0)]
    elif proxy_mode == "Proxy Kustom":
        if not custom_proxy.strip():
            raise RuntimeError("Masukkan URL proxy kustom terlebih dahulu.")
        selected_proxy = custom_proxy.strip()
        if "://" not in selected_proxy:
            selected_proxy = f"http://{selected_proxy}"
        status_box.write("Mengecek koneksi proxy kustom...")
        hit_url, latency_ms, reason = probe_proxy(selected_proxy)
        if not hit_url:
            raise RuntimeError(f"Proxy kustom gagal menjangkau iPubers ({reason}).")
        verified_proxies = [(hit_url, latency_ms)]
    else:
        verified_proxies = find_working_indonesia_proxies(
            max_candidates=max_candidates,
            status_box=status_box,
            target_count=3,
        )
        status_box.write(
            f"Siap {len(verified_proxies)} proxy Indonesia aktif (tercepat {verified_proxies[0][1]} ms)."
        )

    last_err: Exception | None = None
    for idx, (proxy_url, latency_ms) in enumerate(verified_proxies, start=1):
        label = (
            "koneksi langsung"
            if proxy_url is None
            else f"proxy terverifikasi #{idx}/{len(verified_proxies)} ({latency_ms} ms)"
        )
        status_box.write(f"Login ke iPubers via {label}...")
        try:
            with make_client(proxy_url) as client:
                token, nama_kios = login(client, username, password)
                status_box.write(f"Berhasil login: **{nama_kios}**")
                grouped = fetch_all(client, token, tahun, status_box)
                if proxy_url is not None and proxy_mode == "Auto Proxy Indonesia (Gratis)":
                    st.session_state["last_working_proxy"] = proxy_url
                return nama_kios, grouped
        except InvalidCredentialsError:
            # Stop immediately if iPubers explicitly rejected the credentials
            raise
        except Exception as e:
            last_err = e
            if idx < len(verified_proxies):
                status_box.write(
                    f"↳ {label} putus/timeout ({type(e).__name__}), otomatis pindah ke proxy cadangan..."
                )
            continue

    if proxy_mode == "Auto Proxy Indonesia (Gratis)":
        st.session_state.pop("last_working_proxy", None)
    raise RuntimeError(f"Semua proxy cadangan gagal/timeout. Error terakhir: {last_err}")


# === UI ===
st.set_page_config(page_title="Export Alokasi iPubers", page_icon="🌾", layout="centered")
st.title("🌾 Export Alokasi iPubers ke Excel")
st.caption("Login akun kios tidak disimpan di server—hanya dipakai sesaat untuk mengunduh data.")

with st.form("login_form"):
    username = st.text_input("Username / Kode Kios", placeholder="cth. RT0000000000")
    password = st.text_input("Password iPubers", type="password")
    tahun = st.number_input("Tahun Alokasi", min_value=2024, max_value=2030, value=2026, step=1)

    with st.expander("Pengaturan Koneksi / Proxy (Opsional)"):
        proxy_mode = st.radio(
            "Mode Koneksi",
            ["Auto Proxy Indonesia (Gratis)", "Proxy Kustom", "Tanpa Proxy (Direct)"],
            index=0,
        )
        custom_proxy = st.text_input(
            "Proxy Kustom (jika memilih Proxy Kustom)",
            placeholder="cth. http://ip:port atau socks5://user:pass@ip:port",
        )
        max_candidates = st.slider(
            "Jumlah proxy yang dicek paralel",
            min_value=5,
            max_value=50,
            value=50,
        )

    submitted = st.form_submit_button("Ambil Data & Buat Excel", use_container_width=True)

if submitted:
    st.session_state.pop("last_export", None)
    if not username.strip() or not password:
        st.error("Username dan password wajib diisi.")
    else:
        try:
            with st.status("Memproses...", expanded=True) as status:
                nama_kios, grouped = run_export(
                    username=username.strip(),
                    password=password,
                    tahun=int(tahun),
                    proxy_mode=proxy_mode,
                    custom_proxy=custom_proxy,
                    max_candidates=max_candidates,
                    status_box=status,
                )

                if not grouped:
                    status.update(label="Tidak ada data ditemukan.", state="error")
                else:
                    excel_bytes = build_excel_bytes(grouped)
                    summary = ", ".join(f"{k}: {len(v)} baris" for k, v in grouped.items())
                    safe_name = "".join(c if c.isalnum() or c in "-_" else "_" for c in username.strip())
                    st.session_state["last_export"] = {
                        "nama_kios": nama_kios,
                        "summary": summary,
                        "excel_bytes": excel_bytes,
                        "file_name": f"alokasi_ipubers_{safe_name}_{int(tahun)}.xlsx",
                    }
                    status.update(label=f"Selesai! ({nama_kios})", state="complete", expanded=False)
        except Exception as e:
            st.error(f"Gagal mengambil data: {e}")

if "last_export" in st.session_state:
    exp = st.session_state["last_export"]
    st.success(f"Data siap diunduh ({exp['nama_kios']}) — {exp['summary']}")
    st.download_button(
        label="⬇️ Download Excel (.xlsx)",
        data=exp["excel_bytes"],
        file_name=exp["file_name"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
