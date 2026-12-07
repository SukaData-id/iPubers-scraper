const BASE_URL = "https://ipubers.pupuk-indonesia.com/webapi";
const BASE_HEADERS = {
  "App-Version": "Hortikultura-2-0 (110)",
  "Device-Model": "WayDroid x86_64 Device",
  "Ram": "16",
  "Storage": "128",
  "Device-Name": "WayDroid x86_64 Device",
  "Os-Version": "13",
  "User-Agent": "okhttp/5.3.2",
};

const PUPUK_MAP = [
  ["UN46", "Urea"],
  ["NPKP", "NPK Phonska"],
  ["NPKFK", "NPK FK"],
  ["ORGR", "Organik"],
  ["ASZA", "ZA"],
];

export default {
  async fetch(request) {
    const url = new URL(request.url);
    const colo = request.cf?.colo || "UNKNOWN";

    if (request.method === "GET" && url.pathname === "/") {
      return new Response(HTML_PAGE, {
        headers: { "content-type": "text/html; charset=utf-8" },
      });
    }

    if (request.method === "POST" && url.pathname === "/api/export") {
      try {
        const { username, password, tahun } = await request.json();
        if (!username || !password) {
          return jsonResp({ error: "Username dan password wajib diisi." }, 400);
        }

        // 1. Login
        const loginRes = await fetch(`${BASE_URL}/auth/v2/login`, {
          method: "POST",
          headers: {
            ...BASE_HEADERS,
            "Content-Type": "application/json; charset=UTF-8",
            "Authorization": "Bearer ",
          },
          body: JSON.stringify({
            AndroidVersion: "33",
            AppVersion: "HORTIKULTURA-2-0",
            applicationId: "ipubers-online",
            DeviceId: `ipubers-cf-${username.trim()}`,
            DeviceModel: "WayDroid x86_64 Device",
            fcmToken: "",
            grant_type: "Password",
            LatLong: "0.0,0.0",
            password,
            userName: username.trim(),
          }),
        });

        if (!loginRes.ok) {
          return jsonResp(
            { error: `Login ditolak server iPubers (HTTP ${loginRes.status}, edge: ${colo}).` },
            loginRes.status
          );
        }

        const loginJson = await loginRes.json();
        const token = loginJson?.data?.accessToken;
        if (!token) {
          return jsonResp(
            { error: loginJson?.statusDesc || "Login gagal. Cek username/password." },
            401
          );
        }
        const namaKios = loginJson?.data?.retailer?.name || username.trim();
        const authHeaders = { ...BASE_HEADERS, Authorization: `Bearer ${token}` };

        // 2. Auto-detect 2-digit NIK prefix dari /Alokasi/suggest
        const sugRes = await fetch(`${BASE_URL}/Alokasi/suggest`, { headers: authHeaders });
        const sugJson = sugRes.ok ? await sugRes.json() : { data: [] };
        const suggest = Array.isArray(sugJson?.data) ? sugJson.data : [];
        const prefixSet = new Set(
          suggest
            .map((x) => String(x?.farmer_nik || "").slice(0, 2))
            .filter((p) => p.length === 2)
        );
        const prefixes = prefixSet.size ? [...prefixSet].sort() : ["35"];

        // 3. Tarik semua halaman /Alokasi per prefix
        const grouped = {};
        const seen = new Set();

        for (const prefix of prefixes) {
          let page = 1;
          let totalPage = 1;
          while (page <= totalPage) {
            const qs = new URLSearchParams({
              tahun: String(tahun || 2026),
              pageNo: String(page),
              pageSize: "100",
              keyword: prefix,
            });
            const alRes = await fetch(`${BASE_URL}/Alokasi?${qs}`, { headers: authHeaders });
            if (!alRes.ok) {
              return jsonResp({ error: `Gagal ambil data halaman ${page} (HTTP ${alRes.status}).` }, alRes.status);
            }
            const alJson = await alRes.json();
            totalPage = alJson?.totalPage || 1;
            const list = alJson?.data?.petani || [];

            for (const p of list) {
              const nik = String(p?.nik || "");
              const komoditas = String(p?.komoditas || "LAINNYA").trim().toUpperCase();
              const poktan = p?.kelompokTani || "";
              const key = `${nik}|${komoditas}|${poktan}`;
              if (seen.has(key)) continue;
              seen.add(key);

              const byKode = {};
              for (const prod of p?.produk || []) {
                byKode[prod.kodeProduk] = prod;
              }
              const row = {
                Poktan: poktan,
                Desa: p?.namaDesa || "",
                NIK: nik,
                "Nama Petani": p?.namaPetani || "",
                Status: p?.isPetani || "",
                "Luas Tanam": p?.luasTanam ?? 0,
              };
              for (const [kode, label] of PUPUK_MAP) {
                const prod = byKode[kode] || {};
                row[`${label} Ditebus (Kg)`] = prod.totalSalur ?? 0;
                row[`${label} Sisa (Kg)`] = prod.totalKg ?? 0;
              }
              if (!grouped[komoditas]) grouped[komoditas] = [];
              grouped[komoditas].push(row);
            }
            page++;
          }
        }

        return jsonResp({ namaKios, grouped, totalSuggest: suggest.length, colo });
      } catch (err) {
        return jsonResp({ error: String(err) }, 500);
      }
    }

    return new Response("Not Found", { status: 404 });
  },
};

function jsonResp(obj, status = 200) {
  return new Response(JSON.stringify(obj), {
    status,
    headers: { "content-type": "application/json; charset=utf-8" },
  });
}

const HTML_PAGE = `<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Export Alokasi iPubers</title>
  <script src="https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js"></script>
  <style>
    * { box-sizing: border-box; font-family: system-ui, -apple-system, sans-serif; }
    body { margin: 0; padding: 20px; background: #f4f6f9; color: #1e293b; }
    .card { max-width: 440px; margin: 24px auto; background: #fff; padding: 24px; border-radius: 14px; box-shadow: 0 4px 20px rgba(0,0,0,.07); }
    h1 { font-size: 20px; margin: 0 0 6px; }
    p.sub { font-size: 13px; color: #64748b; margin: 0 0 20px; }
    label { display: block; font-size: 13px; font-weight: 600; margin: 12px 0 4px; }
    input { width: 100%; padding: 10px 12px; border: 1px solid #cbd5e1; border-radius: 8px; font-size: 15px; }
    button { width: 100%; margin-top: 18px; padding: 12px; background: #1f4e78; color: #fff; border: none; border-radius: 8px; font-size: 15px; font-weight: 600; cursor: pointer; }
    button:disabled { opacity: .6; cursor: wait; }
    .msg { margin-top: 14px; padding: 12px; border-radius: 8px; font-size: 13px; display: none; }
    .err { background: #fee2e2; color: #991b1b; }
    .ok { background: #dcfce7; color: #166534; }
  </style>
</head>
<body>
  <div class="card">
    <h1>🌾 Export Alokasi iPubers</h1>
    <p class="sub">Data login tidak disimpan—hanya dipakai sesaat untuk mengunduh Excel (sheet PADI &amp; JAGUNG terpisah).</p>
    <form id="f">
      <label>Username / Kode Kios</label>
      <input id="u" placeholder="cth. RT0000102815" required />
      <label>Password iPubers</label>
      <input id="p" type="password" required />
      <label>Tahun Alokasi</label>
      <input id="t" type="number" value="2026" min="2024" max="2030" required />
      <button id="btn" type="submit">Ambil Data &amp; Download Excel</button>
    </form>
    <div id="msg" class="msg"></div>
  </div>
  <script>
    const f = document.getElementById("f");
    const btn = document.getElementById("btn");
    const msg = document.getElementById("msg");

    function show(text, isErr) {
      msg.textContent = text;
      msg.className = "msg " + (isErr ? "err" : "ok");
      msg.style.display = "block";
    }

    f.addEventListener("submit", async (e) => {
      e.preventDefault();
      btn.disabled = true;
      btn.textContent = "Sedang mengambil data...";
      msg.style.display = "none";

      const username = document.getElementById("u").value.trim();
      const password = document.getElementById("p").value;
      const tahun = Number(document.getElementById("t").value);

      try {
        const res = await fetch("/api/export", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ username, password, tahun }),
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error || "Gagal mengambil data.");

        const wb = XLSX.utils.book_new();
        const keys = Object.keys(data.grouped).sort((a, b) => {
          const rank = (k) => (k === "PADI" ? 0 : k === "JAGUNG" ? 1 : 2);
          return rank(a) - rank(b) || a.localeCompare(b);
        });

        if (!keys.length) throw new Error("Tidak ada data alokasi ditemukan.");

        for (const k of keys) {
          const rows = data.grouped[k].sort((a, b) =>
            (a.Poktan || "").localeCompare(b.Poktan || "") ||
            (a["Nama Petani"] || "").localeCompare(b["Nama Petani"] || "")
          );
          const ws = XLSX.utils.json_to_sheet(rows);
          // Paksa kolom NIK (kolom C) tetap berupa teks
          const range = XLSX.utils.decode_range(ws["!ref"]);
          for (let R = 1; R <= range.e.r; ++R) {
            const addr = XLSX.utils.encode_cell({ r: R, c: 2 });
            if (ws[addr]) { ws[addr].t = "s"; ws[addr].z = "@"; }
          }
          ws["!cols"] = Object.keys(rows[0]).map((h) => ({ wch: Math.max(h.length + 3, 16) }));
          XLSX.utils.book_append_sheet(wb, ws, k.slice(0, 31));
        }

        const safe = username.replace(/[^a-zA-Z0-9_-]/g, "_");
        XLSX.writeFile(wb, \`alokasi_ipubers_\${safe}_\${tahun}.xlsx\`);
        const info = keys.map((k) => \`\${k}: \${data.grouped[k].length}\`).join(", ");
        show(\`Selesai (\${data.namaKios}) — \${info}. File Excel terunduh!\`, false);
      } catch (err) {
        show(err.message, true);
      } finally {
        btn.disabled = false;
        btn.textContent = "Ambil Data & Download Excel";
      }
    });
  </script>
</body>
</html>`;
