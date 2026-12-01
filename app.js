/* =====================================================================
   SISTEM PENGAWASAN PRODUKSI BAUT — logika aplikasi
   ===================================================================== */
/* Mode login ulang (opsional di config.js: LOGIN_ULANG dan BATAS_JAM)
   "tutup"  = harus login lagi setelah tab/browser ditutup (default)
   "harian" = tetap login, tetapi wajib login ulang setelah BATAS_JAM jam (default 24)
   "normal" = tetap login sampai menekan Keluar */
const MODE_LOGIN = CONFIG.LOGIN_ULANG || "tutup";
const sb = supabase.createClient(CONFIG.SUPABASE_URL, CONFIG.SUPABASE_ANON_KEY, {
  auth: { storage: MODE_LOGIN === "tutup" ? window.sessionStorage : window.localStorage },
});
function sesiKadaluarsa() {
  if (MODE_LOGIN !== "harian") return false;
  try {
    const t = +localStorage.getItem("loginAt");
    if (!t) { localStorage.setItem("loginAt", Date.now()); return false; }
    return Date.now() - t > (CONFIG.BATAS_JAM || 24) * 3600e3;
  } catch { return false; }
}

/* ---------- helper ---------- */
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const tgl = d => d ? new Date(d).toLocaleDateString("id-ID", { day: "2-digit", month: "short", year: "numeric" }) : "-";
const num = n => Number(n || 0).toLocaleString("id-ID");
const iso = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
const today = () => iso(new Date());
const view = () => $("#view");

function toast(msg, bad) {
  const t = $("#toast");
  t.textContent = msg; t.className = "toast show" + (bad ? " bad" : "");
  clearTimeout(toast._t); toast._t = setTimeout(() => t.className = "toast", 3200);
}
function openModal(html) { $("#modalBody").innerHTML = html; $("#modal").classList.remove("hidden"); }
function closeModal() { $("#modal").classList.add("hidden"); }
$("#modalX").onclick = closeModal;
$("#modal").onclick = e => { if (e.target.id === "modal") closeModal(); };

async function q(promise) {           // bungkus query supabase, lempar error jika gagal
  const { data, error } = await promise;
  if (error) throw new Error(error.message);
  return data;
}
function opt(list, valFn, labelFn, placeholder) {
  return (placeholder ? `<option value="">${esc(placeholder)}</option>` : "") +
    list.map(x => `<option value="${esc(valFn(x))}">${esc(labelFn(x))}</option>`).join("");
}
function badgeStok(s) {
  const stok = Number(s.stok), min = Number(s.stok_minimum || 0);
  if (stok <= 0) return `<span class="badge b-bad">Habis</span>`;
  if (stok <= min) return `<span class="badge b-warn">Menipis</span>`;
  return `<span class="badge b-ok">Aman</span>`;
}
function badgeMesin(st) {
  const c = st === "Aktif" ? "b-ok" : st === "Perbaikan" ? "b-warn" : "b-bad";
  return `<span class="badge ${c}">${esc(st)}</span>`;
}
async function hapus(tabel, id, label, after) {
  if (!confirm(`Hapus ${label}? Data terkait mungkin ikut terhapus.`)) return;
  try { await q(sb.from(tabel).delete().eq("id", id)); toast("Data dihapus"); closeModal(); after && after(); }
  catch (e) { toast(e.message, true); }
}

/* ---------- EDIT DATA (form edit generik) ---------- */
const SP_FIELDS = [["kode", "Kode *"], ["nama", "Nama *"], ["merk", "Merk / Brand"], ["kategori", "Kategori"], ["satuan", "Satuan"], ["lokasi", "Lokasi gudang (rak/baris)"], ["stok_minimum", "Stok minimum", "number"], ["keterangan", "Keterangan"]];
const MESIN_FIELDS = [["kode", "Kode mesin *"], ["nama", "Nama mesin *"], ["tipe", "Tipe"], ["merk", "Merk"], ["tahun", "Tahun", "number"], ["lokasi", "Lokasi / line"], ["status", "Status", "select", ["Aktif", "Perbaikan", "Nonaktif"]], ["ket_status", "Catatan status / maintenance"], ["keterangan", "Keterangan"]];
const PRODUK_FIELDS = [["kode", "Kode produk *"], ["nama", "Nama produk *"], ["tipe", "Tipe"], ["ukuran", "Ukuran"], ["material", "Material"], ["grade", "Grade"], ["keterangan", "Keterangan"]];

function editForm(tabel, row, fields, after) {
  const el = ([n, l, t = "text", o]) => `<div><label>${l}</label>` + (t === "select"
    ? `<select name="${n}">${o.map(v => `<option ${v === row[n] ? "selected" : ""}>${esc(v)}</option>`).join("")}</select>`
    : `<input name="${n}" type="${t}" ${t === "number" ? 'step="any"' : ""} ${["kode", "nama"].includes(n) ? "required" : ""} value="${esc(row[n])}">`) + `</div>`;
  openModal(`<h2 style="margin-top:0">✏️ Edit data</h2>
    <form id="efrm"><div class="fgrid">${fields.map(el).join("")}</div>
    <button class="btn primary block" type="submit" style="max-width:220px">Simpan perubahan</button></form>`);
  $("#efrm").onsubmit = async e => {
    e.preventDefault();
    const f = new FormData(e.target), upd = {};
    fields.forEach(([n]) => { const v = f.get(n); upd[n] = v === "" ? (n === "stok_minimum" ? 0 : null) : v; });
    try { await q(sb.from(tabel).update(upd).eq("id", row.id)); toast("✔ Perubahan tersimpan"); closeModal(); after(); }
    catch (err) { toast(err.message, true); }
  };
}

/* ---------- EKSPOR EXCEL & CETAK ---------- */
const tools = () => `<button class="btn" id="xl">⬇ Excel</button> <button class="btn" onclick="cetak()">🖨 Cetak</button>`;
function cetak() { $("main").dataset.tgl = new Date().toLocaleString("id-ID"); window.print(); }
function exportXlsx(nama, rows, polos) {
  if (!rows.length) return toast("Tidak ada data untuk diekspor", true);
  const file = polos ? nama : `${nama}-${today()}`;
  if (window.XLSX) {
    const ws = XLSX.utils.json_to_sheet(rows);
    ws["!cols"] = Object.keys(rows[0]).map(k => ({ wch: Math.min(40, Math.max(k.length, ...rows.map(r => String(r[k] ?? "").length)) + 2) }));
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "Data");
    XLSX.writeFile(wb, file + ".xlsx");
  } else {                                   // cadangan: CSV (titik koma, cocok untuk Excel Indonesia)
    const keys = Object.keys(rows[0]), cell = v => `"${String(v ?? "").replace(/"/g, '""')}"`;
    const csv = "﻿" + [keys.map(cell).join(";"), ...rows.map(r => keys.map(k => cell(r[k])).join(";"))].join("\r\n");
    const a = document.createElement("a"); a.href = URL.createObjectURL(new Blob([csv], { type: "text/csv" })); a.download = file + ".csv"; a.click();
  }
}
const statusStok = s => Number(s.stok) <= 0 ? "Habis" : Number(s.stok) <= Number(s.stok_minimum || 0) ? "Menipis" : "Aman";

/* ---------- STATUS MESIN & PRODUK BERJALAN ---------- */
function ubahStatus(m, after) {
  openModal(`<h2 style="margin-top:0">🔧 Status Mesin — ${esc(m.nama)}</h2>
    <form id="sfrm"><label>Status</label>
    <select name="status">${["Aktif", "Perbaikan", "Nonaktif"].map(v => `<option ${v === m.status ? "selected" : ""}>${v}</option>`).join("")}</select>
    <label>Keterangan / catatan maintenance</label>
    <textarea name="ket_status" rows="4" placeholder="mis. ganti bearing spindle, estimasi selesai 3 Des, menunggu sparepart">${esc(m.ket_status)}</textarea>
    <p class="muted small">Kosongkan keterangan jika tidak diperlukan (mis. saat mesin sudah kembali Aktif).</p>
    <button class="btn primary" type="submit">Simpan</button></form>`);
  $("#sfrm").onsubmit = async e => {
    e.preventDefault(); const f = new FormData(e.target);
    try { await q(sb.from("mesin").update({ status: f.get("status"), ket_status: f.get("ket_status").trim() || null }).eq("id", m.id)); toast("✔ Status diperbarui"); closeModal(); after(); }
    catch (err) { toast(err.message, true); }
  };
}

function ubahProduksi(m, semua, linked, after) {
  const o = p => `<option value="${p.id}" ${p.id === m.produk_berjalan_id ? "selected" : ""}>${esc(p.kode)} — ${esc(p.nama)}</option>`;
  const a = semua.filter(p => linked.has(p.id)), b = semua.filter(p => !linked.has(p.id));
  openModal(`<h2 style="margin-top:0">▶ Produk yang Sedang Dibuat — ${esc(m.nama)}</h2>
    <form id="pfrm"><label>Produk</label>
    <select name="produk_id"><option value="">— tidak ada (mesin idle) —</option>
      ${a.length ? `<optgroup label="Dapat dibuat di mesin ini">${a.map(o).join("")}</optgroup>` : ""}
      ${b.length ? `<optgroup label="Produk lain">${b.map(o).join("")}</optgroup>` : ""}</select>
    <label>Quantity (pcs)</label><input name="qty" type="number" step="any" min="0" value="${esc(m.qty_produksi)}">
    <button class="btn primary block" type="submit" style="max-width:200px">Simpan</button></form>`);
  $("#pfrm").onsubmit = async e => {
    e.preventDefault(); const f = new FormData(e.target), pid = f.get("produk_id"), qty = f.get("qty");
    try { await q(sb.from("mesin").update({ produk_berjalan_id: pid || null, qty_produksi: pid && qty !== "" ? qty : null }).eq("id", m.id)); toast("✔ Tersimpan"); closeModal(); after(); }
    catch (err) { toast(err.message, true); }
  };
}

/* ---------- LOGIN / SESI ---------- */
$("#loginForm").onsubmit = async e => {
  e.preventDefault();
  const f = new FormData(e.target);
  let id = f.get("id").trim();
  if (!id.includes("@")) id = `${id}@${CONFIG.DOMAIN_ID}`;
  $("#loginErr").textContent = "";
  const { error } = await sb.auth.signInWithPassword({ email: id, password: f.get("password") });
  if (error) $("#loginErr").textContent = "ID atau password salah.";
  else { try { localStorage.setItem("loginAt", Date.now()); } catch {} boot(); }
};
$("#logout").onclick = async e => { e.preventDefault(); await sb.auth.signOut(); location.hash = ""; boot(); };

async function boot() {
  let { data: { session } } = await sb.auth.getSession();
  if (session && sesiKadaluarsa()) { await sb.auth.signOut(); session = null; toast("Sesi berakhir, silakan login ulang"); }
  $("#login").classList.toggle("hidden", !!session);
  $("#app").classList.toggle("hidden", !session);
  if (session) {
    $("#userName").textContent = (session.user.email || "").split("@")[0];
    if (!location.hash) location.hash = "#/dashboard";
    route();
  }
}

/* ---------- menu mobile ---------- */
const toggleMenu = on => { $("#sidebar").classList.toggle("open", on); $("#scrim").classList.toggle("open", on); };
$("#burger").onclick = () => toggleMenu(true);
$("#scrim").onclick = () => toggleMenu(false);

/* ---------- router ---------- */
const routes = { dashboard: pgDashboard, laporan: pgLaporan, sparepart: pgSparepart, mesin: pgMesin, produk: pgProduk, input: pgInput };
window.addEventListener("hashchange", route);
async function route() {
  if (sesiKadaluarsa()) { await sb.auth.signOut(); toast("Sesi berakhir, silakan login ulang"); return boot(); }
  toggleMenu(false);
  const [name, arg] = location.hash.replace("#/", "").split("/");
  const key = routes[name] ? name : "dashboard";
  $$("nav a[data-r]").forEach(a => a.classList.toggle("active", a.dataset.r === key));
  view().innerHTML = `<p class="empty">Memuat…</p>`;
  try {
    if (key === "mesin" && arg) await pgMesinDetail(arg);
    else await routes[key]();
  } catch (e) { view().innerHTML = `<div class="card"><h2>Terjadi kesalahan</h2><p>${esc(e.message)}</p><p class="muted small">Pastikan schema.sql sudah dijalankan dan config.js sudah diisi.</p></div>`; }
  window.scrollTo(0, 0);
}

/* =====================================================================
   DASHBOARD
   ===================================================================== */
async function pgDashboard() {
  const [sp, mesin, produk, rawat, trx] = await Promise.all([
    q(sb.from("v_sparepart_stok").select("*")),
    q(sb.from("mesin").select("*")),
    q(sb.from("produk").select("id,kode,nama")),
    q(sb.from("perawatan").select("*, mesin(nama,kode)").order("tanggal", { ascending: false }).limit(5)),
    q(sb.from("transaksi_sparepart").select("*, spareparts(nama,satuan), mesin(nama)").order("created_at", { ascending: false }).limit(6)),
  ]);
  const menipis = sp.filter(s => Number(s.stok) <= Number(s.stok_minimum || 0));
  const aktif = mesin.filter(m => m.status === "Aktif").length;
  const jam = new Date().toLocaleTimeString("id-ID", { hour: "2-digit", minute: "2-digit" });

  view().innerHTML = `
  <div class="banner">
    <div><h1>${esc(CONFIG.NAMA_PERUSAHAAN.toUpperCase())}</h1><p>${esc(CONFIG.SUBJUDUL)}</p></div>
    <button class="live" onclick="route()"><b>LIVE</b> • Diperbarui ${jam} ⟳</button>
  </div>
  <div class="grid stats">
    <div class="card stat"><div class="lbl">Jenis Sparepart</div><div class="val">${num(sp.length)}</div><div class="muted small">${menipis.length} menipis / habis</div></div>
    <div class="card stat"><div class="lbl">Total Mesin</div><div class="val">${num(mesin.length)}</div><div class="muted small">${aktif} aktif</div></div>
    <div class="card stat"><div class="lbl">Produk Baut</div><div class="val">${num(produk.length)}</div><div class="muted small">tipe terdaftar</div></div>
    <div class="card stat"><div class="lbl">Mesin Perbaikan</div><div class="val">${mesin.filter(m => m.status === "Perbaikan").length}</div><div class="muted small">sedang dirawat</div></div>
  </div>
  <div class="grid two">
    <div class="card"><h2>⚠️ Stok Menipis</h2>
      ${menipis.length ? menipis.slice(0, 8).map(s => `<div class="row"><div><strong>${esc(s.nama)}</strong><small>${esc(s.kode)} · ${esc(s.lokasi || "-")}</small></div><div>${num(s.stok)} / min ${num(s.stok_minimum)} ${badgeStok(s)}</div></div>`).join("") : `<p class="empty">Semua stok aman ✔</p>`}
    </div>
    <div class="card"><h2>🛠 Perawatan Terbaru</h2>
      ${rawat.length ? rawat.map(r => `<div class="row clickable" onclick="location.hash='#/mesin/${r.mesin_id}'"><div><strong>${esc(r.mesin?.nama)}</strong><small>${esc(r.jenis || "-")} · ${tgl(r.tanggal)}</small></div><span class="badge b-info">${esc(r.teknisi || "-")}</span></div>`).join("") : `<p class="empty">Belum ada data perawatan</p>`}
    </div>
  </div>
  <div class="card" style="margin-top:16px"><h2>⚙️ Status Mesin Saat Ini</h2>
    ${mesin.length ? mesin.map(m => { const pr = produk.find(p => p.id === m.produk_berjalan_id);
      return `<div class="row clickable" onclick="location.hash='#/mesin/${m.id}'"><div><strong>${esc(m.nama)}</strong><small>${pr ? "▶ " + esc(pr.nama) + (m.qty_produksi ? " · " + num(m.qty_produksi) + " pcs" : "") : "⏸ Tidak ada produksi"}${m.ket_status && m.status !== "Aktif" ? " · 🔧 " + esc(m.ket_status) : ""}</small></div>${badgeMesin(m.status)}</div>`; }).join("") : `<p class="empty">Belum ada mesin</p>`}
  </div>
  <div class="card" style="margin-top:16px"><h2>📦 Barang Masuk / Keluar Terakhir</h2>
    ${trx.length ? trx.map(t => `<div class="row"><div><strong>${esc(t.spareparts?.nama)}</strong><small>${tgl(t.tanggal)} · ${esc(t.mesin?.nama || t.keterangan || "-")}</small></div><span class="badge ${t.tipe === "masuk" ? "b-ok" : "b-warn"}">${t.tipe === "masuk" ? "+" : "−"}${num(t.jumlah)} ${esc(t.spareparts?.satuan || "")}</span></div>`).join("") : `<p class="empty">Belum ada transaksi</p>`}
  </div>`;
}

/* =====================================================================
   GUDANG SPAREPART
   ===================================================================== */
async function pgSparepart() {
  const data = await q(sb.from("v_sparepart_stok").select("*").order("nama"));
  view().innerHTML = `
  <div class="page-head"><h1>📦 Gudang Sparepart</h1>
    <div>${tools()} <a class="btn primary" href="#/input" onclick="sessionStorage.tab='trx'">+ Catat Barang Masuk/Keluar</a></div></div>
  <div class="card">
    <input class="search" id="cari" placeholder="Cari kode / nama / lokasi…">
    <div class="tbl-wrap" style="margin-top:12px"><table><thead><tr><th>Kode</th><th>Nama</th><th>Merk</th><th>Kategori</th><th>Lokasi</th><th>Stok</th><th>Min</th><th>Status</th></tr></thead>
    <tbody id="tb"></tbody></table></div></div>`;
  const draw = () => {
    const k = $("#cari").value.toLowerCase();
    const rows = data.filter(s => [s.kode, s.nama, s.merk, s.lokasi, s.kategori].join(" ").toLowerCase().includes(k));
    $("#tb").innerHTML = rows.length ? rows.map(s => `<tr class="clickable" data-id="${s.id}"><td>${esc(s.kode)}</td><td><strong>${esc(s.nama)}</strong></td><td>${esc(s.merk || "-")}</td><td>${esc(s.kategori || "-")}</td><td>${esc(s.lokasi || "-")}</td><td><strong>${num(s.stok)}</strong> ${esc(s.satuan)}</td><td>${num(s.stok_minimum)}</td><td>${badgeStok(s)}</td></tr>`).join("") : `<tr><td colspan="8" class="empty">Belum ada data</td></tr>`;
    $$("#tb tr[data-id]").forEach(tr => tr.onclick = () => detailSparepart(data.find(s => s.id === tr.dataset.id)));
  };
  $("#cari").oninput = draw; draw();
  $("#xl").onclick = () => {
    const k = $("#cari").value.toLowerCase();
    exportXlsx("gudang-sparepart", data.filter(s => [s.kode, s.nama, s.merk, s.lokasi, s.kategori].join(" ").toLowerCase().includes(k))
      .map(s => ({ Kode: s.kode, Nama: s.nama, Merk: s.merk, Kategori: s.kategori, Lokasi: s.lokasi, Stok: Number(s.stok), Satuan: s.satuan, "Stok Minimum": Number(s.stok_minimum || 0), Status: statusStok(s) })));
  };
}

async function detailSparepart(s) {
  const [trx, pakai] = await Promise.all([
    q(sb.from("transaksi_sparepart").select("*, mesin(nama)").eq("sparepart_id", s.id).order("tanggal", { ascending: false }).order("created_at", { ascending: false }).limit(50)),
    q(sb.from("perawatan_sparepart").select("jumlah, perawatan(tanggal, jenis, mesin(nama))").eq("sparepart_id", s.id)),
  ]);
  const mesinPakai = [...new Set(pakai.map(p => p.perawatan?.mesin?.nama).filter(Boolean))];
  openModal(`
    <h2 style="margin-top:0">${esc(s.nama)}</h2>
    <dl class="kv"><dt>Kode</dt><dd>${esc(s.kode)}</dd><dt>Merk</dt><dd>${esc(s.merk || "-")}</dd><dt>Kategori</dt><dd>${esc(s.kategori || "-")}</dd>
      <dt>Lokasi</dt><dd><strong>${esc(s.lokasi || "-")}</strong></dd><dt>Stok</dt><dd><strong>${num(s.stok)}</strong> ${esc(s.satuan)} ${badgeStok(s)}</dd>
      <dt>Stok minimum</dt><dd>${num(s.stok_minimum)}</dd><dt>Dipakai di mesin</dt><dd>${mesinPakai.map(esc).join(", ") || "-"}</dd>
      <dt>Keterangan</dt><dd>${esc(s.keterangan || "-")}</dd></dl>
    <h3>Riwayat Masuk / Keluar</h3>
    <div class="tbl-wrap"><table><thead><tr><th>Tanggal</th><th>Tipe</th><th>Jumlah</th><th>Mesin</th><th>Petugas</th><th>Ket.</th><th></th></tr></thead><tbody>
    ${trx.map(t => `<tr><td>${tgl(t.tanggal)}</td><td><span class="badge ${t.tipe === "masuk" ? "b-ok" : "b-warn"}">${t.tipe}</span></td><td>${num(t.jumlah)}</td><td>${esc(t.mesin?.nama || "-")}</td><td>${esc(t.petugas || "-")}</td><td>${esc(t.keterangan || "")}</td><td>${t.perawatan_id ? `<span class="muted small">via perawatan</span>` : `<button class="btn sm del" data-dt="${t.id}">✕</button>`}</td></tr>`).join("") || `<tr><td colspan="7" class="empty">Belum ada transaksi</td></tr>`}
    </tbody></table></div>
    <p style="margin-top:16px;display:flex;gap:8px"><button class="btn primary" id="edSp">✏️ Edit sparepart</button><button class="btn del" id="delSp">Hapus sparepart</button></p>`);
  $("#edSp").onclick = () => editForm("spareparts", s, SP_FIELDS, pgSparepart);
  $$("[data-dt]").forEach(b => b.onclick = () => hapus("transaksi_sparepart", b.dataset.dt, "catatan transaksi ini (stok dihitung ulang)", pgSparepart));
  $("#delSp").onclick = () => hapus("spareparts", s.id, `sparepart "${s.nama}" beserta seluruh riwayat masuk/keluarnya`, pgSparepart);
}

/* =====================================================================
   MESIN
   ===================================================================== */
async function pgMesin() {
  const [mesin, produkAll] = await Promise.all([q(sb.from("mesin").select("*").order("kode")), q(sb.from("produk").select("id,kode,nama"))]);
  const pn = Object.fromEntries(produkAll.map(p => [p.id, p]));
  view().innerHTML = `
  <div class="page-head"><h1>⚙️ Data Mesin</h1><div>${tools()} <a class="btn primary" href="#/input" onclick="sessionStorage.tab='mesin'">+ Tambah Mesin</a></div></div>
  <div class="grid mesin-grid">${mesin.map(m => `
    <div class="card clickable" onclick="location.hash='#/mesin/${m.id}'">
      <div style="display:flex;justify-content:space-between;gap:8px"><strong style="font-size:17px">${esc(m.nama)}</strong>${badgeMesin(m.status)}</div>
      <p class="muted small" style="margin:6px 0">${esc(m.kode)} · ${esc(m.tipe || "-")}</p>
      <p class="small" style="margin:0">${esc(m.merk || "-")} ${m.tahun ? "(" + m.tahun + ")" : ""}<br>📍 ${esc(m.lokasi || "-")}</p>
      ${pn[m.produk_berjalan_id] ? `<p class="small" style="margin:8px 0 0">▶ <strong>${esc(pn[m.produk_berjalan_id].nama)}</strong>${m.qty_produksi ? " · " + num(m.qty_produksi) + " pcs" : ""}</p>` : `<p class="small muted" style="margin:8px 0 0">⏸ Tidak ada produksi</p>`}
      ${m.ket_status && m.status !== "Aktif" ? `<p class="small" style="margin:6px 0 0;color:var(--warn)">🔧 ${esc(m.ket_status)}</p>` : ""}
    </div>`).join("") || `<p class="empty">Belum ada mesin. Tambahkan lewat menu Input Data.</p>`}</div>`;
  $("#xl").onclick = () => exportXlsx("data-mesin", mesin.map(m => ({ Kode: m.kode, Nama: m.nama, Tipe: m.tipe, Merk: m.merk, Tahun: m.tahun, Lokasi: m.lokasi, Status: m.status, "Catatan status": m.ket_status, "Produk berjalan": pn[m.produk_berjalan_id]?.nama, "Quantity (pcs)": m.qty_produksi, Keterangan: m.keterangan })));
}

async function pgMesinDetail(id) {
  const [m, rawat, pakai, produk] = await Promise.all([
    q(sb.from("mesin").select("*").eq("id", id).single()),
    q(sb.from("perawatan").select("*, perawatan_sparepart(jumlah, spareparts(kode,nama,satuan))").eq("mesin_id", id).order("tanggal", { ascending: false })),
    q(sb.from("penggunaan_mesin").select("*, produk(nama,kode)").eq("mesin_id", id).order("tanggal", { ascending: false }).limit(60)),
    q(sb.from("produk_mesin").select("produk(id,kode,nama,ukuran)").eq("mesin_id", id)),
  ]);
  const semuaProduk = await q(sb.from("produk").select("id,kode,nama").order("kode"));
  const berjalan = semuaProduk.find(p => p.id === m.produk_berjalan_id);
  const totalJam = pakai.reduce((a, p) => a + Number(p.jam_operasi || 0), 0);
  const totalOut = pakai.reduce((a, p) => a + Number(p.jumlah_output || 0), 0);
  view().innerHTML = `
  <div class="page-head"><h1>⚙️ ${esc(m.nama)}</h1><div><a class="btn" href="#/mesin">← Kembali</a> ${tools()} <button class="btn" id="edM">✏️ Edit</button> <button class="btn del" id="delM">Hapus mesin</button></div></div>
  <div class="grid two">
    <div class="card" style="grid-column:1/-1"><div class="grid two">
      <div><h2>🔧 Status Mesin</h2><p style="margin:0 0 8px">${badgeMesin(m.status)}</p>
        <p style="margin:0 0 12px">${m.ket_status ? esc(m.ket_status) : `<span class="muted">Tidak ada catatan status</span>`}</p>
        <button class="btn" id="stM">🔧 Ubah status / catatan maintenance</button></div>
      <div><h2>▶ Sedang Diproduksi</h2>
        ${berjalan ? `<p style="margin:0 0 4px"><strong style="font-size:18px">${esc(berjalan.nama)}</strong> <span class="muted">(${esc(berjalan.kode)})</span></p><p style="margin:0 0 12px">Quantity: <strong>${num(m.qty_produksi)}</strong> pcs</p>` : `<p class="muted" style="margin:0 0 12px">Tidak ada produksi (mesin idle)</p>`}
        <button class="btn" id="prM">✏️ Ubah produk & quantity</button></div>
    </div></div>
    <div class="card"><h2>Inventaris Mesin</h2><dl class="kv">
      <dt>Kode</dt><dd>${esc(m.kode)}</dd><dt>Tipe</dt><dd>${esc(m.tipe || "-")}</dd><dt>Merk</dt><dd>${esc(m.merk || "-")}</dd>
      <dt>Tahun</dt><dd>${m.tahun || "-"}</dd><dt>Lokasi</dt><dd>${esc(m.lokasi || "-")}</dd><dt>Status</dt><dd>${badgeMesin(m.status)}</dd>
      <dt>Keterangan</dt><dd>${esc(m.keterangan || "-")}</dd></dl></div>
    <div class="card"><h2>Ringkasan Penggunaan</h2><dl class="kv">
      <dt>Jam operasi</dt><dd><strong>${num(totalJam)}</strong> jam (60 catatan terakhir)</dd>
      <dt>Total output</dt><dd><strong>${num(totalOut)}</strong> pcs</dd>
      <dt>Perawatan</dt><dd>${rawat.length} kali</dd></dl>
      <h2 style="margin-top:16px">Produk yang Dibuat</h2>
      ${produk.map(p => `<span class="badge b-info" style="margin:0 6px 6px 0">${esc(p.produk.nama)}</span>`).join("") || `<span class="muted">Belum ditautkan</span>`}</div>
  </div>
  <div class="card" style="margin-top:16px"><h2>🛠 Rekam Perawatan</h2>
    ${rawat.map(r => `<div class="row" style="align-items:flex-start"><div><strong>${esc(r.jenis || "Perawatan")}</strong> <span class="muted">· ${tgl(r.tanggal)}</span>
      <small>${esc(r.deskripsi || "-")}</small>
      <small>Teknisi: ${esc(r.teknisi || "-")} ${r.durasi_jam ? "· " + r.durasi_jam + " jam" : ""}</small>
      <div style="margin-top:6px">${(r.perawatan_sparepart || []).map(x => `<span class="badge b-warn" style="margin:0 6px 4px 0">${esc(x.spareparts.nama)} ×${num(x.jumlah)}</span>`).join("")}</div></div>
      <button class="btn sm del" data-del="${r.id}">Hapus</button></div>`).join("") || `<p class="empty">Belum ada rekam perawatan</p>`}
  </div>
  <div class="card" style="margin-top:16px"><h2>📈 Riwayat Penggunaan</h2><div class="tbl-wrap"><table><thead><tr><th>Tanggal</th><th>Shift</th><th>Produk</th><th>Jam</th><th>Output</th><th>Operator</th><th></th></tr></thead><tbody>
    ${pakai.map(p => `<tr><td>${tgl(p.tanggal)}</td><td>${esc(p.shift || "-")}</td><td>${esc(p.produk?.nama || "-")}</td><td>${num(p.jam_operasi)}</td><td>${num(p.jumlah_output)}</td><td>${esc(p.operator || "-")}</td><td><button class="btn sm del" data-dp="${p.id}">✕</button></td></tr>`).join("") || `<tr><td colspan="7" class="empty">Belum ada data</td></tr>`}
  </tbody></table></div></div>`;
  $("#xl").onclick = () => exportXlsx(`perawatan-${m.kode}`, rawat.map(r => ({ Tanggal: r.tanggal, Jenis: r.jenis, Deskripsi: r.deskripsi, Teknisi: r.teknisi, "Durasi (jam)": r.durasi_jam, "Sparepart dipakai": (r.perawatan_sparepart || []).map(x => `${x.spareparts.nama} x${x.jumlah}`).join(", ") })));
  $("#stM").onclick = () => ubahStatus(m, () => pgMesinDetail(id));
  $("#prM").onclick = () => ubahProduksi(m, semuaProduk, new Set(produk.map(x => x.produk.id)), () => pgMesinDetail(id));
  $("#edM").onclick = () => editForm("mesin", m, MESIN_FIELDS, () => pgMesinDetail(id));
  $("#delM").onclick = async () => { await hapus("mesin", id, `mesin "${m.nama}"`); location.hash = "#/mesin"; };
  $$("[data-dp]").forEach(b => b.onclick = () => hapus("penggunaan_mesin", b.dataset.dp, "catatan penggunaan ini", () => pgMesinDetail(id)));
  $$("[data-del]").forEach(b => b.onclick = () => hapus("perawatan", b.dataset.del, "rekam perawatan ini", () => pgMesinDetail(id)));
}

/* =====================================================================
   PRODUK BAUT
   ===================================================================== */
async function pgProduk() {
  const [produk, pm] = await Promise.all([
    q(sb.from("produk").select("*").order("kode")),
    q(sb.from("produk_mesin").select("produk_id, mesin(nama)")),
  ]);
  const jml = id => pm.filter(x => x.produk_id === id).length;
  view().innerHTML = `
  <div class="page-head"><h1>🔩 Produk Baut</h1><div>${tools()} <a class="btn primary" href="#/input" onclick="sessionStorage.tab='produk'">+ Tambah Produk</a></div></div>
  <div class="card"><p class="muted small" style="margin-top:0">Klik produk untuk melihat mesin yang dapat memproduksinya.</p>
  <div class="tbl-wrap"><table><thead><tr><th>Kode</th><th>Nama</th><th>Tipe</th><th>Ukuran</th><th>Material</th><th>Grade</th><th>Mesin</th></tr></thead><tbody>
  ${produk.map(p => `<tr class="clickable" data-id="${p.id}"><td>${esc(p.kode)}</td><td><strong>${esc(p.nama)}</strong></td><td>${esc(p.tipe || "-")}</td><td>${esc(p.ukuran || "-")}</td><td>${esc(p.material || "-")}</td><td>${esc(p.grade || "-")}</td><td><span class="badge b-info">${jml(p.id)} mesin</span></td></tr>`).join("") || `<tr><td colspan="7" class="empty">Belum ada produk</td></tr>`}
  </tbody></table></div></div>`;
  $$("tr[data-id]").forEach(tr => tr.onclick = () => detailProduk(produk.find(p => p.id === tr.dataset.id)));
  $("#xl").onclick = () => exportXlsx("produk-baut", produk.map(p => ({ Kode: p.kode, Nama: p.nama, Tipe: p.tipe, Ukuran: p.ukuran, Material: p.material, Grade: p.grade, "Dapat dibuat di mesin": pm.filter(x => x.produk_id === p.id).map(x => x.mesin?.nama).join(", ") })));
}

async function detailProduk(p) {
  const [mesin, pm] = await Promise.all([
    q(sb.from("mesin").select("*").order("kode")),
    q(sb.from("produk_mesin").select("mesin_id").eq("produk_id", p.id)),
  ]);
  const ada = new Set(pm.map(x => x.mesin_id));
  openModal(`
    <h2 style="margin-top:0">${esc(p.nama)}</h2>
    <dl class="kv"><dt>Kode</dt><dd>${esc(p.kode)}</dd><dt>Tipe</dt><dd>${esc(p.tipe || "-")}</dd><dt>Ukuran</dt><dd>${esc(p.ukuran || "-")}</dd>
      <dt>Material</dt><dd>${esc(p.material || "-")}</dd><dt>Grade</dt><dd>${esc(p.grade || "-")}</dd><dt>Keterangan</dt><dd>${esc(p.keterangan || "-")}</dd></dl>
    <h3>Dapat diproduksi pada mesin:</h3>
    <div class="checks">${mesin.map(m => `<label><input type="checkbox" value="${m.id}" ${ada.has(m.id) ? "checked" : ""}> ${esc(m.nama)} <span class="muted small">(${esc(m.kode)})</span></label>`).join("") || `<span class="muted">Belum ada mesin</span>`}</div>
    <p style="margin-top:16px;display:flex;gap:8px"><button class="btn primary" id="svPM">Simpan daftar mesin</button><button class="btn" id="edP">✏️ Edit produk</button><button class="btn del" id="delP">Hapus produk</button></p>`);
  $("#svPM").onclick = async () => {
    try {
      const pilih = $$("#modalBody .checks input:checked").map(c => c.value);
      await q(sb.from("produk_mesin").delete().eq("produk_id", p.id));
      if (pilih.length) await q(sb.from("produk_mesin").insert(pilih.map(mid => ({ produk_id: p.id, mesin_id: mid }))));
      toast("Tersimpan"); closeModal(); pgProduk();
    } catch (e) { toast(e.message, true); }
  };
  $("#edP").onclick = () => editForm("produk", p, PRODUK_FIELDS, pgProduk);
  $("#delP").onclick = () => hapus("produk", p.id, `produk "${p.nama}"`, pgProduk);
}

/* =====================================================================
   INPUT DATA (halaman isian)
   ===================================================================== */
const TABS = [["sparepart", "Sparepart Baru"], ["trx", "Barang Masuk/Keluar"], ["mesin", "Mesin Baru"], ["perawatan", "Perawatan Mesin"], ["pakai", "Penggunaan Mesin"], ["produk", "Produk Baut"]];

async function pgInput() {
  let tab = sessionStorage.tab || "sparepart"; sessionStorage.removeItem("tab");
  const [sp, mesin, produk] = await Promise.all([
    q(sb.from("v_sparepart_stok").select("id,kode,nama,satuan,stok").order("nama")),
    q(sb.from("mesin").select("id,kode,nama").order("kode")),
    q(sb.from("produk").select("id,kode,nama").order("kode")),
  ]);
  const F = {
    sparepart: () => `<div class="fgrid">
      ${inp("kode", "Kode *", "text", true)}${inp("nama", "Nama *", "text", true)}${inp("merk", "Merk / Brand")}${inp("kategori", "Kategori")}${inp("satuan", "Satuan", "text", false, "pcs")}
      ${inp("lokasi", "Lokasi gudang (rak/baris)")}${inp("stok_minimum", "Stok minimum", "number", false, 0)}${inp("stok_awal", "Stok awal", "number", false, 0)}
      <div class="full">${inp("keterangan", "Keterangan")}</div></div>`,
    trx: () => `<div class="fgrid">
      <div><label>Sparepart *</label><select name="sparepart_id" required>${opt(sp, x => x.id, x => `${x.kode} — ${x.nama} (stok ${x.stok} ${x.satuan})`, "— pilih —")}</select></div>
      <div><label>Tipe *</label><select name="tipe"><option value="masuk">Barang Masuk</option><option value="keluar">Barang Keluar</option></select></div>
      ${inp("jumlah", "Jumlah *", "number", true)}${inp("tanggal", "Tanggal", "date", true, today())}
      <div><label>Untuk mesin (opsional)</label><select name="mesin_id">${opt(mesin, x => x.id, x => `${x.kode} — ${x.nama}`, "— tidak ada —")}</select></div>
      ${inp("petugas", "Petugas")}<div class="full">${inp("keterangan", "Keterangan")}</div></div>`,
    mesin: () => `<div class="fgrid">
      ${inp("kode", "Kode mesin *", "text", true)}${inp("nama", "Nama mesin *", "text", true)}${inp("tipe", "Tipe (mis. Cold Heading, Thread Rolling)")}${inp("merk", "Merk")}
      ${inp("tahun", "Tahun", "number")}${inp("lokasi", "Lokasi / line")}
      <div><label>Status</label><select name="status"><option>Aktif</option><option>Perbaikan</option><option>Nonaktif</option></select></div>
      <div class="full">${inp("keterangan", "Keterangan")}</div></div>`,
    perawatan: () => `<div class="fgrid">
      <div><label>Mesin *</label><select name="mesin_id" required>${opt(mesin, x => x.id, x => `${x.kode} — ${x.nama}`, "— pilih —")}</select></div>
      ${inp("tanggal", "Tanggal", "date", true, today())}
      <div><label>Jenis</label><select name="jenis"><option>Preventif</option><option>Korektif</option><option>Penggantian Part</option><option>Kalibrasi</option><option>Overhaul</option></select></div>
      ${inp("teknisi", "Teknisi")}${inp("durasi_jam", "Durasi (jam)", "number")}
      <div class="full"><label>Deskripsi pekerjaan</label><textarea name="deskripsi" rows="3"></textarea></div>
      <div class="full"><label>Sparepart yang dipakai <span class="muted small">(stok otomatis berkurang)</span></label><div id="parts"></div><button type="button" class="btn sm" id="addPart">+ Tambah sparepart</button></div></div>`,
    pakai: () => `<div class="fgrid">
      <div><label>Mesin *</label><select name="mesin_id" required>${opt(mesin, x => x.id, x => `${x.kode} — ${x.nama}`, "— pilih —")}</select></div>
      <div><label>Produk baut</label><select name="produk_id">${opt(produk, x => x.id, x => `${x.kode} — ${x.nama}`, "— tidak ada —")}</select></div>
      ${inp("tanggal", "Tanggal", "date", true, today())}
      <div><label>Shift</label><select name="shift"><option>1</option><option>2</option><option>3</option></select></div>
      ${inp("jam_operasi", "Jam operasi", "number")}${inp("jumlah_output", "Jumlah output (pcs)", "number")}${inp("operator", "Operator")}
      <div class="full">${inp("keterangan", "Keterangan")}</div></div>`,
    produk: () => `<div class="fgrid">
      ${inp("kode", "Kode produk *", "text", true)}${inp("nama", "Nama produk *", "text", true)}${inp("tipe", "Tipe (mis. Hex Bolt, Flange Bolt)")}${inp("ukuran", "Ukuran (mis. M10 x 50)")}
      ${inp("material", "Material")}${inp("grade", "Grade (mis. 8.8)")}<div class="full">${inp("keterangan", "Keterangan")}</div>
      <div class="full"><label>Dapat diproduksi pada mesin</label><div class="checks">${mesin.map(m => `<label><input type="checkbox" name="mesin" value="${m.id}"> ${esc(m.nama)}</label>`).join("") || `<span class="muted">Tambahkan mesin lebih dulu</span>`}</div></div></div>`,
  };

  const save = {
    async sparepart(f) {
      const row = pick(f, ["kode", "nama", "merk", "kategori", "satuan", "lokasi", "keterangan"]);
      row.stok_minimum = +f.get("stok_minimum") || 0;
      const [ins] = await q(sb.from("spareparts").insert(row).select());
      const awal = +f.get("stok_awal") || 0;
      if (awal > 0) await q(sb.from("transaksi_sparepart").insert({ sparepart_id: ins.id, tipe: "masuk", jumlah: awal, keterangan: "Stok awal" }));
    },
    async trx(f) {
      const r = pick(f, ["sparepart_id", "tipe", "tanggal", "mesin_id", "petugas", "keterangan"]); r.jumlah = +f.get("jumlah");
      await q(sb.from("transaksi_sparepart").insert(r));
    },
    async mesin(f) { await q(sb.from("mesin").insert(pick(f, ["kode", "nama", "tipe", "merk", "tahun", "lokasi", "status", "keterangan"]))); },
    async perawatan(f) {
      const r = pick(f, ["mesin_id", "tanggal", "jenis", "teknisi", "durasi_jam", "deskripsi"]);
      const [ins] = await q(sb.from("perawatan").insert(r).select());
      const ids = f.getAll("part_id"), jml = f.getAll("part_jml");
      const parts = ids.map((id, i) => ({ perawatan_id: ins.id, sparepart_id: id, jumlah: +jml[i] })).filter(p => p.sparepart_id && p.jumlah > 0);
      if (parts.length) {
        try { await q(sb.from("perawatan_sparepart").insert(parts)); }
        catch (e) { await sb.from("perawatan").delete().eq("id", ins.id); throw e; }   // batalkan jika stok kurang
      }
    },
    async pakai(f) { await q(sb.from("penggunaan_mesin").insert(pick(f, ["mesin_id", "produk_id", "tanggal", "shift", "jam_operasi", "jumlah_output", "operator", "keterangan"]))); },
    async produk(f) {
      const [ins] = await q(sb.from("produk").insert(pick(f, ["kode", "nama", "tipe", "ukuran", "material", "grade", "keterangan"])).select());
      const ms = f.getAll("mesin");
      if (ms.length) await q(sb.from("produk_mesin").insert(ms.map(m => ({ produk_id: ins.id, mesin_id: m }))));
    },
  };

  function draw() {
    view().innerHTML = `<div class="page-head"><h1>📝 Input Data</h1></div>
    <div class="tabs">${TABS.map(([k, l]) => `<button class="tab ${k === tab ? "active" : ""}" data-t="${k}">${l}</button>`).join("")}</div>
    <form class="card" id="frm">${F[tab]()}<button class="btn primary block" type="submit" style="max-width:240px">Simpan</button></form>`;
    $$(".tab").forEach(b => b.onclick = () => { tab = b.dataset.t; draw(); });
    if (tab === "perawatan") {
      const add = () => { const d = document.createElement("div"); d.className = "part-row";
        d.innerHTML = `<select name="part_id">${opt(sp, x => x.id, x => `${x.nama} (stok ${x.stok})`, "— pilih sparepart —")}</select><input name="part_jml" type="number" min="1" step="any" placeholder="Jml"><button type="button" class="btn sm del">✕</button>`;
        d.querySelector("button").onclick = () => d.remove(); $("#parts").appendChild(d); };
      $("#addPart").onclick = add; add();
    }
    $("#frm").onsubmit = async e => {
      e.preventDefault();
      const btn = $("#frm button[type=submit]"); btn.disabled = true;
      try { await save[tab](new FormData(e.target)); toast("✔ Data tersimpan"); sessionStorage.tab = tab; pgInput(); }
      catch (err) { toast(err.message, true); btn.disabled = false; }
    };
  }
  draw();
}

function inp(name, label, type = "text", req = false, val = "") {
  return `<div><label>${label}</label><input name="${name}" type="${type}" ${type === "number" ? 'step="any"' : ""} ${req ? "required" : ""} ${val !== "" ? `value="${esc(val)}"` : ""}></div>`;
}
function pick(f, keys) {            // ambil field dari form; kosong -> null
  const o = {}; keys.forEach(k => { const v = f.get(k); o[k] = v === "" || v === null ? null : v; }); return o;
}

/* =====================================================================
   LAPORAN BARANG MASUK / KELUAR (filter tanggal, Excel, cetak)
   ===================================================================== */
async function semuaBaris(buat) {          // ambil semua baris (Supabase membatasi 1000 per permintaan)
  let out = [], i = 0;
  for (;;) { const r = await q(buat().range(i, i + 999)); out = out.concat(r); if (r.length < 1000) return out; i += 1000; }
}

async function pgLaporan() {
  const now = new Date();
  let rows = [], dari = "", sampai = "", tipe = "";
  view().innerHTML = `
  <div class="page-head"><h1>📑 Laporan Barang Masuk/Keluar</h1><div>${tools()}</div></div>
  <div class="card filter">
    <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:0 16px">
      <div><label>Dari tanggal</label><input type="date" id="fDari" value="${iso(new Date(now.getFullYear(), now.getMonth(), 1))}"></div>
      <div><label>Sampai tanggal</label><input type="date" id="fSampai" value="${today()}"></div>
      <div><label>Jenis</label><select id="fTipe"><option value="">Masuk + Keluar</option><option value="masuk">Barang Masuk saja</option><option value="keluar">Barang Keluar saja</option></select></div>
    </div>
    <p style="margin:14px 0 0;display:flex;gap:8px;flex-wrap:wrap">
      <button class="btn sm" data-p="hari">Hari ini</button><button class="btn sm" data-p="7">7 hari terakhir</button>
      <button class="btn sm" data-p="bulan">Bulan ini</button><button class="btn sm" data-p="lalu">Bulan lalu</button></p>
  </div>
  <div class="card" style="margin-top:16px" id="hasil"></div>`;

  async function muat() {
    dari = $("#fDari").value; sampai = $("#fSampai").value; tipe = $("#fTipe").value;
    if (!dari || !sampai) return toast("Isi tanggal dari dan sampai", true);
    if (dari > sampai) return toast("Tanggal 'dari' harus sebelum atau sama dengan 'sampai'", true);
    $("#hasil").innerHTML = `<p class="empty">Memuat…</p>`;
    try {
      rows = await semuaBaris(() => {
        let r = sb.from("transaksi_sparepart").select("*, spareparts(kode,nama,merk,satuan), mesin(nama)")
          .gte("tanggal", dari).lte("tanggal", sampai).order("tanggal").order("created_at").order("id");
        return tipe ? r.eq("tipe", tipe) : r;
      });
    } catch (e) { $("#hasil").innerHTML = ""; return toast(e.message, true); }
    const masuk = rows.filter(r => r.tipe === "masuk").length;
    $("#hasil").innerHTML = `
      <p class="print-only"><strong>Periode: ${tgl(dari)} s/d ${tgl(sampai)}${tipe ? " · hanya barang " + tipe : ""}</strong></p>
      <p class="muted small" style="margin-top:0">${rows.length} transaksi · ${masuk} masuk · ${rows.length - masuk} keluar · ${tgl(dari)} – ${tgl(sampai)}</p>
      <div class="tbl-wrap"><table><thead><tr><th>Tanggal</th><th>Kode</th><th>Sparepart</th><th>Merk</th><th>Jenis</th><th>Jumlah</th><th>Mesin</th><th>Petugas</th><th>Keterangan</th></tr></thead><tbody>
      ${rows.map(t => `<tr><td>${tgl(t.tanggal)}</td><td>${esc(t.spareparts?.kode)}</td><td><strong>${esc(t.spareparts?.nama)}</strong></td><td>${esc(t.spareparts?.merk || "-")}</td>
        <td><span class="badge ${t.tipe === "masuk" ? "b-ok" : "b-warn"}">${t.tipe}</span></td><td>${num(t.jumlah)} ${esc(t.spareparts?.satuan || "")}</td>
        <td>${esc(t.mesin?.nama || "-")}</td><td>${esc(t.petugas || "-")}</td><td>${esc(t.keterangan || "")}</td></tr>`).join("") || `<tr><td colspan="9" class="empty">Tidak ada transaksi pada periode ini</td></tr>`}
      </tbody></table></div>`;
  }

  const set = (a, b) => { $("#fDari").value = iso(a); $("#fSampai").value = iso(b); muat(); };
  $$("[data-p]").forEach(b => b.onclick = () => {
    const y = now.getFullYear(), m = now.getMonth(), p = b.dataset.p;
    if (p === "hari") set(now, now);
    else if (p === "7") set(new Date(y, m, now.getDate() - 6), now);
    else if (p === "bulan") set(new Date(y, m, 1), now);
    else set(new Date(y, m - 1, 1), new Date(y, m, 0));
  });
  ["#fDari", "#fSampai", "#fTipe"].forEach(id => $(id).onchange = muat);
  $("#xl").onclick = () => exportXlsx(`barang-masuk-keluar_${dari}_sd_${sampai}`, rows.map(t => ({
    Tanggal: t.tanggal, Kode: t.spareparts?.kode, "Nama Sparepart": t.spareparts?.nama, Merk: t.spareparts?.merk,
    Jenis: t.tipe === "masuk" ? "Masuk" : "Keluar", Jumlah: Number(t.jumlah), Satuan: t.spareparts?.satuan,
    Mesin: t.mesin?.nama, Petugas: t.petugas, Keterangan: t.keterangan })), true);
  muat();
}

/* ---------- mulai ---------- */
boot();
