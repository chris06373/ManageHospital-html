const ROLES = [
  "Kasir",
  "Suster",
  "Dokter Jaga",
  "Dokter Spesialis Ibu dan Anak"
];

const OFFICIAL_ROLE_SHIFTS = {
  "Kasir": { start: "07:00", end: "15:00", spansNextDay: false },
  "Suster": { start: "07:00", end: "14:00", spansNextDay: false },
  "Dokter Jaga": { start: "08:00", end: "16:00", spansNextDay: false },
  "Dokter Spesialis Ibu dan Anak": { start: "09:00", end: "17:00", spansNextDay: false }
};

const PHARMACY_CATEGORIES = [
  "Obat Umum",
  "Cold-Chain",
  "High-Alert",
  "LASA",
  "Narkotika/Psikotropika",
  "BMHP",
  "Cairan Infus"
];

const PHARMACY_TX_TYPES = [
  "Penerimaan Stok (PO)",
  "Penyesuaian Opname",
  "Retur Unit",
  "Karantina / Recall",
  "Pemusnahan"
];

const STORAGE_KEY = "cjtech_rs_sys_adm_v5";
const PAGE_SIZE = 5;

const CATEGORY_SKU_CODE = {
  "Obat Umum": "10",
  "Cold-Chain": "20",
  "High-Alert": "30",
  "LASA": "40",
  "Narkotika/Psikotropika": "50",
  "BMHP": "60",
  "Cairan Infus": "70"
};

function computeGtin13CheckDigit(base12) {
  let sum = 0;
  for (let i = 0; i < 12; i++) {
    const digit = Number(base12[i]) || 0;
    sum += (i % 2 === 0) ? digit : digit * 3;
  }
  return String((10 - (sum % 10)) % 10);
}

function generateAutoSkuGtin(category = "Obat Umum") {
  const catCode = CATEGORY_SKU_CODE[category] || "10";
  const existingSkus = new Set(state.supplies.map((s) => String(s.sku || "").trim()));
  let seq = state.supplies.length + 1;
  while (true) {
    const seqStr = String(seq).padStart(7, "0").slice(-7);
    const base12 = `899${catCode}${seqStr}`;
    const candidate = `${base12}${computeGtin13CheckDigit(base12)}`;
    if (!existingSkus.has(candidate)) return candidate;
    seq += 1;
  }
}

function excelDownloadButton(tabKey) {
  if (tabKey === "referrals") return "";
  return `<button type="button" class="btn" onclick="downloadMenuExcel('${tabKey}')">⬇ Download Excel</button>`;
}

function tableUploadRow(tabKey, colSpan) {
  if (tabKey === "referrals") return "";
  return `
    <tr class="table-upload-row no-print">
      <td colspan="${colSpan}">
        <div class="inline-upload-box">
          <span class="inline-upload-label">⬆ Upload Excel / CSV:</span>
          <input
            type="file"
            class="inline-file-input"
            accept=".xlsx,.xls,.csv"
            onchange="handleInlineTableExcelUpload(this, '${tabKey}')"
          />
          <span class="hint-text">Pilih file untuk mengimpor data langsung ke tabel ${escapeHtml(tabKey)}.</span>
        </div>
      </td>
    </tr>
  `;
}

function normalizeExcelDate(val) {
  if (!val) return "";
  if (typeof val === "number") {
    const utcDays = Math.floor(val - 25569);
    const dt = new Date(utcDays * 86400 * 1000);
    if (!Number.isNaN(dt.getTime())) return dt.toISOString().slice(0, 10);
  }
  const str = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(str)) return str.slice(0, 10);
  const parsed = new Date(str);
  if (!Number.isNaN(parsed.getTime())) return parsed.toISOString().slice(0, 10);
  return "";
}

window.downloadMenuExcel = function (tab) {
  if (tab === "referrals") return;
  let sheetName = "Data";
  let fileName = `CJTech_RS_${tab}_${todayDateParts().dateStr}.xlsx`;
  let rows = [];

  if (tab === "triage") {
    sheetName = "Triase_Pasien";
    fileName = `Triase_Pasien_${todayDateParts().dateStr}.xlsx`;
    rows = state.patients.length ? state.patients.map((p) => ({
      "ID Pasien": p.id,
      "Nama Pasien": p.name,
      "Triase (red/amber/green)": p.triage,
      "ID Kamar": p.bedId,
      "Bangsal / Unit": p.ward,
      "Dokter Jaga": p.doctorName,
      "Suster Jaga": p.nurseName,
      "Status (active/discharged)": p.status,
      "Waktu Kejadian (YYYY-MM-DDTHH:mm)": p.eventTime,
      "Catatan Serah Terima": p.handoverNote || ""
    })) : [{
      "ID Pasien": "",
      "Nama Pasien": "Contoh Pasien",
      "Triase (red/amber/green)": "amber",
      "ID Kamar": "BD-RM01",
      "Bangsal / Unit": "IGD",
      "Dokter Jaga": "dr. Andi",
      "Suster Jaga": "Ns. Sari",
      "Status (active/discharged)": "active",
      "Waktu Kejadian (YYYY-MM-DDTHH:mm)": nowLocalInputValue(),
      "Catatan Serah Terima": "Observasi tanda vital"
    }];
  } else if (tab === "beds") {
    sheetName = "Manajemen_Bed";
    fileName = `Manajemen_Bed_${todayDateParts().dateStr}.xlsx`;
    rows = state.beds.length ? state.beds.map((b) => ({
      "ID Kamar": b.id,
      "Bangsal / Unit": b.ward,
      "Status (free/occupied/cleaning/discharged)": b.status
    })) : [{
      "ID Kamar": "BD-RM01",
      "Bangsal / Unit": "Rawat Inap Umum",
      "Status (free/occupied/cleaning/discharged)": "free"
    }];
  } else if (tab === "pharmacy") {
    sheetName = "Farmasi_ColdChain";
    fileName = `Farmasi_ColdChain_${todayDateParts().dateStr}.xlsx`;
    rows = state.supplies.length ? state.supplies.map((raw) => {
      const s = normalizeSupplyItem(raw);
      return {
        "ID Item": s.id,
        "Kode SKU / GTIN": s.sku || generateAutoSkuGtin(s.category),
        "Nama Item": s.name,
        "Kategori": s.category,
        "Satuan": s.unit,
        "Nomor Batch": s.batchNo,
        "Tanggal Kedaluwarsa (YYYY-MM-DD)": s.expiryDate,
        "Stok": s.qty,
        "Minimum": s.min,
        "Maksimum": s.maxQty,
        "Lokasi Penyimpanan": s.storage,
        "Target Suhu": s.tempRange,
        "Status Suhu (normal/excursion/none)": s.tempStatus,
        "Karantina (Ya/Tidak)": s.quarantined ? "Ya" : "Tidak",
        "Jenis Transaksi": s.txType,
        "No Dokumen / Referensi": s.docRef,
        "Pemasok / Unit Asal-Tujuan": s.sourceDest
      };
    }) : [{
      "ID Item": "",
      "Kode SKU / GTIN": generateAutoSkuGtin("Obat Umum"),
      "Nama Item": "Paracetamol 500mg Tablet",
      "Kategori": "Obat Umum",
      "Satuan": "Box",
      "Nomor Batch": "BATCH-001",
      "Tanggal Kedaluwarsa (YYYY-MM-DD)": "2027-12-31",
      "Stok": 100,
      "Minimum": 20,
      "Maksimum": 200,
      "Lokasi Penyimpanan": "Gudang Farmasi",
      "Target Suhu": "15°C - 25°C",
      "Status Suhu (normal/excursion/none)": "none",
      "Karantina (Ya/Tidak)": "Tidak",
      "Jenis Transaksi": "Penerimaan Stok (PO)",
      "No Dokumen / Referensi": "PO-2026-001",
      "Pemasok / Unit Asal-Tujuan": "PT Kimia Farma"
    }];
  } else if (tab === "staff") {
    sheetName = "SDM_Shift";
    fileName = `SDM_Shift_${todayDateParts().dateStr}.xlsx`;
    rows = state.staff.length ? state.staff.map((st) => ({
      "ID Staf": st.id,
      "Nama Staf": st.name,
      "Peran": st.role,
      "Status (onduty/oncall/off)": st.status,
      "Waktu Jaga Dari (YYYY-MM-DDTHH:mm)": st.shiftStart || "",
      "Waktu Jaga Sampai (YYYY-MM-DDTHH:mm)": st.shiftEnd || "",
      "Informasi Libur": st.offInfo || ""
    })) : [{
      "ID Staf": "",
      "Nama Staf": "dr. Budi Santoso",
      "Peran": "Dokter Jaga",
      "Status (onduty/oncall/off)": "onduty",
      "Waktu Jaga Dari (YYYY-MM-DDTHH:mm)": getOfficialShiftRange("Dokter Jaga").start,
      "Waktu Jaga Sampai (YYYY-MM-DDTHH:mm)": getOfficialShiftRange("Dokter Jaga").end,
      "Informasi Libur": ""
    }];
  }

  if (window.XLSX) {
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
    XLSX.writeFile(wb, fileName);
  } else {
    const headers = Object.keys(rows[0] || {});
    const csv = [
      headers.join(","),
      ...rows.map((r) => headers.map((h) => `"${String(r[h] ?? "").replace(/"/g, '""')}"`).join(","))
    ].join("\n");
    const blob = new Blob(["\uFEFF" + csv], { type: "text/csv;charset=utf-8;" });
    const link = document.createElement("a");
    link.href = URL.createObjectURL(blob);
    link.download = fileName.replace(".xlsx", ".csv");
    link.click();
  }
  addNotification(`Export Excel menu ${sheetName} (${rows.length} baris) berhasil diunduh.`);
  saveState();
};

window.handleInlineTableExcelUpload = async function (inputEl, tab) {
  const file = inputEl && inputEl.files && inputEl.files[0];
  if (!file || !tab || tab === "referrals") return;

  try {
    if (!window.XLSX) {
      alert("Pustaka Excel (SheetJS) belum termuat. Pastikan koneksi internet aktif saat memuat halaman.");
      inputEl.value = "";
      return;
    }
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: "array" });
    const firstSheet = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(firstSheet, { defval: "" });

    if (!rows.length) {
      alert("File Excel kosong.");
      inputEl.value = "";
      return;
    }

    let importedCount = 0;

    if (tab === "beds") {
      rows.forEach((r) => {
        const ward = String(r["Bangsal / Unit"] || r["Bangsal"] || "").trim();
        if (!ward) return;
        const rawStatus = String(r["Status (free/occupied/cleaning/discharged)"] || r["Status"] || "free").toLowerCase().trim();
        const status = ["free", "occupied", "cleaning", "discharged"].includes(rawStatus) ? rawStatus : "free";
        const id = String(r["ID Kamar"] || "").trim() || nextBedId();
        const existing = state.beds.find((b) => b.id === id);
        if (existing) {
          existing.ward = ward;
          existing.status = status;
          existing.eventTime = nowLocalInputValue();
        } else {
          state.beds.unshift({ id, ward, status, eventTime: nowLocalInputValue() });
        }
        importedCount++;
      });
    } else if (tab === "staff") {
      rows.forEach((r) => {
        const name = String(r["Nama Staf"] || r["Nama"] || "").trim();
        if (!name) return;
        const roleRaw = String(r["Peran"] || ROLES[0]).trim();
        const role = ROLES.includes(roleRaw) ? roleRaw : ROLES[0];
        const stRaw = String(r["Status (onduty/oncall/off)"] || r["Status"] || "onduty").toLowerCase().trim();
        const status = ["onduty", "oncall", "off"].includes(stRaw) ? stRaw : "onduty";
        const official = getOfficialShiftRange(role);
        const shiftStart = String(r["Waktu Jaga Dari (YYYY-MM-DDTHH:mm)"] || "").trim() || official.start;
        const shiftEnd = String(r["Waktu Jaga Sampai (YYYY-MM-DDTHH:mm)"] || "").trim() || official.end;
        const offInfo = String(r["Informasi Libur"] || "").trim();
        const id = String(r["ID Staf"] || "").trim() || `ST-${Date.now().toString().slice(-4)}-${importedCount}`;
        const existing = state.staff.find((s) => s.id === id);
        if (existing) {
          Object.assign(existing, { name, role, status, shiftStart, shiftEnd, offInfo, eventTime: nowLocalInputValue() });
        } else {
          state.staff.unshift({ id, name, role, status, shiftStart, shiftEnd, offInfo, eventTime: nowLocalInputValue() });
        }
        importedCount++;
      });
    } else if (tab === "pharmacy") {
      rows.forEach((r) => {
        const name = String(r["Nama Item"] || "").trim();
        if (!name) return;
        const catRaw = String(r["Kategori"] || "Obat Umum").trim();
        const category = PHARMACY_CATEGORIES.includes(catRaw) ? catRaw : "Obat Umum";
        const skuInput = String(r["Kode SKU / GTIN"] || r["SKU"] || "").trim();
        const sku = skuInput || generateAutoSkuGtin(category);
        const tempRaw = String(r["Status Suhu (normal/excursion/none)"] || "normal").toLowerCase().trim();
        const tempStatus = ["normal", "excursion", "none"].includes(tempRaw) ? tempRaw : "normal";
        const qRaw = String(r["Karantina (Ya/Tidak)"] || "").toLowerCase().trim();
        const quarantined = qRaw === "ya" || qRaw === "true" || qRaw === "1";

        const payload = normalizeSupplyItem({
          id: String(r["ID Item"] || "").trim() || `MED-${Date.now().toString().slice(-4)}-${importedCount}`,
          sku,
          name,
          category,
          unit: String(r["Satuan"] || "Unit").trim(),
          batchNo: String(r["Nomor Batch"] || "").trim(),
          expiryDate: normalizeExcelDate(r["Tanggal Kedaluwarsa (YYYY-MM-DD)"]),
          qty: Number(r["Stok"]) || 0,
          min: Number(r["Minimum"]) || 0,
          maxQty: Number(r["Maksimum"]) || 0,
          storage: String(r["Lokasi Penyimpanan"] || "Gudang Farmasi").trim(),
          tempRange: String(r["Target Suhu"] || "").trim(),
          tempStatus,
          quarantined,
          txType: String(r["Jenis Transaksi"] || "Penerimaan Stok (PO)").trim(),
          docRef: String(r["No Dokumen / Referensi"] || "").trim(),
          sourceDest: String(r["Pemasok / Unit Asal-Tujuan"] || "").trim()
        });

        const existing = state.supplies.find((s) => s.id === payload.id || (s.sku && s.sku === payload.sku));
        if (existing) {
          Object.assign(existing, { ...payload, id: existing.id });
        } else {
          state.supplies.unshift(payload);
        }
        importedCount++;
      });
    } else if (tab === "triage") {
      rows.forEach((r) => {
        const name = String(r["Nama Pasien"] || "").trim();
        if (!name) return;
        const triRaw = String(r["Triase (red/amber/green)"] || "green").toLowerCase().trim();
        const triage = ["red", "amber", "green"].includes(triRaw) ? triRaw : "green";
        const stRaw = String(r["Status (active/discharged)"] || "active").toLowerCase().trim();
        const status = ["active", "discharged"].includes(stRaw) ? stRaw : "active";
        const bedId = String(r["ID Kamar"] || "-").trim();
        const ward = String(r["Bangsal / Unit"] || "IGD").trim();
        const doctorName = String(r["Dokter Jaga"] || "-").trim();
        const nurseName = String(r["Suster Jaga"] || "-").trim();
        const eventTime = String(r["Waktu Kejadian (YYYY-MM-DDTHH:mm)"] || "").trim() || nowLocalInputValue();
        const handoverNote = String(r["Catatan Serah Terima"] || "").trim();
        const id = String(r["ID Pasien"] || "").trim() || `PT-${Date.now().toString().slice(-4)}-${importedCount}`;

        const existing = state.patients.find((p) => p.id === id);
        if (existing) {
          Object.assign(existing, { name, triage, bedId, ward, doctorName, nurseName, status, eventTime, handoverNote });
        } else {
          state.patients.unshift({ id, name, triage, bedId, ward, doctorName, nurseName, status, eventTime, handoverNote });
          if (status === "active") {
            const bed = state.beds.find((b) => b.id === bedId && b.status === "free");
            if (bed) {
              bed.status = "occupied";
              bed.eventTime = eventTime;
            }
          }
        }
        importedCount++;
      });
    }

    addNotification(`Upload Excel menu ${tab}: ${importedCount} data berhasil diproses dari ${file.name}.`);
    saveState();
    renderKPIs();
    renderTab();
  } catch (err) {
    alert(`Gagal membaca file Excel: ${err.message}`);
  } finally {
    inputEl.value = "";
  }
};

function nowLocalInputValue() {
  const d = new Date();
  d.setMinutes(d.getMinutes() - d.getTimezoneOffset());
  return d.toISOString().slice(0, 16);
}

function todayDateParts() {
  const now = new Date();
  const yyyy = String(now.getFullYear());
  const mm = String(now.getMonth() + 1).padStart(2, "0");
  const dd = String(now.getDate()).padStart(2, "0");
  const hh = String(now.getHours()).padStart(2, "0");
  const min = String(now.getMinutes()).padStart(2, "0");
  return {
    dateStr: `${yyyy}-${mm}-${dd}`,
    timeStr: `${hh}:${min}`,
    dtStr: `${yyyy}-${mm}-${dd}T${hh}:${min}`
  };
}

function nextDayDateStr(dateStr) {
  const [y, m, d] = dateStr.split("-").map(Number);
  const dt = new Date(y, (m || 1) - 1, (d || 1) + 1);
  const yyyy = String(dt.getFullYear());
  const mm = String(dt.getMonth() + 1).padStart(2, "0");
  const dd = String(dt.getDate()).padStart(2, "0");
  return `${yyyy}-${mm}-${dd}`;
}

function splitDateTime(dtVal, fallbackDate, fallbackTime) {
  if (typeof dtVal === "string" && dtVal.includes("T")) {
    const [dPart, tPart] = dtVal.split("T");
    return {
      date: dPart || fallbackDate,
      time: (tPart || fallbackTime).slice(0, 5)
    };
  }
  return { date: fallbackDate, time: fallbackTime };
}

function combineDateTime(dateVal, timeVal, fallbackDt) {
  if (dateVal && timeVal) return `${dateVal}T${timeVal.slice(0, 5)}`;
  return fallbackDt || nowLocalInputValue();
}

function getOfficialShiftRange(role) {
  const cfg = OFFICIAL_ROLE_SHIFTS[role] || { start: "08:00", end: "16:00", spansNextDay: false };
  const today = todayDateParts();
  const start = `${today.dateStr}T${cfg.start}`;
  const endDate = cfg.spansNextDay || cfg.end <= cfg.start ? nextDayDateStr(today.dateStr) : today.dateStr;
  const end = `${endDate}T${cfg.end}`;
  return { start, end, startTime: cfg.start, endTime: cfg.end };
}

function formatDateTime(val) {
  if (!val) return "-";
  const d = new Date(val);
  if (Number.isNaN(d.getTime())) return String(val);
  return d.toLocaleString("id-ID", {
    day: "2-digit", month: "short", year: "numeric",
    hour: "2-digit", minute: "2-digit"
  });
}

function formatDateOnly(val) {
  if (!val) return "-";
  const d = new Date(`${val}T00:00:00`);
  if (Number.isNaN(d.getTime())) return String(val);
  return d.toLocaleDateString("id-ID", {
    day: "2-digit", month: "short", year: "numeric"
  });
}

function getExpiryInfo(expiryDate) {
  if (!expiryDate) {
    return { code: "none", label: "Belum diatur", cls: "p-neutral", days: null };
  }
  const exp = new Date(`${expiryDate}T23:59:59`);
  if (Number.isNaN(exp.getTime())) {
    return { code: "none", label: String(expiryDate), cls: "p-neutral", days: null };
  }
  const now = new Date();
  const diffDays = Math.ceil((exp.getTime() - now.getTime()) / (1000 * 60 * 60 * 24));
  if (diffDays < 0) {
    return { code: "expired", label: "Kedaluwarsa", cls: "p-red", days: diffDays };
  }
  if (diffDays <= 90) {
    return { code: "near", label: `Sisa ${diffDays} hr`, cls: "p-amber", days: diffDays };
  }
  return { code: "ok", label: "FEFO Aman", cls: "p-green", days: diffDays };
}

function normalizeSupplyItem(s) {
  return {
    ...s,
    sku: s.sku || "",
    category: s.category || "Obat Umum",
    unit: s.unit || "Unit",
    batchNo: s.batchNo || "",
    expiryDate: s.expiryDate || "",
    qty: Number(s.qty) || 0,
    min: Number(s.min) || 0,
    maxQty: s.maxQty !== undefined && s.maxQty !== "" ? Number(s.maxQty) : 0,
    storage: s.storage || "",
    tempRange: s.tempRange || "",
    tempStatus: s.tempStatus || "normal",
    quarantined: Boolean(s.quarantined),
    txType: s.txType || "Penerimaan Stok (PO)",
    docRef: s.docRef || "",
    sourceDest: s.sourceDest || ""
  };
}

function getPharmacyItemStatus(s) {
  const item = normalizeSupplyItem(s);
  const exp = getExpiryInfo(item.expiryDate);
  if (item.quarantined || exp.code === "expired") {
    return { label: "Karantina / Exp", cls: "p-red", isCritical: true, exp };
  }
  if (item.tempStatus === "excursion") {
    return { label: "Ekskursi Suhu", cls: "p-red", isCritical: true, exp };
  }
  if (item.qty <= item.min) {
    return { label: "Stok Kritis", cls: "p-red", isCritical: true, exp };
  }
  if (exp.code === "near") {
    return { label: "Mendekati Exp", cls: "p-amber", isCritical: false, exp };
  }
  return { label: "Aman", cls: "p-green", isCritical: false, exp };
}

function createEmptyState() {
  return {
    lang: "id",
    activeTab: "triage",
    envMode: "indoor",
    triagePage: 1,
    bedSeq: 0,
    lastIp: "127.0.0.1 (Lokal)",
    notifications: [],
    patients: [],
    beds: [],
    supplies: [],
    referrals: [],
    staff: []
  };
}

let state = loadState();
let searchQuery = "";
let modalContext = null;
let notifOpen = false;

function loadState() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return createEmptyState();
    const parsed = JSON.parse(raw);
    return {
      ...createEmptyState(),
      ...parsed,
      triagePage: Number(parsed.triagePage) > 0 ? Number(parsed.triagePage) : 1,
      bedSeq: Number(parsed.bedSeq) >= 0 ? Number(parsed.bedSeq) : 0,
      lastIp: typeof parsed.lastIp === "string" && parsed.lastIp.trim() ? parsed.lastIp.trim() : "127.0.0.1 (Lokal)",
      notifications: Array.isArray(parsed.notifications)
        ? parsed.notifications.map((n) => ({ ...n, read: Boolean(n.read) }))
        : [],
      patients: Array.isArray(parsed.patients) ? parsed.patients : [],
      beds: Array.isArray(parsed.beds) ? parsed.beds : [],
      supplies: Array.isArray(parsed.supplies) ? parsed.supplies.map(normalizeSupplyItem) : [],
      referrals: Array.isArray(parsed.referrals) ? parsed.referrals : [],
      staff: Array.isArray(parsed.staff) ? parsed.staff : []
    };
  } catch {
    return createEmptyState();
  }
}

function saveState() {
  try { localStorage.setItem(STORAGE_KEY, JSON.stringify(state)); } catch {}
}

async function detectClientIpAddress() {
  if (!navigator.onLine) {
    state.lastIp = "127.0.0.1 (Offline)";
    saveState();
    return state.lastIp;
  }
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 2500);
  try {
    const res = await fetch("https://api.ipify.org?format=json", { signal: controller.signal });
    if (res.ok) {
      const data = await res.json();
      if (data && data.ip) {
        state.lastIp = String(data.ip);
        saveState();
        return state.lastIp;
      }
    }
  } catch {
  } finally {
    clearTimeout(timer);
  }
  state.lastIp = "127.0.0.1 (Lokal)";
  saveState();
  return state.lastIp;
}

function addNotification(message, ipAddress) {
  state.notifications.unshift({
    id: `NTF-${Date.now().toString().slice(-5)}-${Math.floor(Math.random() * 90 + 10)}`,
    message,
    ip: ipAddress || state.lastIp || "127.0.0.1 (Lokal)",
    time: formatDateTime(new Date().toISOString()),
    read: false
  });
  renderNotifications();
}

function markAllNotificationsRead() {
  let changed = false;
  state.notifications.forEach((n) => {
    if (!n.read) {
      n.read = true;
      changed = true;
    }
  });
  if (changed) saveState();
}

function renderNotifications() {
  const btn = document.getElementById("notifToggleBtn");
  const pop = document.getElementById("notifPopover");
  const unreadCount = state.notifications.filter((n) => !n.read).length;
  if (btn) {
    btn.textContent = `Notifikasi (${unreadCount})`;
    btn.setAttribute("aria-expanded", String(notifOpen));
  }
  if (!pop) return;
  pop.classList.toggle("open", notifOpen);
  if (!notifOpen) {
    pop.innerHTML = "";
    return;
  }
  pop.innerHTML = `
    <div class="notif-header">
      <span>Riwayat Aktivitas (${state.notifications.length} total · ${unreadCount} belum terbaca)</span>
    </div>
    ${state.notifications.length
      ? state.notifications.map((n) => `
          <div class="notif-item ${n.read ? "" : "unread"}">
            <div class="notif-top">
              <strong>${escapeHtml(n.message)}</strong>
              <span class="notif-read-tag">${n.read ? "Terbaca" : "Baru"}</span>
            </div>
            <div class="notif-meta">IP: ${escapeHtml(n.ip)} · ${escapeHtml(n.time)}</div>
          </div>
        `).join("")
      : `<div class="empty" style="padding:12px;">Belum ada notifikasi.</div>`
    }
  `;
}

function previewNextBedId() {
  const nextNum = (Number(state.bedSeq) || 0) + 1;
  return `BD-RM${String(nextNum).padStart(2, "0")}`;
}

function nextBedId() {
  state.bedSeq += 1;
  return `BD-RM${String(state.bedSeq).padStart(2, "0")}`;
}

function getAdmissionBlockers() {
  const freeBeds = state.beds.filter((b) => b.status === "free");
  const activeDoctors = state.staff.filter((s) => s.status === "onduty" && s.role === "Dokter Jaga");
  const activeNurses = state.staff.filter((s) => s.status === "onduty" && s.role === "Suster");
  const reasons = [];
  if (!freeBeds.length) reasons.push("Kamar tersedia (Tersedia)");
  if (!activeDoctors.length) reasons.push("Dokter Jaga (Bertugas)");
  if (!activeNurses.length) reasons.push("Suster Jaga (Bertugas)");
  return { canAdmit: reasons.length === 0, reasons, freeBeds, activeDoctors, activeNurses };
}

function applyEnvMode() {
  const isOutdoor = state.envMode === "outdoor";
  document.body.classList.toggle("outdoor-mode", isOutdoor);
  document.getElementById("envBadge").textContent = isOutdoor ? "Outdoor" : "Indoor";
  document.getElementById("envToggleBtn").textContent = isOutdoor ? "Mode Indoor" : "Mode Outdoor";
}

function updateNetworkBadge() {
  const badge = document.getElementById("netBadge");
  const online = navigator.onLine;
  badge.textContent = online ? "Terhubung" : "Mode Offline (Lokal)";
  badge.classList.toggle("offline", !online);
}

function renderKPIs() {
  const freeBeds = state.beds.filter((b) => b.status === "free").length;
  const occupiedBeds = state.beds.filter((b) => b.status === "occupied").length;
  document.getElementById("kpiBedsVal").textContent = `${freeBeds}/${state.beds.length}`;
  document.getElementById("kpiBedsMeta").textContent = `${occupiedBeds} terisi`;

  const activePt = state.patients.filter((p) => p.status === "active").length;
  const redPt = state.patients.filter((p) => p.status === "active" && p.triage === "red").length;
  document.getElementById("kpiPatientsVal").textContent = activePt;
  document.getElementById("kpiPatientsMeta").textContent = `Merah (Segera): ${redPt}`;

  const lowStock = state.supplies.filter((s) => getPharmacyItemStatus(s).isCritical).length;
  document.getElementById("kpiStockVal").textContent = lowStock;
  document.getElementById("kpiStockMeta").textContent = `${state.supplies.length} items`;

  const onDuty = state.staff.filter((s) => s.status === "onduty").length;
  document.getElementById("kpiStaffVal").textContent = onDuty;
  document.getElementById("kpiStaffMeta").textContent = `${state.staff.length} total`;

  const activeRef = state.referrals.filter((r) => r.status !== "completed").length;
  document.getElementById("kpiRefVal").textContent = activeRef;
  document.getElementById("kpiRefMeta").textContent = `${state.referrals.length} total`;
}

function matchesSearch(obj) {
  if (!searchQuery.trim()) return true;
  const q = searchQuery.toLowerCase();
  return Object.values(obj).some((v) => String(v ?? "").toLowerCase().includes(q));
}

function triageBadge(level) {
  if (level === "red") return `<span class="pill p-red">Merah (Segera)</span>`;
  if (level === "amber") return `<span class="pill p-amber">Kuning (Mendesak)</span>`;
  return `<span class="pill p-green">Hijau (Stabil)</span>`;
}

function handoverCell(item) {
  return `
    <div><strong>${escapeHtml(formatDateTime(item.eventTime))}</strong></div>
    <span class="sub-note">${escapeHtml(item.handoverNote || "-")}</span>
  `;
}

function renderPagination(totalItems, currentPage, onPageChange) {
  const totalPages = Math.max(1, Math.ceil(totalItems / PAGE_SIZE));
  const safePage = Math.min(Math.max(1, currentPage), totalPages);
  let numsHtml = "";
  for (let p = 1; p <= totalPages; p++) {
    numsHtml += `<button type="button" class="btn page-num ${p === safePage ? "active" : ""}" data-page="${p}">${p}</button>`;
  }

  setTimeout(() => {
    const prevBtn = document.getElementById("prevPageBtn");
    const nextBtn = document.getElementById("nextPageBtn");
    if (prevBtn) { prevBtn.disabled = safePage <= 1; prevBtn.addEventListener("click", () => onPageChange(safePage - 1)); }
    if (nextBtn) { nextBtn.disabled = safePage >= totalPages; nextBtn.addEventListener("click", () => onPageChange(safePage + 1)); }
    document.querySelectorAll(".page-num").forEach((b) => b.addEventListener("click", () => onPageChange(Number(b.dataset.page))));
  }, 0);

  return `
    <div class="pagination-bar">
      <span>Halaman ${safePage} dari ${totalPages} (${totalItems} data)</span>
      <div class="page-buttons">
        <button type="button" class="btn" id="prevPageBtn">Sebelumnya</button>
        ${numsHtml}
        <button type="button" class="btn" id="nextPageBtn">Berikutnya</button>
      </div>
    </div>
  `;
}

function renderTab() {
  const container = document.getElementById("tabContent");
  const tab = state.activeTab;

  if (tab === "triage") {
    const check = getAdmissionBlockers();
    const filtered = state.patients.filter(matchesSearch);
    const totalPages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
    if (state.triagePage > totalPages) state.triagePage = totalPages;
    const startIdx = (state.triagePage - 1) * PAGE_SIZE;
    const rows = filtered.slice(startIdx, startIdx + PAGE_SIZE);

    container.innerHTML = `
      <div class="panel-head">
        <h2 class="panel-title">Triase &amp; Pasien</h2>
        <div class="toolbar">
          <input class="search-input" id="searchBox" value="${escapeHtml(searchQuery)}" placeholder="Cari nama, ID, unit, atau catatan..." />
          ${excelDownloadButton("triage")}
          <button class="btn btn-primary" id="openAddBtn" ${check.canAdmit ? "" : "disabled"}>+ Registrasi Pasien</button>
        </div>
      </div>
      ${!check.canAdmit ? `
        <div class="alert-box">
          Pasien belum bisa masuk. Syarat wajib yang belum terpenuhi: ${escapeHtml(check.reasons.join(", "))}.
        </div>
      ` : ""}
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>ID</th>
              <th>Nama Pasien</th>
              <th>Triase</th>
              <th>Kamar / Unit</th>
              <th>Status</th>
              <th>Waktu Kejadian &amp; Serah Terima</th>
              <th class="no-print">Aksi</th>
            </tr>
          </thead>
          <tbody>
            ${tableUploadRow("triage", 7)}
            ${rows.length ? rows.map((p) => {
              const isDischarged = p.status === "discharged";
              return `
                <tr>
                  <td><strong>${escapeHtml(p.id)}</strong></td>
                  <td>${escapeHtml(p.name)}</td>
                  <td>${triageBadge(p.triage)}</td>
                  <td>
                    <div><strong>${escapeHtml(p.bedId || "-")}</strong> · ${escapeHtml(p.ward)}</div>
                    <span class="sub-note">Dr: ${escapeHtml(p.doctorName || "-")} | Ns: ${escapeHtml(p.nurseName || "-")}</span>
                  </td>
                  <td><span class="pill ${isDischarged ? "p-neutral" : "p-green"}">${isDischarged ? "Pulang" : "Aktif"}</span></td>
                  <td>${handoverCell(p)}</td>
                  <td class="no-print">
                    <div class="action-group">
                      ${isDischarged
                        ? `
                          <button class="btn" onclick="openPatientDetail('${p.id}')">Detail Pasien</button>
                          <button class="btn btn-primary" onclick="printPatient('${p.id}')">Print</button>
                        `
                        : `
                          <button class="btn" onclick="openEditModal('triage', '${p.id}')">Edit</button>
                          <button class="btn" onclick="dischargePatient('${p.id}')">Update Status (Pulang)</button>
                        `
                      }
                    </div>
                  </td>
                </tr>
              `;
            }).join("") : `<tr><td colspan="7" class="empty">Belum ada data.</td></tr>`}
          </tbody>
        </table>
      </div>
      ${renderPagination(filtered.length, state.triagePage, (newPage) => {
        state.triagePage = newPage;
        saveState();
        renderTab();
      })}
    `;
  } else if (tab === "beds") {
    const rows = state.beds.filter(matchesSearch);
    container.innerHTML = `
      <div class="panel-head">
        <h2 class="panel-title">Manajemen Bed</h2>
        <div class="toolbar">
          <input class="search-input" id="searchBox" value="${escapeHtml(searchQuery)}" placeholder="Cari ID kamar atau unit..." />
          ${excelDownloadButton("beds")}
          <button class="btn btn-primary" id="openAddBtn">+ Tambah Bed</button>
        </div>
      </div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>ID Kamar</th>
              <th>Bangsal / Unit</th>
              <th>Status</th>
              <th>Aksi</th>
            </tr>
          </thead>
          <tbody>
            ${tableUploadRow("beds", 4)}
            ${rows.length ? rows.map((b) => {
              const isLocked = b.status === "occupied" || b.status === "discharged";
              const cls = b.status === "free" ? "p-green" : b.status === "occupied" ? "p-red" : b.status === "discharged" ? "p-neutral" : "p-amber";
              const lbl = b.status === "free" ? "Tersedia" : b.status === "occupied" ? "Terisi" : b.status === "discharged" ? "Pulang" : "Sanitasi";
              return `
                <tr>
                  <td><strong>${escapeHtml(b.id)}</strong></td>
                  <td>${escapeHtml(b.ward)}</td>
                  <td><span class="pill ${cls}">${lbl}</span></td>
                  <td>
                    <div class="action-group">
                      ${isLocked
                        ? `<button class="btn" disabled>Terkunci</button>`
                        : `<button class="btn" onclick="openEditModal('beds', '${b.id}')">Edit</button>`
                      }
                    </div>
                  </td>
                </tr>
              `;
            }).join("") : `<tr><td colspan="4" class="empty">Belum ada data bed.</td></tr>`}
          </tbody>
        </table>
      </div>
    `;
  } else if (tab === "pharmacy") {
    const normalizedAll = state.supplies.map(normalizeSupplyItem);
    const criticalCount = normalizedAll.filter((s) => s.qty <= s.min).length;
    const nearExpCount = normalizedAll.filter((s) => getExpiryInfo(s.expiryDate).code === "near").length;
    const expiredOrQuarantineCount = normalizedAll.filter(
      (s) => s.quarantined || getExpiryInfo(s.expiryDate).code === "expired"
    ).length;
    const excursionCount = normalizedAll.filter((s) => s.tempStatus === "excursion").length;

    const rows = normalizedAll.filter(matchesSearch);

    container.innerHTML = `
      <div class="panel-head">
        <h2 class="panel-title">Farmasi &amp; Cold-Chain</h2>
        <div class="toolbar">
          <input class="search-input" id="searchBox" value="${escapeHtml(searchQuery)}" placeholder="Cari SKU, batch, item, kategori, atau penyimpanan..." />
          ${excelDownloadButton("pharmacy")}
          <button class="btn btn-primary" id="openAddBtn">+ Tambah Item</button>
        </div>
      </div>
      <div class="pharm-summary-strip">
        <span class="pharm-chip ${criticalCount > 0 ? "danger" : ""}">Stok Kritis: ${criticalCount}</span>
        <span class="pharm-chip ${nearExpCount > 0 ? "warn" : ""}">Mendekati Exp (≤90 hr): ${nearExpCount}</span>
        <span class="pharm-chip ${expiredOrQuarantineCount > 0 ? "danger" : ""}">Kedaluwarsa / Karantina: ${expiredOrQuarantineCount}</span>
        <span class="pharm-chip ${excursionCount > 0 ? "danger" : ""}">Ekskursi Suhu: ${excursionCount}</span>
      </div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>ID / SKU &amp; Item</th>
              <th>Kategori &amp; Risiko</th>
              <th>Batch &amp; Exp. (FEFO)</th>
              <th>Stok / Min / Max</th>
              <th>Penyimpanan &amp; Suhu</th>
              <th>Status</th>
              <th>Referensi &amp; Sumber/Tujuan</th>
              <th>Aksi</th>
            </tr>
          </thead>
          <tbody>
            ${tableUploadRow("pharmacy", 8)}
            ${rows.length ? rows.map((s) => {
              const st = getPharmacyItemStatus(s);
              const riskPillCls = (s.category === "High-Alert" || s.category === "Narkotika/Psikotropika")
                ? "p-red"
                : (s.category === "Cold-Chain" || s.category === "LASA")
                  ? "p-amber"
                  : "p-neutral";
              const tempBadge = s.tempStatus === "excursion"
                ? `<span class="pill p-red">Ekskursi Suhu</span>`
                : s.tempStatus === "normal"
                  ? `<span class="pill p-green">Suhu Normal</span>`
                  : `<span class="pill p-neutral">Non Cold-Chain</span>`;
              const maxLabel = s.maxQty > 0 ? ` / Max ${s.maxQty}` : "";

              return `
                <tr>
                  <td>
                    <strong>${escapeHtml(s.id)}</strong> · ${escapeHtml(s.name)}
                    <span class="sub-note">SKU/GTIN: ${escapeHtml(s.sku || "-")}</span>
                  </td>
                  <td>
                    <span class="pill ${riskPillCls}">${escapeHtml(s.category)}</span>
                    <span class="sub-note">Satuan: ${escapeHtml(s.unit)}</span>
                  </td>
                  <td>
                    <div><strong>${escapeHtml(s.batchNo || "-")}</strong></div>
                    <span class="sub-note">Exp: ${escapeHtml(formatDateOnly(s.expiryDate))}</span>
                    <div class="pill-stack">
                      <span class="pill ${st.exp.cls}">${escapeHtml(st.exp.label)}</span>
                    </div>
                  </td>
                  <td>
                    <strong>${s.qty}</strong> / ${s.min}${maxLabel}
                    <span class="sub-note">Satuan: ${escapeHtml(s.unit)}</span>
                  </td>
                  <td>
                    <div><strong>${escapeHtml(s.storage || "-")}</strong></div>
                    <span class="sub-note">Target: ${escapeHtml(s.tempRange || "-")}</span>
                    <div class="pill-stack">${tempBadge}</div>
                  </td>
                  <td><span class="pill ${st.cls}">${escapeHtml(st.label)}</span></td>
                  <td>
                    <div><strong>${escapeHtml(s.txType)}</strong></div>
                    <span class="sub-note">Ref: ${escapeHtml(s.docRef || "-")}</span>
                    <span class="sub-note">Pihak: ${escapeHtml(s.sourceDest || "-")}</span>
                  </td>
                  <td>
                    <div class="action-group">
                      <button class="btn" onclick="adjustStock('${s.id}', -1)">-1 Pakai</button>
                      <button class="btn" onclick="adjustStock('${s.id}', 10)">+10 Stok</button>
                      <button class="btn" onclick="toggleQuarantineSupply('${s.id}')">${s.quarantined ? "Lepas Karantina" : "Karantina"}</button>
                      <button class="btn" onclick="openSupplyDetail('${s.id}')">Detail</button>
                      <button class="btn" onclick="openEditModal('pharmacy', '${s.id}')">Edit</button>
                    </div>
                  </td>
                </tr>
              `;
            }).join("") : `<tr><td colspan="8" class="empty">Belum ada data farmasi.</td></tr>`}
          </tbody>
        </table>
      </div>
    `;
  } else if (tab === "referrals") {
    const rows = state.referrals.filter(matchesSearch);
    container.innerHTML = `
      <div class="panel-head">
        <h2 class="panel-title">Rujukan &amp; Ambulans</h2>
        <div class="toolbar">
          <input class="search-input" id="searchBox" value="${escapeHtml(searchQuery)}" placeholder="Cari pasien atau RS tujuan..." />
          <button class="btn btn-primary" id="openAddBtn">+ Buat Rujukan</button>
        </div>
      </div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>ID</th><th>Pasien</th><th>RS Tujuan / Moda</th><th>Status</th><th>Waktu Kejadian &amp; Serah Terima</th><th>Aksi</th>
            </tr>
          </thead>
          <tbody>
            ${rows.length ? rows.map((r) => {
              const map = {
                pending: ["p-amber", "Menunggu Evakuasi"],
                enroute: ["p-red", "Dalam Perjalanan"],
                completed: ["p-green", "Tiba / Selesai"]
              };
              const [cls, lbl] = map[r.status] || map.pending;
              return `
                <tr>
                  <td><strong>${escapeHtml(r.id)}</strong></td>
                  <td>${escapeHtml(r.patient)}</td>
                  <td>${escapeHtml(r.dest)}</td>
                  <td><span class="pill ${cls}">${lbl}</span></td>
                  <td>${handoverCell(r)}</td>
                  <td>
                    <div class="action-group">
                      <button class="btn" onclick="cycleReferral('${r.id}')">Update Status</button>
                      <button class="btn" onclick="openEditModal('referrals', '${r.id}')">Edit</button>
                    </div>
                  </td>
                </tr>
              `;
            }).join("") : `<tr><td colspan="6" class="empty">Belum ada data rujukan.</td></tr>`}
          </tbody>
        </table>
      </div>
    `;
  } else if (tab === "staff") {
    const rows = state.staff.filter(matchesSearch);
    container.innerHTML = `
      <div class="panel-head">
        <h2 class="panel-title">SDM &amp; Shift</h2>
        <div class="toolbar">
          <input class="search-input" id="searchBox" value="${escapeHtml(searchQuery)}" placeholder="Cari nama, peran, atau jadwal..." />
          ${excelDownloadButton("staff")}
          <button class="btn btn-primary" id="openAddBtn">+ Atur Shift</button>
        </div>
      </div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>ID</th><th>Nama</th><th>Peran &amp; Jadwal</th><th>Status</th><th>Aksi</th>
            </tr>
          </thead>
          <tbody>
            ${tableUploadRow("staff", 5)}
            ${rows.length ? rows.map((st) => {
              const map = {
                onduty: ["p-green", "Bertugas"],
                oncall: ["p-amber", "Siaga (On-Call)"],
                off: ["p-neutral", "Libur"]
              };
              const [cls, lbl] = map[st.status] || map.off;
              let detail = "";
              if (st.status === "onduty") {
                detail = `
                  <div class="shift-schedule">
                    <div class="shift-line"><span class="shift-tag">Dari:</span><span>${escapeHtml(formatDateTime(st.shiftStart))}</span></div>
                    <div class="shift-line"><span class="shift-tag">Sampai:</span><span>${escapeHtml(st.shiftEnd ? formatDateTime(st.shiftEnd) : "-")}</span></div>
                  </div>
                `;
              } else if (st.status === "off") {
                detail = `<div class="shift-schedule"><div class="shift-line"><span class="shift-tag">Libur:</span><span>${escapeHtml(st.offInfo || "Libur terjadwal")}</span></div></div>`;
              }
              return `
                <tr>
                  <td><strong>${escapeHtml(st.id)}</strong></td>
                  <td>${escapeHtml(st.name)}</td>
                  <td><div><strong>${escapeHtml(st.role)}</strong></div>${detail}</td>
                  <td><span class="pill ${cls}">${lbl}</span></td>
                  <td>
                    <div class="action-group">
                      <button class="btn" onclick="openEditModal('staff', '${st.id}')">Edit</button>
                      <button class="btn" onclick="cycleStaff('${st.id}')">Update Status</button>
                    </div>
                  </td>
                </tr>
              `;
            }).join("") : `<tr><td colspan="5" class="empty">Belum ada data SDM &amp; shift.</td></tr>`}
          </tbody>
        </table>
      </div>
    `;
  }

  const searchEl = document.getElementById("searchBox");
  if (searchEl) {
    searchEl.addEventListener("input", (e) => {
      searchQuery = e.target.value;
      state.triagePage = 1;
      renderTab();
    });
  }
  const addBtn = document.getElementById("openAddBtn");
  if (addBtn) addBtn.addEventListener("click", openAddModal);
}

window.dischargePatient = function (id) {
  const p = state.patients.find((x) => x.id === id);
  if (!p || p.status === "discharged") return;
  p.status = "discharged";
  p.eventTime = nowLocalInputValue();
  if (!p.handoverNote) p.handoverNote = "Pasien dipulangkan.";
  const bed = state.beds.find((b) => b.id === p.bedId);
  if (bed && bed.status !== "discharged") {
    bed.status = "cleaning";
    bed.eventTime = p.eventTime;
  }
  addNotification(`Pasien ${p.name} (${p.id}) diperbarui menjadi Pulang; bed ${p.bedId || "-"} masuk Sanitasi.`);
  saveState();
  renderKPIs();
  renderTab();
};

window.adjustStock = function (id, delta) {
  const s = state.supplies.find((x) => x.id === id);
  if (!s) return;
  s.qty = Math.max(0, (Number(s.qty) || 0) + delta);
  const actionLabel = delta > 0 ? `+${delta} stok` : `${delta} pakai`;
  addNotification(`Stok item ${s.name} (${s.id}) diubah (${actionLabel}), sisa ${s.qty} ${s.unit || ""}.`);
  saveState();
  renderKPIs();
  renderTab();
};

window.toggleQuarantineSupply = function (id) {
  const s = state.supplies.find((x) => x.id === id);
  if (!s) return;
  s.quarantined = !Boolean(s.quarantined);
  if (s.quarantined) {
    s.txType = "Karantina / Recall";
  }
  addNotification(`Status karantina item ${s.name} (${s.id}) diubah menjadi ${s.quarantined ? "Karantina" : "Lepas Karantina"}.`);
  saveState();
  renderKPIs();
  renderTab();
};

window.cycleReferral = function (id) {
  const order = ["pending", "enroute", "completed"];
  const labels = {
    pending: "Menunggu Evakuasi",
    enroute: "Dalam Perjalanan",
    completed: "Tiba / Selesai"
  };
  const r = state.referrals.find((x) => x.id === id);
  if (!r) return;
  r.status = order[(order.indexOf(r.status) + 1) % order.length];
  r.eventTime = nowLocalInputValue();
  addNotification(`Status rujukan ${r.id} (${r.patient}) diubah menjadi ${labels[r.status]}.`);
  saveState();
  renderKPIs();
  renderTab();
};

window.cycleStaff = function (id) {
  const order = ["onduty", "oncall", "off"];
  const labels = {
    onduty: "Bertugas",
    oncall: "Siaga (On-Call)",
    off: "Libur"
  };
  const st = state.staff.find((x) => x.id === id);
  if (!st) return;
  st.status = order[(order.indexOf(st.status) + 1) % order.length];
  st.eventTime = nowLocalInputValue();
  if (st.status === "onduty" && (!st.shiftStart || !st.shiftEnd)) {
    const official = getOfficialShiftRange(st.role);
    st.shiftStart = st.shiftStart || official.start;
    st.shiftEnd = st.shiftEnd || official.end;
  }
  addNotification(`Status shift ${st.name} (${st.role}) diubah menjadi ${labels[st.status]}.`);
  saveState();
  renderKPIs();
  renderTab();
};

const dialog = document.getElementById("formDialog");
const modalFields = document.getElementById("modalFields");
const modalTitle = document.getElementById("modalTitle");
const modalFoot = document.getElementById("modalFoot");

function resetModalFooter() {
  modalFoot.innerHTML = `
    <button type="button" class="btn" id="cancelModalBtn">Batal</button>
    <button type="submit" class="btn btn-primary" id="submitModalBtn">Simpan</button>
  `;
  document.getElementById("cancelModalBtn").addEventListener("click", () => dialog.close());
}

window.openSupplyDetail = function (id) {
  const raw = state.supplies.find((x) => x.id === id);
  if (!raw) return;
  const s = normalizeSupplyItem(raw);
  const st = getPharmacyItemStatus(s);
  modalContext = { mode: "detail", tab: "pharmacy", id };
  modalTitle.textContent = `Detail Farmasi — ${s.id}`;
  modalFields.innerHTML = `
    <div class="detail-card">
      <div><strong>ID Item:</strong> ${escapeHtml(s.id)}</div>
      <div><strong>Kode SKU / GTIN:</strong> ${escapeHtml(s.sku || "-")}</div>
      <div><strong>Nama Generik / Dagang:</strong> ${escapeHtml(s.name)}</div>
      <div><strong>Kategori / Risiko:</strong> ${escapeHtml(s.category)} · Satuan: ${escapeHtml(s.unit)}</div>
      <div><strong>Nomor Batch / Lot:</strong> ${escapeHtml(s.batchNo || "-")}</div>
      <div><strong>Tanggal Kedaluwarsa (FEFO):</strong> ${escapeHtml(formatDateOnly(s.expiryDate))} (${escapeHtml(st.exp.label)})</div>
      <div><strong>Stok / Minimum / Maksimum:</strong> ${s.qty} / ${s.min} / ${s.maxQty > 0 ? s.maxQty : "-"} ${escapeHtml(s.unit)}</div>
      <div><strong>Penyimpanan:</strong> ${escapeHtml(s.storage || "-")}</div>
      <div><strong>Target Suhu:</strong> ${escapeHtml(s.tempRange || "-")} · Status Suhu: ${escapeHtml(s.tempStatus)}</div>
      <div><strong>Status Item:</strong> ${escapeHtml(st.label)}${s.quarantined ? " (Dikarantina)" : ""}</div>
      <div><strong>Jenis Transaksi:</strong> ${escapeHtml(s.txType)}</div>
      <div><strong>Nomor Dokumen / Referensi:</strong> ${escapeHtml(s.docRef || "-")}</div>
      <div><strong>Pemasok / Unit Asal-Tujuan:</strong> ${escapeHtml(s.sourceDest || "-")}</div>
    </div>
  `;
  modalFoot.innerHTML = `
    <button type="button" class="btn" id="closeDetailBtn">Tutup</button>
    <button type="button" class="btn btn-primary" id="editFromDetailBtn">Edit Item</button>
  `;
  document.getElementById("closeDetailBtn").addEventListener("click", () => dialog.close());
  document.getElementById("editFromDetailBtn").addEventListener("click", () => {
    dialog.close();
    window.openEditModal("pharmacy", s.id);
  });
  dialog.showModal();
};

window.openPatientDetail = function (id) {
  const p = state.patients.find((x) => x.id === id);
  if (!p) return;
  modalContext = { mode: "detail", tab: "triage", id };
  modalTitle.textContent = `Detail Pasien — ${p.id}`;
  modalFields.innerHTML = `
    <div class="detail-card">
      <div><strong>ID Pasien:</strong> ${escapeHtml(p.id)}</div>
      <div><strong>Nama:</strong> ${escapeHtml(p.name)}</div>
      <div><strong>Status:</strong> Pulang</div>
      <div><strong>Kamar / Unit:</strong> ${escapeHtml(p.bedId || "-")} · ${escapeHtml(p.ward)}</div>
      <div><strong>Dokter Jaga:</strong> ${escapeHtml(p.doctorName || "-")}</div>
      <div><strong>Suster Jaga:</strong> ${escapeHtml(p.nurseName || "-")}</div>
      <div><strong>Waktu Pencatatan:</strong> ${escapeHtml(formatDateTime(p.eventTime))}</div>
      <div><strong>Catatan Serah Terima:</strong> ${escapeHtml(p.handoverNote || "-")}</div>
    </div>
  `;
  modalFoot.innerHTML = `
    <button type="button" class="btn" id="closeDetailBtn">Tutup</button>
    <button type="button" class="btn btn-primary" id="printDetailBtn">Print</button>
  `;
  document.getElementById("closeDetailBtn").addEventListener("click", () => dialog.close());
  document.getElementById("printDetailBtn").addEventListener("click", () => window.print());
  dialog.showModal();
};

window.printPatient = function (id) {
  window.openPatientDetail(id);
  setTimeout(() => window.print(), 150);
};

function commonHandoverFields(item = {}, includeEventTime = true, includeNote = true) {
  return `
    ${includeEventTime ? `
      <div class="field">
        <label>Waktu Kejadian / Pencatatan</label>
        <input type="datetime-local" name="eventTime" value="${escapeHtml(item.eventTime || nowLocalInputValue())}" required />
      </div>
    ` : ""}
    ${includeNote ? `
      <div class="field">
        <label>Catatan Serah Terima (Antar-Shift / Antar-Unit)</label>
        <textarea name="handoverNote" rows="2" placeholder="Catatan singkat serah terima...">${escapeHtml(item.handoverNote || "")}</textarea>
      </div>
    ` : ""}
  `;
}

function buildFormForTab(tab, item = {}, isEdit = false) {
  if (tab === "triage") {
    const check = getAdmissionBlockers();
    const bedOptions = isEdit
      ? `<option value="${escapeHtml(item.bedId || "")}" selected>${escapeHtml(item.bedId || "-")} (${escapeHtml(item.ward || "")})</option>`
      : check.freeBeds.map((b) => `<option value="${escapeHtml(b.id)}">${escapeHtml(b.id)} — ${escapeHtml(b.ward)}</option>`).join("");
    const docOptions = isEdit
      ? `<option value="${escapeHtml(item.doctorName || "")}" selected>${escapeHtml(item.doctorName || "-")}</option>`
      : check.activeDoctors.map((d) => `<option value="${escapeHtml(d.name)}">${escapeHtml(d.name)} (Dokter Jaga)</option>`).join("");
    const nurseOptions = isEdit
      ? `<option value="${escapeHtml(item.nurseName || "")}" selected>${escapeHtml(item.nurseName || "-")}</option>`
      : check.activeNurses.map((n) => `<option value="${escapeHtml(n.name)}">${escapeHtml(n.name)} (Suster)</option>`).join("");

    return `
      <div class="field"><label>Nama Pasien</label><input name="name" value="${escapeHtml(item.name || "")}" required /></div>
      <div class="field"><label>Triase</label>
        <select name="triage">
          <option value="red" ${item.triage === "red" ? "selected" : ""}>Merah (Segera)</option>
          <option value="amber" ${item.triage === "amber" ? "selected" : ""}>Kuning (Mendesak)</option>
          <option value="green" ${(!item.triage || item.triage === "green") ? "selected" : ""}>Hijau (Stabil)</option>
        </select>
      </div>
      <div class="field"><label>Kamar Tersedia</label><select name="bedId" ${isEdit ? "disabled" : ""} required>${bedOptions}</select></div>
      <div class="grid-2">
        <div class="field"><label>Dokter Jaga Bertugas</label><select name="doctorName" ${isEdit ? "disabled" : ""} required>${docOptions}</select></div>
        <div class="field"><label>Suster Jaga Bertugas</label><select name="nurseName" ${isEdit ? "disabled" : ""} required>${nurseOptions}</select></div>
      </div>
      <div class="field"><label>Unit / Catatan Tambahan</label><input name="ward" value="${escapeHtml(item.ward || "")}" placeholder="Contoh: Rawat Inap / IGD" required /></div>
      ${commonHandoverFields(item, true, true)}
    `;
  }
  if (tab === "beds") {
    const displayBedId = item.id || previewNextBedId();
    return `
      <div class="field">
        <label>ID Kamar</label>
        <input name="roomId" value="${escapeHtml(displayBedId)}" readonly />
      </div>
      <div class="field"><label>Bangsal / Unit</label><input name="ward" value="${escapeHtml(item.ward || "")}" required /></div>
      <div class="field"><label>Status</label>
        <select name="status">
          <option value="free" ${(!item.status || item.status === "free") ? "selected" : ""}>Tersedia</option>
          <option value="occupied" ${item.status === "occupied" ? "selected" : ""}>Terisi</option>
          <option value="cleaning" ${item.status === "cleaning" ? "selected" : ""}>Sanitasi</option>
          <option value="discharged" ${item.status === "discharged" ? "selected" : ""}>Pulang</option>
        </select>
      </div>
    `;
  }
  if (tab === "pharmacy") {
    const s = normalizeSupplyItem(item);
    const autoSku = s.sku || generateAutoSkuGtin(s.category);
    return `
      <div class="grid-2">
        <div class="field"><label>Kode SKU / GTIN (Otomatis)</label><input name="sku" id="pharmSkuInput" value="${escapeHtml(autoSku)}" placeholder="Otomatis GTIN-13" /></div>
        <div class="field"><label>Nama Item (Generik / Dagang)</label><input name="name" value="${escapeHtml(s.name)}" required /></div>
      </div>
      <div class="grid-2">
        <div class="field"><label>Kategori &amp; Risiko</label>
          <select name="category">
            ${PHARMACY_CATEGORIES.map((c) => `<option value="${escapeHtml(c)}" ${s.category === c ? "selected" : ""}>${escapeHtml(c)}</option>`).join("")}
          </select>
        </div>
        <div class="field"><label>Satuan Dasar</label><input name="unit" value="${escapeHtml(s.unit)}" placeholder="Ampul, Vial, Box, PCS..." required /></div>
      </div>
      <div class="grid-2">
        <div class="field"><label>Nomor Batch / Lot</label><input name="batchNo" value="${escapeHtml(s.batchNo)}" placeholder="Nomor lot pabrikan" /></div>
        <div class="field"><label>Tanggal Kedaluwarsa (FEFO)</label><input type="date" name="expiryDate" value="${escapeHtml(s.expiryDate)}" /></div>
      </div>
      <div class="grid-3">
        <div class="field"><label>Stok</label><input type="number" name="qty" min="0" value="${escapeHtml(s.qty)}" required /></div>
        <div class="field"><label>Minimum</label><input type="number" name="min" min="0" value="${escapeHtml(s.min)}" required /></div>
        <div class="field"><label>Maksimum</label><input type="number" name="maxQty" min="0" value="${escapeHtml(s.maxQty)}" /></div>
      </div>
      <div class="grid-3">
        <div class="field"><label>Lokasi Penyimpanan</label><input name="storage" value="${escapeHtml(s.storage)}" placeholder="Gudang / Depo / Chiller" required /></div>
        <div class="field"><label>Target Suhu</label><input name="tempRange" value="${escapeHtml(s.tempRange)}" placeholder="Contoh: 2°C – 8°C" /></div>
        <div class="field"><label>Status Suhu Cold-Chain</label>
          <select name="tempStatus">
            <option value="normal" ${s.tempStatus === "normal" ? "selected" : ""}>Suhu Normal</option>
            <option value="excursion" ${s.tempStatus === "excursion" ? "selected" : ""}>Ekskursi Suhu</option>
            <option value="none" ${s.tempStatus === "none" ? "selected" : ""}>Non Cold-Chain</option>
          </select>
        </div>
      </div>
      <div class="grid-3">
        <div class="field"><label>Jenis Transaksi</label>
          <select name="txType">
            ${PHARMACY_TX_TYPES.map((t) => `<option value="${escapeHtml(t)}" ${s.txType === t ? "selected" : ""}>${escapeHtml(t)}</option>`).join("")}
          </select>
        </div>
        <div class="field"><label>Nomor Dokumen / Referensi</label><input name="docRef" value="${escapeHtml(s.docRef)}" placeholder="No. PO / Faktur / BA" /></div>
        <div class="field"><label>Pemasok / Unit Asal-Tujuan</label><input name="sourceDest" value="${escapeHtml(s.sourceDest)}" placeholder="Distributor / Depo / Unit" /></div>
      </div>
    `;
  }
  if (tab === "referrals") {
    return `
      <div class="field"><label>Pasien</label><input name="patient" value="${escapeHtml(item.patient || "")}" required /></div>
      <div class="field"><label>RS Tujuan / Moda</label><input name="dest" value="${escapeHtml(item.dest || "")}" required /></div>
      ${commonHandoverFields(item, true, true)}
    `;
  }
  if (tab === "staff") {
    const roleVal = item.role || ROLES[0];
    const statusVal = item.status || "onduty";
    const official = getOfficialShiftRange(roleVal);
    const startVal = item.shiftStart || official.start;
    const endVal = item.shiftEnd || official.end;
    const startParts = splitDateTime(startVal, todayDateParts().dateStr, official.startTime);
    const endParts = splitDateTime(endVal, todayDateParts().dateStr, official.endTime);

    return `
      <div class="field"><label>Nama Staf</label><input name="name" value="${escapeHtml(item.name || "")}" required /></div>
      <div class="field"><label>Peran</label>
        <select name="role" id="staffRoleSelect" required>
          ${ROLES.map((r) => `<option value="${escapeHtml(r)}" ${roleVal === r ? "selected" : ""}>${escapeHtml(r)}</option>`).join("")}
        </select>
      </div>
      <div class="field"><label>Status</label>
        <select name="status" id="staffStatusSelect">
          <option value="onduty" ${statusVal === "onduty" ? "selected" : ""}>Bertugas</option>
          <option value="oncall" ${statusVal === "oncall" ? "selected" : ""}>Siaga (On-Call)</option>
          <option value="off" ${statusVal === "off" ? "selected" : ""}>Libur</option>
        </select>
      </div>
      <div id="dutyTimeFields" class="shift-box" style="${statusVal === "onduty" ? "" : "display:none;"}">
        <div class="shift-col-head">
          <span>Waktu Jaga</span>
          <span>Tanggal</span>
          <span>Jam</span>
        </div>
        <div class="shift-row">
          <span class="shift-row-label">Waktu Jaga Dari</span>
          <input type="date" name="shiftStartDate" id="shiftStartDate" value="${escapeHtml(startParts.date)}" aria-label="Tanggal Waktu Jaga Dari" />
          <input type="time" name="shiftStartTime" id="shiftStartTime" value="${escapeHtml(startParts.time)}" aria-label="Jam Waktu Jaga Dari" />
        </div>
        <div class="shift-row">
          <span class="shift-row-label">Sampai</span>
          <input type="date" name="shiftEndDate" id="shiftEndDate" value="${escapeHtml(endParts.date)}" aria-label="Tanggal Sampai" />
          <input type="time" name="shiftEndTime" id="shiftEndTime" value="${escapeHtml(endParts.time)}" aria-label="Jam Sampai" />
        </div>
        <span class="hint-text" id="officialShiftHint">Jam kerja resmi ${escapeHtml(roleVal)}: ${official.startTime} – ${official.endTime} (dapat diedit).</span>
      </div>
      <div id="offInfoField" class="field" style="${statusVal === "off" ? "" : "display:none;"}">
        <label>Informasi Libur</label>
        <input name="offInfo" value="${escapeHtml(item.offInfo || "")}" placeholder="Keterangan libur / cuti / pemulihan shift" />
      </div>
    `;
  }
  return "";
}

function bindStaffModalListeners() {
  const roleSel = document.getElementById("staffRoleSelect");
  const statusSel = document.getElementById("staffStatusSelect");
  const startDateEl = document.getElementById("shiftStartDate");
  const startTimeEl = document.getElementById("shiftStartTime");
  const endDateEl = document.getElementById("shiftEndDate");
  const endTimeEl = document.getElementById("shiftEndTime");
  const hintEl = document.getElementById("officialShiftHint");

  const applyRoleOfficialShift = () => {
    if (!roleSel || !startDateEl || !startTimeEl || !endDateEl || !endTimeEl) return;
    const official = getOfficialShiftRange(roleSel.value);
    const sParts = splitDateTime(official.start, todayDateParts().dateStr, official.startTime);
    const eParts = splitDateTime(official.end, todayDateParts().dateStr, official.endTime);
    startDateEl.value = sParts.date;
    startTimeEl.value = sParts.time;
    endDateEl.value = eParts.date;
    endTimeEl.value = eParts.time;
    if (hintEl) {
      hintEl.textContent = `Jam kerja resmi ${roleSel.value}: ${official.startTime} – ${official.endTime} (dapat diedit).`;
    }
  };

  if (roleSel) {
    roleSel.addEventListener("change", applyRoleOfficialShift);
  }

  if (statusSel) {
    statusSel.addEventListener("change", () => {
      const isDuty = statusSel.value === "onduty";
      document.getElementById("dutyTimeFields").style.display = isDuty ? "grid" : "none";
      document.getElementById("offInfoField").style.display = statusSel.value === "off" ? "grid" : "none";
      if (isDuty && startDateEl && startTimeEl && (!startDateEl.value || !startTimeEl.value)) {
        applyRoleOfficialShift();
      }
    });
  }
}

function openAddModal() {
  if (state.activeTab === "triage" && !getAdmissionBlockers().canAdmit) return;
  resetModalFooter();
  modalContext = { mode: "add", tab: state.activeTab };
  const titleMap = {
    triage: "+ Registrasi Pasien",
    beds: "+ Tambah Bed",
    pharmacy: "+ Tambah Item",
    referrals: "+ Buat Rujukan",
    staff: "+ Atur Shift"
  };
  modalTitle.textContent = titleMap[state.activeTab] || "Form";
  modalFields.innerHTML = buildFormForTab(state.activeTab, {}, false);
  if (state.activeTab === "staff") bindStaffModalListeners();
  if (state.activeTab === "pharmacy") {
    const catSel = modalFields.querySelector('select[name="category"]');
    const skuInp = document.getElementById("pharmSkuInput");
    if (catSel && skuInp) {
      catSel.addEventListener("change", () => {
        skuInp.value = generateAutoSkuGtin(catSel.value);
      });
    }
  }
  dialog.showModal();
}

window.openEditModal = function (tab, id) {
  const map = { triage: state.patients, beds: state.beds, pharmacy: state.supplies, referrals: state.referrals, staff: state.staff };
  const item = (map[tab] || []).find((x) => x.id === id);
  if (!item) return;
  if (tab === "triage" && item.status === "discharged") return;
  if (tab === "beds" && (item.status === "occupied" || item.status === "discharged")) return;

  resetModalFooter();
  modalContext = { mode: "edit", tab, id };
  modalTitle.textContent = `Edit — ${item.id}`;
  modalFields.innerHTML = buildFormForTab(tab, item, true);
  if (tab === "staff") bindStaffModalListeners();
  dialog.showModal();
};

document.getElementById("modalForm").addEventListener("submit", (e) => {
  e.preventDefault();
  if (!modalContext || modalContext.mode === "detail") return;
  const fd = new FormData(e.target);
  const data = Object.fromEntries(fd.entries());
  const { mode, tab, id } = modalContext;

  if (tab === "triage") {
    if (mode === "add") {
      const check = getAdmissionBlockers();
      if (!check.canAdmit) return;
      const bed = state.beds.find((b) => b.id === data.bedId);
      const doc = check.activeDoctors.find((d) => d.name === data.doctorName) || check.activeDoctors[0];
      const nurse = check.activeNurses.find((n) => n.name === data.nurseName) || check.activeNurses[0];
      const ptId = `PT-${Date.now().toString().slice(-4)}`;
      const ptName = data.name.trim();

      state.patients.unshift({
        id: ptId,
        name: ptName,
        triage: data.triage,
        bedId: bed ? bed.id : "-",
        ward: data.ward.trim(),
        doctorName: doc ? doc.name : "-",
        nurseName: nurse ? nurse.name : "-",
        status: "active",
        eventTime: data.eventTime || nowLocalInputValue(),
        handoverNote: (data.handoverNote || "").trim()
      });

      if (bed) {
        bed.status = "occupied";
        bed.eventTime = data.eventTime || nowLocalInputValue();
      }
      state.triagePage = 1;
      addNotification(`Registrasi pasien baru ${ptName} (${ptId}) ke kamar ${bed ? bed.id : "-"}.`);
    } else {
      const item = state.patients.find((x) => x.id === id);
      if (item && item.status !== "discharged") {
        item.name = data.name.trim();
        item.triage = data.triage;
        item.ward = data.ward.trim();
        item.eventTime = data.eventTime || item.eventTime;
        item.handoverNote = (data.handoverNote || "").trim();
        addNotification(`Data pasien ${item.name} (${item.id}) diperbarui.`);
      }
    }
  } else if (tab === "beds") {
    if (mode === "add") {
      const newId = nextBedId();
      state.beds.unshift({
        id: newId,
        ward: data.ward.trim(),
        status: data.status,
        eventTime: nowLocalInputValue()
      });
      addNotification(`Bed baru ${newId} (${data.ward.trim()}) ditambahkan.`);
    } else {
      const item = state.beds.find((x) => x.id === id);
      if (item && item.status !== "occupied" && item.status !== "discharged") {
        item.ward = data.ward.trim();
        item.status = data.status;
        item.eventTime = nowLocalInputValue();
        addNotification(`Bed ${item.id} (${item.ward}) diperbarui.`);
      }
    }
  } else if (tab === "pharmacy") {
    const catVal = data.category || "Obat Umum";
    const payload = {
      sku: (data.sku || "").trim() || generateAutoSkuGtin(catVal),
      name: data.name.trim(),
      category: data.category || "Obat Umum",
      unit: (data.unit || "Unit").trim(),
      batchNo: (data.batchNo || "").trim(),
      expiryDate: data.expiryDate || "",
      qty: Number(data.qty),
      min: Number(data.min),
      maxQty: Number(data.maxQty || 0),
      storage: data.storage.trim(),
      tempRange: (data.tempRange || "").trim(),
      tempStatus: data.tempStatus || "normal",
      txType: data.txType || "Penerimaan Stok (PO)",
      docRef: (data.docRef || "").trim(),
      sourceDest: (data.sourceDest || "").trim()
    };

    if (mode === "add") {
      const medId = `MED-${Date.now().toString().slice(-4)}`;
      state.supplies.unshift(normalizeSupplyItem({
        id: medId,
        quarantined: payload.txType === "Karantina / Recall",
        ...payload
      }));
      addNotification(`Item farmasi ${payload.name} (${medId}) ditambahkan (stok ${payload.qty} ${payload.unit}).`);
    } else {
      const item = state.supplies.find((x) => x.id === id);
      if (item) {
        Object.assign(item, payload);
        addNotification(`Item farmasi ${item.name} (${item.id}) diperbarui.`);
      }
    }
  } else if (tab === "referrals") {
    if (mode === "add") {
      const refId = `RF-${Date.now().toString().slice(-4)}`;
      state.referrals.unshift({
        id: refId,
        patient: data.patient.trim(),
        dest: data.dest.trim(),
        status: "pending",
        eventTime: data.eventTime || nowLocalInputValue(),
        handoverNote: (data.handoverNote || "").trim()
      });
      addNotification(`Rujukan ${refId} untuk pasien ${data.patient.trim()} ke ${data.dest.trim()} dibuat.`);
    } else {
      const item = state.referrals.find((x) => x.id === id);
      if (item) {
        item.patient = data.patient.trim();
        item.dest = data.dest.trim();
        item.eventTime = data.eventTime || item.eventTime;
        item.handoverNote = (data.handoverNote || "").trim();
        addNotification(`Rujukan ${item.id} (${item.patient}) diperbarui.`);
      }
    }
  } else if (tab === "staff") {
    const official = getOfficialShiftRange(data.role);
    const shiftStart = combineDateTime(data.shiftStartDate, data.shiftStartTime, data.shiftStart || official.start);
    const shiftEnd = combineDateTime(data.shiftEndDate, data.shiftEndTime, data.shiftEnd || official.end);
    if (mode === "add") {
      const stId = `ST-${Date.now().toString().slice(-4)}`;
      state.staff.unshift({
        id: stId,
        name: data.name.trim(),
        role: data.role,
        status: data.status || "onduty",
        shiftStart,
        shiftEnd,
        offInfo: (data.offInfo || "").trim(),
        eventTime: nowLocalInputValue()
      });
      addNotification(`Shift staf ${data.name.trim()} (${data.role}) diatur: ${formatDateTime(shiftStart)} – ${formatDateTime(shiftEnd)}.`);
    } else {
      const item = state.staff.find((x) => x.id === id);
      if (item) {
        item.name = data.name.trim();
        item.role = data.role;
        item.status = data.status || item.status;
        item.shiftStart = shiftStart;
        item.shiftEnd = shiftEnd;
        item.offInfo = (data.offInfo || "").trim();
        item.eventTime = nowLocalInputValue();
        addNotification(`Shift staf ${item.name} (${item.role}) diperbarui.`);
      }
    }
  }

  saveState();
  dialog.close();
  modalContext = null;
  renderKPIs();
  renderTab();
});

document.getElementById("closeModalBtn").addEventListener("click", () => dialog.close());
resetModalFooter();

document.getElementById("envToggleBtn").addEventListener("click", () => {
  state.envMode = state.envMode === "outdoor" ? "indoor" : "outdoor";
  addNotification(`Mode tampilan diubah ke ${state.envMode === "outdoor" ? "Outdoor" : "Indoor"}.`);
  saveState();
  applyEnvMode();
});

document.querySelectorAll(".lang-btn").forEach((btn) => {
  btn.addEventListener("click", () => {
    state.lang = btn.dataset.lang;
    document.querySelectorAll(".lang-btn").forEach((b) => b.classList.toggle("active", b.dataset.lang === state.lang));
    addNotification(`Bahasa antarmuka dipilih: ${state.lang.toUpperCase()}.`);
    saveState();
    renderTab();
  });
});

document.getElementById("notifToggleBtn").addEventListener("click", (e) => {
  e.stopPropagation();
  notifOpen = !notifOpen;
  if (notifOpen) {
    markAllNotificationsRead();
  }
  renderNotifications();
});

document.addEventListener("click", (e) => {
  if (!notifOpen) return;
  const wrap = document.querySelector(".notif-wrap");
  if (wrap && !wrap.contains(e.target)) {
    notifOpen = false;
    renderNotifications();
  }
});

document.querySelectorAll(".tab-btn").forEach((btn) => {
  btn.addEventListener("click", () => {
    state.activeTab = btn.dataset.tab;
    searchQuery = "";
    document.querySelectorAll(".tab-btn").forEach((b) => b.classList.toggle("active", b.dataset.tab === state.activeTab));
    saveState();
    renderTab();
  });
});

document.getElementById("resetBtn").addEventListener("click", async () => {
  if (!confirm("Hapus seluruh data dan kosongkan penyimpanan lokal?")) return;
  const detectedIp = await detectClientIpAddress();
  try { localStorage.removeItem(STORAGE_KEY); } catch {}
  state = createEmptyState();
  state.lastIp = detectedIp;
  state.notifications = [];
  searchQuery = "";
  notifOpen = false;

  saveState();
  applyEnvMode();
  updateNetworkBadge();
  renderKPIs();
  renderNotifications();
  renderTab();
});

window.addEventListener("online", () => {
  updateNetworkBadge();
  detectClientIpAddress();
});
window.addEventListener("offline", updateNetworkBadge);

function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

applyEnvMode();
updateNetworkBadge();
detectClientIpAddress();
renderKPIs();
renderNotifications();
renderTab();
