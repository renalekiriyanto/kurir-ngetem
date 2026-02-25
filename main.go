package main

import (
	"archive/zip"
	"bytes"
	"encoding/json"
	"encoding/xml"
	"fmt"
	"io"
	"log"
	"net/http"
	"os"
	"path/filepath"
	"strconv"
	"strings"
)

// ─── XLSX Parser (pure stdlib, no external deps) ──────────────────────────────

type xlsxSST struct {
	Si []struct {
		T  string   `xml:"t"`
		Rs []string `xml:"r>t"`
	} `xml:"si"`
}

type xlsxSheet struct {
	Rows []struct {
		Cells []struct {
			R string `xml:"r,attr"`
			T string `xml:"t,attr"`
			V string `xml:"v"`
		} `xml:"c"`
	} `xml:"sheetData>row"`
}

type xlsxWorkbook struct {
	Sheets []struct {
		Name    string `xml:"name,attr"`
		SheetID string `xml:"sheetId,attr"`
		RID     string `xml:"r:id,attr"`
	} `xml:"sheets>sheet"`
}

type xlsxRels struct {
	Rels []struct {
		ID     string `xml:"Id,attr"`
		Target string `xml:"Target,attr"`
	} `xml:"Relationship"`
}

func parseXLSX(data []byte) ([][]string, error) {
	r, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return nil, fmt.Errorf("bukan file XLSX valid: %v", err)
	}

	files := map[string]*zip.File{}
	for _, f := range r.File {
		files[f.Name] = f
	}

	// Read shared strings
	sst := xlsxSST{}
	if f, ok := files["xl/sharedStrings.xml"]; ok {
		rc, _ := f.Open()
		xml.NewDecoder(rc).Decode(&sst)
		rc.Close()
	}
	shared := make([]string, len(sst.Si))
	for i, si := range sst.Si {
		if si.T != "" {
			shared[i] = si.T
		} else {
			shared[i] = strings.Join(si.Rs, "")
		}
	}

	// Read workbook to get first sheet target
	wb := xlsxWorkbook{}
	if f, ok := files["xl/workbook.xml"]; ok {
		rc, _ := f.Open()
		xml.NewDecoder(rc).Decode(&wb)
		rc.Close()
	}
	if len(wb.Sheets) == 0 {
		return nil, fmt.Errorf("tidak ada sheet ditemukan")
	}
	firstRID := wb.Sheets[0].RID

	// Read rels to find actual sheet file
	rels := xlsxRels{}
	if f, ok := files["xl/_rels/workbook.xml.rels"]; ok {
		rc, _ := f.Open()
		xml.NewDecoder(rc).Decode(&rels)
		rc.Close()
	}
	sheetFile := ""
	for _, rel := range rels.Rels {
		if rel.ID == firstRID {
			target := rel.Target
			if !strings.HasPrefix(target, "xl/") {
				target = "xl/" + target
			}
			sheetFile = target
			break
		}
	}
	if sheetFile == "" {
		sheetFile = "xl/worksheets/sheet1.xml"
	}

	// Parse sheet
	sheet := xlsxSheet{}
	if f, ok := files[sheetFile]; ok {
		rc, _ := f.Open()
		xml.NewDecoder(rc).Decode(&sheet)
		rc.Close()
	} else {
		return nil, fmt.Errorf("sheet file tidak ditemukan: %s", sheetFile)
	}

	// Convert to [][]string
	colIndex := func(ref string) int {
		col := ""
		for _, c := range ref {
			if c >= 'A' && c <= 'Z' {
				col += string(c)
			}
		}
		idx := 0
		for _, c := range col {
			idx = idx*26 + int(c-'A'+1)
		}
		return idx - 1
	}

	var result [][]string
	for _, row := range sheet.Rows {
		if len(row.Cells) == 0 {
			continue
		}
		maxCol := 0
		for _, c := range row.Cells {
			if i := colIndex(c.R); i > maxCol {
				maxCol = i
			}
		}
		rowData := make([]string, maxCol+1)
		for _, c := range row.Cells {
			idx := colIndex(c.R)
			val := c.V
			if c.T == "s" {
				i, err := strconv.Atoi(val)
				if err == nil && i < len(shared) {
					val = shared[i]
				}
			}
			if idx < len(rowData) {
				rowData[idx] = strings.TrimSpace(val)
			}
		}
		result = append(result, rowData)
	}
	return result, nil
}

// ─── Column mapping ───────────────────────────────────────────────────────────

type DriverRow struct {
	Index                int     `json:"index"`
	DriverName           string  `json:"driverName"`
	ContractType         string  `json:"contractType"`
	VehicleType          string  `json:"vehicleType"`
	ZoneID               string  `json:"zoneId"`
	DeliveryProgress     float64 `json:"deliveryProgress"`  // numeric, no %
	DeliveryProgressRaw  string  `json:"deliveryProgressRaw"` // original string
	TimeSinceMinutes     int     `json:"timeSinceMinutes"`  // converted to minutes
	TimeSinceLastDeliver string  `json:"timeSinceLastDelivery"` // original string
}

var colAliases = map[string][]string{
	"driverName":           {"driver name", "driver_name", "nama driver", "name", "driver"},
	"contractType":         {"contract type", "contract_type", "kontrak", "contract"},
	"vehicleType":          {"vehicle type", "vehicle_type", "kendaraan", "vehicle"},
	"zoneId":               {"zone id", "zone_id", "zona", "zone"},
	"deliveryProgress":     {"delivery progress", "delivery_progress"},
	"timeSinceLastDeliver": {"time since last delivery", "time_since_last_delivery", "last delivery", "waktu terakhir"},
}

func matchColumn(headers []string, key string) int {
	aliases := colAliases[key]
	for i, h := range headers {
		norm := strings.ToLower(strings.TrimSpace(h))
		for _, alias := range aliases {
			if strings.Contains(norm, alias) || strings.Contains(alias, norm) {
				return i
			}
		}
	}
	return -1
}

// parseProgressGo strips % and returns float64 (0–100), or -1 if not numeric.
func parseProgressGo(s string) (float64, string) {
	raw := strings.TrimSpace(s)
	if raw == "" || raw == "–" {
		return -1, raw
	}
	clean := strings.TrimSpace(strings.TrimSuffix(raw, "%"))
	f, err := strconv.ParseFloat(clean, 64)
	if err != nil {
		return -1, raw
	}
	if f < 0 {
		f = 0
	}
	if f > 100 {
		f = 100
	}
	return f, raw
}

// parseTimeToMinutes converts text like "1:25", "1:05", "0:45", "85" to minutes
// Format H:MM → hours*60 + minutes
func parseTimeToMinutes(s string) int {
	s = strings.TrimSpace(s)
	if s == "" || s == "–" {
		return -1
	}
	// Try H:MM or HH:MM format
	if strings.Contains(s, ":") {
		parts := strings.SplitN(s, ":", 2)
		if len(parts) == 2 {
			h, err1 := strconv.Atoi(strings.TrimSpace(parts[0]))
			m, err2 := strconv.Atoi(strings.TrimSpace(parts[1]))
			if err1 == nil && err2 == nil {
				return h*60 + m
			}
		}
	}
	// Try plain number (assume minutes)
	if n, err := strconv.Atoi(s); err == nil {
		return n
	}
	return -1
}

func buildDriverRows(rows [][]string) []DriverRow {
	if len(rows) < 2 {
		return nil
	}
	headers := rows[0]
	colIdx := map[string]int{}
	for key := range colAliases {
		colIdx[key] = matchColumn(headers, key)
	}

	getCell := func(row []string, key string) string {
		idx, ok := colIdx[key]
		if !ok || idx < 0 || idx >= len(row) {
			return "–"
		}
		v := strings.TrimSpace(row[idx])
		if v == "" {
			return "–"
		}
		return v
	}

	var result []DriverRow
	for i, row := range rows[1:] {
		if len(row) == 0 {
			continue
		}
		rawProg := getCell(row, "deliveryProgress")
		progVal, progRaw := parseProgressGo(rawProg)
		rawTime := getCell(row, "timeSinceLastDeliver")
		timeMin := parseTimeToMinutes(rawTime)
		result = append(result, DriverRow{
			Index:                i + 1,
			DriverName:           getCell(row, "driverName"),
			ContractType:         getCell(row, "contractType"),
			VehicleType:          getCell(row, "vehicleType"),
			ZoneID:               getCell(row, "zoneId"),
			DeliveryProgress:     progVal,
			DeliveryProgressRaw:  progRaw,
			TimeSinceMinutes:     timeMin,
			TimeSinceLastDeliver: rawTime,
		})
	}
	return result
}

// ─── HTTP Handlers ────────────────────────────────────────────────────────────

func handleUpload(w http.ResponseWriter, r *http.Request) {
	if r.Method != http.MethodPost {
		http.Error(w, "Method not allowed", http.StatusMethodNotAllowed)
		return
	}

	r.ParseMultipartForm(50 << 20)
	file, header, err := r.FormFile("file")
	if err != nil {
		jsonError(w, "Gagal membaca file: "+err.Error(), http.StatusBadRequest)
		return
	}
	defer file.Close()

	ext := strings.ToLower(filepath.Ext(header.Filename))
	if ext != ".xlsx" && ext != ".xls" {
		jsonError(w, "Format file harus .xlsx atau .xls", http.StatusBadRequest)
		return
	}
	if ext == ".xls" {
		jsonError(w, "Format .xls (Excel 97-2003) belum didukung. Simpan ulang sebagai .xlsx", http.StatusBadRequest)
		return
	}

	data, err := io.ReadAll(file)
	if err != nil {
		jsonError(w, "Gagal membaca isi file", http.StatusInternalServerError)
		return
	}

	rows, err := parseXLSX(data)
	if err != nil {
		jsonError(w, "Gagal parse Excel: "+err.Error(), http.StatusBadRequest)
		return
	}

	drivers := buildDriverRows(rows)
	w.Header().Set("Content-Type", "application/json")
	json.NewEncoder(w).Encode(map[string]interface{}{
		"success": true,
		"total":   len(drivers),
		"data":    drivers,
	})
}

func jsonError(w http.ResponseWriter, msg string, code int) {
	w.Header().Set("Content-Type", "application/json")
	w.WriteHeader(code)
	json.NewEncoder(w).Encode(map[string]string{"error": msg})
}

func handleIndex(w http.ResponseWriter, r *http.Request) {
	w.Header().Set("Content-Type", "text/html; charset=utf-8")
	fmt.Fprint(w, indexHTML)
}

// ─── Main ─────────────────────────────────────────────────────────────────────

func main() {
	port := ":8080"
	if p := os.Getenv("PORT"); p != "" {
		port = ":" + p
	}
	http.HandleFunc("/", handleIndex)
	http.HandleFunc("/upload", handleUpload)

	fmt.Printf("🚀 Driver Monitor berjalan di http://localhost%s\n", port)
	log.Fatal(http.ListenAndServe(port, nil))
}

// ─── Embedded HTML ────────────────────────────────────────────────────────────

const indexHTML = `<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Driver Monitor</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
  <link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@300;400;500;600;700&family=DM+Mono:wght@400;500&display=swap" rel="stylesheet" />
  <style>
    * { font-family: 'DM Sans', sans-serif; }
    .mono { font-family: 'DM Mono', monospace; }
    body { background: #0a0f1e; color: #e2e8f0; min-height: 100vh; }
    .glass { background: rgba(255,255,255,0.04); backdrop-filter: blur(12px); border: 1px solid rgba(255,255,255,0.08); }
    .drop-zone { border: 2px dashed rgba(99,179,237,0.4); transition: all 0.3s ease; }
    .drop-zone:hover, .drop-zone.drag-over { border-color: #63b3ed; background: rgba(99,179,237,0.06); }
    .badge { font-size: 11px; font-weight: 600; letter-spacing: 0.03em; padding: 2px 8px; border-radius: 999px; }
    .badge-green  { background: rgba(72,187,120,0.15); color: #68d391; }
    .badge-yellow { background: rgba(246,173,85,0.15); color: #f6ad55; }
    .badge-red    { background: rgba(252,129,129,0.15); color: #fc8181; }
    .badge-blue   { background: rgba(99,179,237,0.15); color: #63b3ed; }
    .badge-purple { background: rgba(183,148,244,0.15); color: #b794f4; }
    .badge-gray   { background: rgba(160,174,192,0.15); color: #a0aec0; }
    table { border-collapse: separate; border-spacing: 0; }
    thead th { background: rgba(15,20,40,0.95); position: sticky; top: 0; z-index: 10; }
    tbody tr { transition: background 0.15s; }
    tbody tr:hover { background: rgba(255,255,255,0.03); }
    input, select { background: rgba(255,255,255,0.05); border: 1px solid rgba(255,255,255,0.1); color: #e2e8f0; transition: border-color 0.2s; }
    input:focus, select:focus { outline: none; border-color: #63b3ed; background: rgba(99,179,237,0.06); }
    input::placeholder { color: #4a5568; }
    select option { background: #1a2035; }
    .progress-bar { height: 6px; border-radius: 999px; background: rgba(255,255,255,0.08); overflow: hidden; }
    .progress-fill { height: 100%; border-radius: 999px; transition: width 0.6s ease; }
    .stat-card { transition: transform 0.2s; }
    .stat-card:hover { transform: translateY(-2px); }
    @keyframes fadeUp { from { opacity: 0; transform: translateY(12px); } to { opacity: 1; transform: translateY(0); } }
    .fade-up { animation: fadeUp 0.4s ease both; }
    ::-webkit-scrollbar { width: 6px; height: 6px; }
    ::-webkit-scrollbar-thumb { background: rgba(255,255,255,0.1); border-radius: 3px; }
    .loading { display:none; position:fixed; inset:0; background:rgba(10,15,30,0.8); z-index:100; align-items:center; justify-content:center; }
    .loading.show { display:flex; }
    .spinner { width:40px; height:40px; border:3px solid rgba(99,179,237,0.2); border-top-color:#63b3ed; border-radius:50%; animation:spin 0.8s linear infinite; }
    @keyframes spin { to { transform:rotate(360deg); } }
  </style>
</head>
<body>

<div id="loading" class="loading"><div class="spinner"></div></div>

<header class="glass sticky top-0 z-50 px-8 py-4 flex items-center justify-between">
  <div class="flex items-center gap-3">
    <div class="w-8 h-8 rounded-lg bg-blue-500 flex items-center justify-center text-white">
      <svg width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path d="M9 17a2 2 0 11-4 0 2 2 0 014 0zM19 17a2 2 0 11-4 0 2 2 0 014 0z"/><path d="M13 16V6a1 1 0 00-1-1H4a1 1 0 00-1 1v10l2 1h7l1-1z"/><path d="M13 7h5l3 4v3h-2"/></svg>
    </div>
    <div>
      <h1 class="text-sm font-semibold text-white leading-none">Driver Monitor</h1>
      <p class="text-xs text-slate-500 mt-0.5">Delivery Tracking Dashboard</p>
    </div>
  </div>
  <div id="fileInfo" class="hidden items-center gap-2 text-xs text-slate-400">
    <svg width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>
    <span id="fileName">–</span>
    <button onclick="resetApp()" class="ml-2 text-blue-400 hover:text-blue-300 underline">Ganti File</button>
  </div>
</header>

<main class="max-w-screen-xl mx-auto px-6 py-8">

  <!-- UPLOAD -->
  <div id="uploadSection" class="fade-up">
    <div class="text-center mb-10">
      <h2 class="text-3xl font-bold text-white mb-2">Upload Data Driver</h2>
      <p class="text-slate-400 text-sm">Unggah file Excel (.xlsx) untuk menampilkan data monitoring driver</p>
    </div>
    <div id="dropZone" class="drop-zone rounded-2xl p-16 text-center cursor-pointer max-w-xl mx-auto"
         onclick="document.getElementById('fileInput').click()"
         ondragover="handleDragOver(event)" ondragleave="handleDragLeave()" ondrop="handleDrop(event)">
      <div class="w-16 h-16 rounded-2xl bg-blue-500/10 border border-blue-500/20 flex items-center justify-center mx-auto mb-5">
        <svg width="28" height="28" fill="none" stroke="#63b3ed" stroke-width="1.5" viewBox="0 0 24 24">
          <path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/>
        </svg>
      </div>
      <p class="text-white font-medium mb-1">Drag & drop file Excel di sini</p>
      <p class="text-slate-500 text-sm">atau klik untuk pilih file</p>
      <p class="text-slate-600 text-xs mt-4">.xlsx · Maks 50MB</p>
      <input type="file" id="fileInput" accept=".xlsx,.xls" class="hidden" onchange="handleFile(event)" />
    </div>
    <div id="errorMsg" class="hidden mt-4 max-w-xl mx-auto glass rounded-xl p-4 border border-red-500/20">
      <p class="text-red-400 text-sm text-center" id="errorText"></p>
    </div>
    <div class="mt-8 max-w-2xl mx-auto glass rounded-xl p-5">
      <p class="text-xs text-slate-500 font-medium uppercase tracking-wider mb-3">Kolom yang dideteksi otomatis</p>
      <div class="flex flex-wrap gap-2">
        <span class="badge badge-blue">Driver Name</span>
        <span class="badge badge-purple">Contract Type</span>
        <span class="badge badge-green">Vehicle Type</span>
        <span class="badge badge-yellow">Zone ID</span>
        <span class="badge badge-gray">Delivery Progress</span>
        <span class="badge badge-red">Time Since Last Delivery</span>
      </div>
    </div>
  </div>

  <!-- DASHBOARD -->
  <div id="dashboardSection" class="hidden fade-up">
    <div id="statsRow" class="grid grid-cols-2 md:grid-cols-4 gap-4 mb-8"></div>
    <div class="glass rounded-2xl p-5 mb-6">
      <div class="flex items-center gap-2 mb-4">
        <svg width="16" height="16" fill="none" stroke="#63b3ed" stroke-width="2" viewBox="0 0 24 24"><polygon points="22 3 2 3 10 12.46 10 19 14 21 14 12.46 22 3"/></svg>
        <span class="text-sm font-semibold text-white">Filter & Pencarian</span>
        <button onclick="resetFilters()" class="ml-auto text-xs text-slate-500 hover:text-blue-400 transition-colors">↺ Reset</button>
      </div>
      <div class="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 lg:grid-cols-5 gap-3">
        <input id="searchDriver" type="text" placeholder="🔍 Cari nama driver..." class="rounded-lg px-3 py-2 text-sm" oninput="applyFilters()" />
        <div class="relative" id="contractDropdownWrapper">
          <button type="button" onclick="toggleContractDropdown(event)" id="contractBtn"
            class="w-full rounded-lg px-3 py-2 text-sm text-left flex items-center justify-between gap-2"
            style="background:rgba(255,255,255,0.05);border:1px solid rgba(255,255,255,0.1);color:#e2e8f0;min-height:38px">
            <span id="contractBtnLabel" class="truncate text-slate-400">Semua Contract Type</span>
            <svg width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24" class="flex-shrink-0 opacity-50"><polyline points="6 9 12 15 18 9"/></svg>
          </button>
          <div id="contractDropdown" class="hidden absolute z-50 mt-1 w-full rounded-xl shadow-2xl overflow-hidden"
               style="background:#141b2d;border:1px solid rgba(255,255,255,0.12);min-width:180px">
            <div class="p-2 border-b border-white/5 flex items-center justify-between">
              <button onclick="selectAllContracts(true)" class="text-xs text-blue-400 hover:text-blue-300 transition-colors">Pilih Semua</button>
              <button onclick="selectAllContracts(false)" class="text-xs text-slate-500 hover:text-slate-300 transition-colors">Hapus Semua</button>
            </div>
            <div id="contractOptions" class="p-2 flex flex-col gap-1 max-h-52 overflow-y-auto"></div>
          </div>
        </div>
        <select id="filterVehicle" class="rounded-lg px-3 py-2 text-sm" onchange="applyFilters()"><option value="">Semua Vehicle Type</option></select>
        <select id="filterZone" class="rounded-lg px-3 py-2 text-sm" onchange="applyFilters()"><option value="">Semua Zone</option></select>
        <select id="filterProgress" class="rounded-lg px-3 py-2 text-sm" onchange="applyFilters()">
          <option value="">Semua Progress</option>
          <option value="high">🟢 Tinggi (≥75%)</option>
          <option value="medium">🟡 Sedang (40–74%)</option>
          <option value="low">🔴 Rendah (&lt;40%)</option>
        </select>
      </div>
      <div class="flex flex-wrap gap-3 mt-4 pt-4 border-t border-white/5">
        <label onclick="toggleQuickFilter('progress100')" id="pill_progress100" class="flex items-center gap-2 cursor-pointer select-none px-4 py-2 rounded-xl border border-white/10 hover:border-orange-400/50 transition-all">
          <span class="w-4 h-4 rounded border-2 border-slate-600 flex items-center justify-center flex-shrink-0 transition-all" id="check_progress100"></span>
          <span class="text-xs font-medium text-slate-300 whitespace-nowrap">⚠️ Progress &lt; 100%</span>
          <span class="badge hidden ml-1" id="count_progress100" style="background:rgba(251,146,60,0.15);color:#fb923c"></span>
        </label>
        <label onclick="toggleQuickFilter('time1h')" id="pill_time1h" class="flex items-center gap-2 cursor-pointer select-none px-4 py-2 rounded-xl border border-white/10 hover:border-red-400/50 transition-all">
          <span class="w-4 h-4 rounded border-2 border-slate-600 flex items-center justify-center flex-shrink-0 transition-all" id="check_time1h"></span>
          <span class="text-xs font-medium text-slate-300 whitespace-nowrap">🕐 Last Delivery ≥ 1 jam</span>
          <span class="badge hidden ml-1" id="count_time1h" style="background:rgba(252,129,129,0.15);color:#fc8181"></span>
        </label>
      </div>
    </div>
    <div class="glass rounded-2xl overflow-hidden">
      <div class="px-5 py-4 flex items-center justify-between border-b border-white/5">
        <p class="text-sm font-medium text-white">Data Driver <span id="rowCount" class="text-slate-400 mono text-xs ml-1"></span></p>
        <div class="flex items-center gap-2">
          <select id="perPage" class="rounded-lg px-3 py-1.5 text-xs" onchange="applyFilters()">
            <option value="20">20 / halaman</option>
            <option value="50">50 / halaman</option>
            <option value="100">100 / halaman</option>
            <option value="all">Semua</option>
          </select>
          <button onclick="downloadPNG()" id="btnDownloadPng" title="Download as PNG"
            class="flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium transition-all"
            style="background:rgba(99,179,237,0.12);border:1px solid rgba(99,179,237,0.25);color:#63b3ed">
            <svg width="13" height="13" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24">
              <path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/>
            </svg>
            PNG
          </button>
        </div>
      </div>
      <div class="overflow-x-auto" style="max-height:560px;overflow-y:auto">
        <table class="w-full text-sm">
          <thead>
            <tr class="text-left text-xs text-slate-500 uppercase tracking-wider">
              <th class="px-5 py-3 font-medium w-10">#</th>
              <th class="px-5 py-3 font-medium cursor-pointer hover:text-blue-400 select-none" onclick="sortBy('driverName')">Driver Name <span id="sort_driverName"></span></th>
              <th class="px-5 py-3 font-medium cursor-pointer hover:text-blue-400 select-none" onclick="sortBy('contractType')">Contract Type <span id="sort_contractType"></span></th>
              <th class="px-5 py-3 font-medium cursor-pointer hover:text-blue-400 select-none" onclick="sortBy('vehicleType')">Vehicle Type <span id="sort_vehicleType"></span></th>
              <th class="px-5 py-3 font-medium cursor-pointer hover:text-blue-400 select-none" onclick="sortBy('zoneId')">Zone ID <span id="sort_zoneId"></span></th>
              <th class="px-5 py-3 font-medium cursor-pointer hover:text-blue-400 select-none" onclick="sortBy('deliveryProgress')">Delivery Progress <span id="sort_deliveryProgress"></span></th>
              <th class="px-5 py-3 font-medium cursor-pointer hover:text-blue-400 select-none" onclick="sortBy('timeSinceLastDelivery')">Time Since Last Delivery <span id="sort_timeSinceLastDelivery"></span></th>
            </tr>
          </thead>
          <tbody id="tableBody"></tbody>
        </table>
      </div>
      <div class="px-5 py-3 border-t border-white/5 flex items-center justify-between text-xs text-slate-500">
        <span id="paginationInfo"></span>
        <div id="paginationControls" class="flex gap-1"></div>
      </div>
    </div>
  </div>

</main>

<script>
let allData=[],filtered=[],currentPage=1,sortCol='',sortDir=1;
const quickFilters={progress100:false,time1h:false};

function toggleQuickFilter(key){
  quickFilters[key]=!quickFilters[key];
  const pill=document.getElementById('pill_'+key);
  const check=document.getElementById('check_'+key);
  if(quickFilters[key]){
    pill.style.borderColor='rgba(251,146,60,0.5)';
    pill.style.background='rgba(251,146,60,0.05)';
    check.innerHTML='<svg width="10" height="10" fill="none" stroke="#fb923c" stroke-width="3" viewBox="0 0 12 12"><polyline points="1 6 4.5 9.5 11 2"/></svg>';
    check.style.borderColor='#fb923c';
    check.style.background='rgba(251,146,60,0.2)';
  }else{
    pill.style.borderColor='rgba(255,255,255,0.1)';
    pill.style.background='';
    check.innerHTML='';
    check.style.borderColor='';
    check.style.background='';
  }
  applyFilters();
}

function handleDragOver(e){e.preventDefault();document.getElementById('dropZone').classList.add('drag-over');}
function handleDragLeave(){document.getElementById('dropZone').classList.remove('drag-over');}
function handleDrop(e){e.preventDefault();document.getElementById('dropZone').classList.remove('drag-over');const f=e.dataTransfer.files[0];if(f)uploadFile(f);}
function handleFile(e){uploadFile(e.target.files[0]);}

function showError(msg){const el=document.getElementById('errorMsg');el.classList.remove('hidden');document.getElementById('errorText').textContent=msg;}
function hideError(){document.getElementById('errorMsg').classList.add('hidden');}

function uploadFile(file){
  if(!file)return;
  hideError();
  document.getElementById('loading').classList.add('show');
  const fd=new FormData();
  fd.append('file',file);
  fetch('/upload',{method:'POST',body:fd})
    .then(r=>r.json())
    .then(res=>{
      document.getElementById('loading').classList.remove('show');
      if(res.error){showError(res.error);return;}
      document.getElementById('fileName').textContent=file.name;
      allData=res.data||[];
      populateFilters();applyFilters();
      document.getElementById('uploadSection').classList.add('hidden');
      document.getElementById('dashboardSection').classList.remove('hidden');
      document.getElementById('fileInfo').classList.remove('hidden');
      document.getElementById('fileInfo').classList.add('flex');
    })
    .catch(e=>{
      document.getElementById('loading').classList.remove('show');
      showError('Upload gagal: '+e.message);
    });
}

function resetApp(){
  allData=[];filtered=[];currentPage=1;sortCol='';sortDir=1;
  ['progress100','time1h'].forEach(key=>{if(quickFilters[key]){quickFilters[key]=true;toggleQuickFilter(key);}});
  hideError();
  document.getElementById('uploadSection').classList.remove('hidden');
  document.getElementById('dashboardSection').classList.add('hidden');
  document.getElementById('fileInfo').classList.add('hidden');
  document.getElementById('fileInfo').classList.remove('flex');
  document.getElementById('fileInput').value='';
}

function populateFilters(){
  const unique=k=>[...new Set(allData.map(d=>d[k]).filter(v=>v&&v!=='–'))].sort();
  const fill=(id,vals)=>{const el=document.getElementById(id);const cur=el.value;el.innerHTML=el.children[0].outerHTML;vals.forEach(v=>{const o=document.createElement('option');o.value=v;o.textContent=v;el.appendChild(o);});el.value=cur;};
  // build contract multi-select options
  const contractVals=unique('contractType');
  const optContainer=document.getElementById('contractOptions');
  if(optContainer){
    optContainer.innerHTML=contractVals.map(v=>
      '<label class="flex items-center gap-2.5 px-2 py-1.5 rounded-lg cursor-pointer hover:bg-white/5 transition-colors contract-opt-label" data-val="'+v+'">'+
      '<span class="w-4 h-4 rounded flex-shrink-0 flex items-center justify-center contract-check" style="border:2px solid rgba(255,255,255,0.2);transition:all 0.15s"></span>'+
      '<span class="text-xs text-slate-300 truncate">'+v+'</span></label>'
    ).join('');
    optContainer.querySelectorAll('.contract-opt-label').forEach(lbl=>{
      lbl.addEventListener('click',()=>{toggleContractOption(lbl.dataset.val);});
    });
  }
  updateContractBtn();
  fill('filterVehicle',unique('vehicleType'));
  fill('filterZone',unique('zoneId'));
}

function applyFilters(){
  const search=document.getElementById('searchDriver').value.toLowerCase();
  const selectedContracts=getSelectedContracts();
  const vehicle=document.getElementById('filterVehicle').value;
  const zone=document.getElementById('filterZone').value;
  const progress=document.getElementById('filterProgress').value;
  // count badge helpers (before filtering by quick filters)
  const cnt100=allData.filter(d=>{const p=parseProgress(d.deliveryProgress);return !isNaN(p)&&p<100;}).length;
  const cnt1h=allData.filter(d=>d.timeSinceMinutes>=60).length;
  const badge100=document.getElementById('count_progress100');
  const badge1h=document.getElementById('count_time1h');
  badge100.textContent=cnt100;badge100.classList.toggle('hidden',!cnt100);
  badge1h.textContent=cnt1h;badge1h.classList.toggle('hidden',!cnt1h);
  filtered=allData.filter(d=>{
    if(search&&!d.driverName.toLowerCase().includes(search))return false;
    if(selectedContracts.length>0&&!selectedContracts.includes(d.contractType))return false;
    if(vehicle&&d.vehicleType!==vehicle)return false;
    if(zone&&d.zoneId!==zone)return false;
    if(progress){const p=parseProgress(d.deliveryProgress);if(progress==='high'&&p<75)return false;if(progress==='medium'&&(p<40||p>=75))return false;if(progress==='low'&&p>=40)return false;}
    if(quickFilters.progress100){const p=parseProgress(d.deliveryProgress);if(isNaN(p)||p>=100)return false;}
    if(quickFilters.time1h){if(d.timeSinceMinutes<0||d.timeSinceMinutes<60)return false;}
    return true;
  });
  if(sortCol){filtered.sort((a,b)=>{let av=a[sortCol],bv=b[sortCol];if(sortCol==='deliveryProgress'){av=parseProgress(av);bv=parseProgress(bv);}if(sortCol==='timeSinceLastDelivery'){av=a.timeSinceMinutes;bv=b.timeSinceMinutes;}if(av<bv)return -sortDir;if(av>bv)return sortDir;return 0;});}
  currentPage=1;renderStats();renderTable();
}

function resetFilters(){
  ['searchDriver'].forEach(id=>document.getElementById(id).value='');
  ['filterVehicle','filterZone','filterProgress'].forEach(id=>document.getElementById(id).value='');
  selectAllContracts(false);
  sortCol='';sortDir=1;
  document.querySelectorAll('[id^="sort_"]').forEach(el=>el.textContent='');
  // reset quick filters
  ['progress100','time1h'].forEach(key=>{
    if(quickFilters[key]){quickFilters[key]=true;toggleQuickFilter(key);}
  });
  applyFilters();
}

function sortBy(col){
  if(sortCol===col)sortDir*=-1;else{sortCol=col;sortDir=1;}
  document.querySelectorAll('[id^="sort_"]').forEach(el=>el.textContent='');
  document.getElementById('sort_'+col).textContent=sortDir===1?' ↑':' ↓';
  applyFilters();
}

function renderStats(){
  const total=filtered.length;
  const progs=filtered.map(d=>parseProgress(d.deliveryProgress)).filter(p=>!isNaN(p));
  const avg=progs.length?Math.round(progs.reduce((a,b)=>a+b,0)/progs.length):0;
  const zones=new Set(filtered.map(d=>d.zoneId).filter(z=>z&&z!=='–')).size;
  const contracts=new Set(filtered.map(d=>d.contractType).filter(v=>v&&v!=='–')).size;
  const cards=[
    {label:'Total Driver',val:total,color:'#63b3ed'},
    {label:'Avg. Progress',val:avg+'%',color:'#68d391'},
    {label:'Zone Aktif',val:zones,color:'#b794f4'},
    {label:'Tipe Kontrak',val:contracts,color:'#f6ad55'},
  ];
  document.getElementById('statsRow').innerHTML=cards.map(c=>
    '<div class="glass rounded-2xl p-5 stat-card"><p class="text-xs text-slate-500 mb-3">'+c.label+'</p><p class="text-3xl font-bold" style="color:'+c.color+'">'+c.val+'</p></div>'
  ).join('');
}

function renderTable(){
  const perPage=document.getElementById('perPage').value;
  const total=filtered.length;
  let rows=filtered,start=0,end=total;
  if(perPage!=='all'){
    const pp=parseInt(perPage);
    const tp=Math.ceil(total/pp)||1;
    currentPage=Math.min(currentPage,tp);
    start=(currentPage-1)*pp;end=Math.min(start+pp,total);
    rows=filtered.slice(start,end);
    renderPagination(currentPage,tp,pp);
  }else{
    document.getElementById('paginationControls').innerHTML='';
    document.getElementById('paginationInfo').textContent=total+' data';
  }
  document.getElementById('rowCount').textContent='('+total+' data)';
  const tbody=document.getElementById('tableBody');
  if(!rows.length){tbody.innerHTML='<tr><td colspan="7" class="text-center py-20 text-slate-600 text-sm">Tidak ada data yang cocok dengan filter</td></tr>';return;}
  tbody.innerHTML=rows.map((d,i)=>{
    const prog=parseProgress(d.deliveryProgress);
    const hasNum=!isNaN(prog)&&prog>=0;
    const pd=hasNum?prog.toFixed(2)+'%':(d.deliveryProgressRaw||'–');
    const pc=prog>=75?'badge-green':prog>=40?'badge-yellow':prog>=0?'badge-red':'badge-gray';
    const fc=prog>=75?'#68d391':prog>=40?'#f6ad55':'#fc8181';
    const tc=timeColor(d.timeSinceMinutes);
    return '<tr class="border-t border-white/5">'+
      '<td class="px-5 py-3.5 text-slate-600 mono text-xs">'+(start+i+1)+'</td>'+
      '<td class="px-5 py-3.5"><div class="flex items-center gap-2.5">'+
        '<div class="w-8 h-8 rounded-full flex items-center justify-center text-xs font-semibold flex-shrink-0" style="background:'+strColor(d.driverName)+'22;color:'+strColor(d.driverName)+'">'+initials(d.driverName)+'</div>'+
        '<span class="text-white font-medium text-sm">'+esc(d.driverName)+'</span></div></td>'+
      '<td class="px-5 py-3.5"><span class="badge '+contractColor(d.contractType)+'">'+esc(d.contractType)+'</span></td>'+
      '<td class="px-5 py-3.5 text-slate-300 text-sm">'+vehicleIcon(d.vehicleType)+' '+esc(d.vehicleType)+'</td>'+
      '<td class="px-5 py-3.5"><span class="mono text-xs font-medium text-blue-400">'+esc(d.zoneId)+'</span></td>'+
      '<td class="px-5 py-3.5" style="min-width:160px">'+
      (hasNum
        ? '<div class="flex items-center gap-2"><div class="progress-bar flex-1"><div class="progress-fill" style="width:'+prog+'%;background:'+fc+'"></div></div><span class="badge '+pc+' mono text-xs">'+pd+'</span></div>'
        : '<span class="badge badge-gray text-xs">'+esc(pd)+'</span>'
      )+'</td>'+
      '<td class="px-5 py-3.5 text-sm '+tc+'">'+formatMinutes(d.timeSinceMinutes,d.timeSinceLastDelivery)+'</td>'+
    '</tr>';
  }).join('');
}

function renderPagination(cur,total,pp){
  document.getElementById('paginationInfo').textContent=((cur-1)*pp+1)+' – '+Math.min(cur*pp,filtered.length)+' dari '+filtered.length;
  const ctrl=document.getElementById('paginationControls');
  if(total<=1){ctrl.innerHTML='';return;}
  let pages=[];
  for(let i=1;i<=total;i++){if(i===1||i===total||(i>=cur-2&&i<=cur+2))pages.push(i);else if(pages[pages.length-1]!=='...')pages.push('...');}
  ctrl.innerHTML=pages.map(p=>{
    if(p==='...')return '<span class="px-1 text-slate-600">…</span>';
    const a=p===cur?'bg-blue-500 text-white':'text-slate-400 hover:text-white hover:bg-white/5';
    return '<button onclick="goPage('+p+')" class="w-7 h-7 rounded-lg text-xs '+a+' transition-colors">'+p+'</button>';
  }).join('');
}

function goPage(p){currentPage=p;renderTable();}

// helpers
// ── Contract multi-select ──────────────────────────────────────────────────
const selectedContractSet=new Set();

function getSelectedContracts(){return [...selectedContractSet];}

function toggleContractDropdown(e){
  e.stopPropagation();
  const dd=document.getElementById('contractDropdown');
  dd.classList.toggle('hidden');
}

function toggleContractOption(val){
  if(selectedContractSet.has(val))selectedContractSet.delete(val);
  else selectedContractSet.add(val);
  // update visual
  document.querySelectorAll('.contract-opt-label').forEach(lbl=>{
    const chk=lbl.querySelector('.contract-check');
    if(lbl.dataset.val===val){
      const active=selectedContractSet.has(val);
      chk.style.background=active?'#63b3ed':'';
      chk.style.borderColor=active?'#63b3ed':'rgba(255,255,255,0.2)';
      chk.innerHTML=active?'<svg width="10" height="10" fill="none" stroke="white" stroke-width="3" viewBox="0 0 12 12"><polyline points="1 6 4.5 9.5 11 2"/></svg>':'';
    }
  });
  updateContractBtn();
  applyFilters();
}

function selectAllContracts(select){
  document.querySelectorAll('.contract-opt-label').forEach(lbl=>{
    const val=lbl.dataset.val;
    const chk=lbl.querySelector('.contract-check');
    if(select){
      selectedContractSet.add(val);
      chk.style.background='#63b3ed';chk.style.borderColor='#63b3ed';
      chk.innerHTML='<svg width="10" height="10" fill="none" stroke="white" stroke-width="3" viewBox="0 0 12 12"><polyline points="1 6 4.5 9.5 11 2"/></svg>';
    }else{
      selectedContractSet.delete(val);
      chk.style.background='';chk.style.borderColor='rgba(255,255,255,0.2)';
      chk.innerHTML='';
    }
  });
  updateContractBtn();
  applyFilters();
}

function updateContractBtn(){
  const btn=document.getElementById('contractBtnLabel');
  const n=selectedContractSet.size;
  if(n===0){btn.textContent='Semua Contract Type';btn.style.color='#718096';}
  else if(n===1){btn.textContent=[...selectedContractSet][0];btn.style.color='#e2e8f0';}
  else{btn.textContent=n+' contract dipilih';btn.style.color='#63b3ed';}
}

// close dropdown when clicking outside
document.addEventListener('click',e=>{
  const wrapper=document.getElementById('contractDropdownWrapper');
  if(wrapper&&!wrapper.contains(e.target)){
    document.getElementById('contractDropdown').classList.add('hidden');
  }
});

function parseProgress(val){if(val===''||val==null||val===-1)return NaN;const n=parseFloat(val);return isNaN(n)?NaN:Math.min(100,Math.max(0,n));}
function initials(n){if(!n||n==='–')return '?';return n.split(' ').slice(0,2).map(w=>w[0]||'').join('').toUpperCase();}
function strColor(s){let h=0;for(let i=0;i<s.length;i++)h=s.charCodeAt(i)+((h<<5)-h);return 'hsl('+(Math.abs(h)%360)+',55%,65%)';}
function contractColor(t){t=(t||'').toLowerCase();if(t.includes('full')||t.includes('permanent'))return 'badge-green';if(t.includes('part')||t.includes('freelance'))return 'badge-yellow';if(t.includes('temp')||t.includes('short'))return 'badge-red';return 'badge-blue';}
function vehicleIcon(t){t=(t||'').toLowerCase();if(t.includes('motor')||t.includes('bike'))return '🏍️';if(t.includes('mobil')||t.includes('car')||t.includes('van'))return '🚗';if(t.includes('truck')||t.includes('truk'))return '🚛';return '🚚';}
function timeColor(minutes){const m=extractMin(minutes);if(m===null||m<0)return 'text-slate-400';if(m<30)return 'text-green-400';if(m<60)return 'text-yellow-400';return 'text-red-400';}
function extractMin(val){if(val==null||val===-1)return null;const n=parseInt(val);return isNaN(n)?null:n;}
function esc(s){const d=document.createElement('div');d.textContent=s;return d.innerHTML;}

function downloadPNG(){
  const btn=document.getElementById('btnDownloadPng');
  const origText=btn.innerHTML;
  btn.innerHTML='<svg width="13" height="13" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24" style="animation:spin 0.8s linear infinite"><circle cx="12" cy="12" r="10" stroke-opacity="0.25"/><path d="M12 2a10 10 0 0110 10" stroke="#63b3ed"/></svg> Rendering...';
  btn.disabled=true;

  // Capture the table card (the glass card wrapping the table)
  const target=document.querySelector('#dashboardSection .glass.rounded-2xl.overflow-hidden');
  if(!target){btn.innerHTML=origText;btn.disabled=false;return;}

  // Also capture stats + filters for context — capture whole dashboard
  const dash=document.getElementById('dashboardSection');

  html2canvas(dash,{
    backgroundColor:'#0a0f1e',
    scale:2,
    useCORS:true,
    logging:false,
    windowWidth:dash.scrollWidth,
    windowHeight:dash.scrollHeight,
    scrollX:0,
    scrollY:0,
  }).then(canvas=>{
    const link=document.createElement('a');
    const now=new Date();
    const ts=now.getFullYear()+'-'+String(now.getMonth()+1).padStart(2,'0')+'-'+String(now.getDate()).padStart(2,'0')+'_'+String(now.getHours()).padStart(2,'0')+String(now.getMinutes()).padStart(2,'0');
    link.download='driver-monitor_'+ts+'.png';
    link.href=canvas.toDataURL('image/png');
    link.click();
    btn.innerHTML=origText;
    btn.disabled=false;
  }).catch(()=>{
    btn.innerHTML=origText;
    btn.disabled=false;
  });
}
function formatMinutes(minutes,raw){
  if(minutes==null||minutes<0)return raw&&raw!=='–'?esc(raw):'–';
  if(minutes===0)return '<span class="text-green-400">0m</span>';
  const h=Math.floor(minutes/60);
  const m=minutes%60;
  if(h>0&&m>0)return h+'j '+m+'m';
  if(h>0)return h+'j';
  return m+'m';
}
</script>
</body>
</html>`
