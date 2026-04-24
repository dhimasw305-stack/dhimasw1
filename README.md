# dhimasw1
khusus digital scoring dhimas
<!DOCTYPE html>
<html lang="id">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>DHIMAS WICAKSONO - Bracket System & Digital Scoring</title>
    <link rel="stylesheet" href="style.css">
    <script src="https://unpkg.com/docx@8.2.2/build/index.js"></script>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/FileSaver.js/2.0.5/FileSaver.min.js"></script>
</head>
<body>

<div class="sidebar no-print">
    <h2 style="font-size: 18px; margin-bottom: 10px;">DHIMAS WICAKSONO</h2>
    
    <div style="display: flex; gap: 5px; margin-bottom: 15px;">
        <button id="btn-undo" onclick="undoAction()" style="background: #7f8c8d; flex: 1; padding: 8px; opacity: 0.4; cursor: not-allowed; margin-bottom: 0;" title="Kembalikan aksi terakhir">↩️ Undo</button>
        <button id="btn-redo" onclick="redoAction()" style="background: #7f8c8d; flex: 1; padding: 8px; opacity: 0.4; cursor: not-allowed; margin-bottom: 0;" title="Ulangi aksi yang di-undo">↪️ Redo</button>
    </div>

    <button onclick="showTab('setup')">1. Nama Event</button>
    <button onclick="showTab('dojang')">2. Database Dojang</button>
    <button onclick="showTab('categories')">3. Kelas (Categories)</button>
    <button onclick="showTab('competitors')">4. Input Massal (Excel)</button>
    <button onclick="showTab('rekap')">5. Rekap Pertandingan</button>
    <button onclick="renderAllPreviews(); showTab('preview')">6. Cetak Bagan</button>
    <button onclick="showTab('juara')" style="background-color: #8e44ad; color: white;">🏆 7. Rekap & Klasemen Juara</button>
    <button onclick="showTab('scoring')" style="background-color: #2980b9; color: white; margin-top: 5px; border: 2px solid white;">📟 8. Digital Scoring</button>
    <hr>
    <div class="export-zone">
        <button class="btn-print" onclick="window.print()" style="background: #e67e22; width:100%; height:50px; font-size:16px; border:none; border-radius:4px; color:white; font-weight:bold; cursor:pointer;">🖨️ Cetak / Save PDF</button>
        <button onclick="exportData()" style="background: #27ae60; margin-top: 5px; width:100%; padding: 12px; border-radius: 4px; cursor: pointer; font-weight: bold; color: white; border: none;">💾 Backup Data (JSON)</button>
        <label class="btn-import" style="background: #f39c12; margin-top: 5px; display: block; text-align: center; padding: 12px; border-radius: 4px; cursor: pointer; font-weight: bold; color: white;">
            📂 Load Data (JSON)
            <input type="file" id="import-file" accept=".json" onchange="importData(event)" style="display: none;">
        </label>
        <button onclick="resetProgram()" style="background: #c0392b; margin-top: 20px; width:100%; padding: 12px; border-radius: 4px; cursor: pointer; font-weight: bold; color: white; border: none;">⚠️ RESET SEMUA</button>
    </div>
</div>

<div class="content">
    <div id="tab-setup" class="tab-content active">
        <h1>Nama Kejuaraan</h1>
        <div class="input-card">
            <input type="text" id="event-name" value="BAGAN KYURUGI PRESTASI & PEMULA CUP" onchange="saveState(); saveData();">
        </div>
    </div>

    <div id="tab-dojang" class="tab-content">
        <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 15px; flex-wrap: wrap; gap: 10px;">
            <h1 style="margin: 0;">Manajemen Database Dojang</h1>
            <button id="btn-toggle-dojang" onclick="toggleDojangInput()" style="background: #34495e; color: white; border: none; padding: 8px 15px; border-radius: 5px; font-weight: bold; cursor: pointer; box-shadow: 0 2px 5px rgba(0,0,0,0.2);">➖ Sembunyikan Form Input</button>
        </div>
        
        <div style="display: flex; gap: 20px; flex-wrap: wrap;">
            
            <div class="input-card" id="panel-input-dojang" style="flex: 1; min-width: 320px; transition: 0.3s; display: block;">
                <h3 style="margin-top:0; color:#2c3e50; border-bottom:2px solid #3498db; padding-bottom:5px;">➕ Tambah Atlet (Copy-Paste)</h3>
                <p style="font-size:12px; color:#7f8c8d; margin-bottom:15px;">Paste data atlet di sini untuk <b>menambahkan</b> peserta ke dalam kelas tanpa menghapus data sebelumnya.</p>
                
                <label style="font-weight:bold; font-size:13px; display:block; margin-bottom:5px;">1. Pilih Kelas Tujuan:</label>
                <select id="manual-cat" style="width:100%; padding:8px; margin-bottom:15px; border:1px solid #ccc; border-radius:4px;"></select>
                
                <label style="font-weight:bold; font-size:13px; display:block; margin-bottom:5px;" for="manual-bulk-input">2. Paste Excel:</label>
                <textarea id="manual-bulk-input" placeholder="Misal:&#10;Dhimas&#9;Garuda&#9;35&#9;140&#10;Budi&#9;Garuda&#9;36&#9;142" style="width:100%; height:120px; padding:8px; border:1px solid #ccc; border-radius:4px; margin-bottom:10px; font-family:monospace; font-size:12px;" oninput="renderManualInputTable()"></textarea>
                
                <div id="manual-table-preview" style="margin-bottom: 15px; max-height: 180px; overflow-y: auto; border: 1px solid #bdc3c7; display:none; border-radius:4px;"></div>
                
                <button onclick="addManualBulk()" style="width:100%; background:#27ae60; color:white; border:none; padding:12px; font-weight:bold; border-radius:4px; cursor:pointer;">💾 Tambahkan ke Bagan</button>
            </div>

            <div class="input-card" id="panel-table-dojang" style="flex: 2; min-width: 400px; transition: 0.3s;">
                <div style="display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #3498db; padding-bottom: 5px; margin-bottom: 15px;">
                    <h3 style="margin: 0; color: #2c3e50;">🗂️ Daftar Atlet Per Dojang</h3>
                    <button onclick="renderDojangDatabase()" style="background:#3498db; color:white; border:none; padding:5px 10px; border-radius:4px; cursor:pointer; font-size:12px;">🔄 Refresh List</button>
                </div>
                <div id="dojang-db-container" style="max-height: 600px; overflow-y: auto; padding-right: 5px;"></div>
            </div>
        </div>
    </div>

    <div id="tab-categories" class="tab-content">
        <h1>Manajemen Kelas</h1>
        <div class="input-card">
            <div style="display: flex; gap: 10px; margin-bottom: 20px; flex-wrap: wrap;">
                <input type="text" id="new-cat-name" placeholder="Nama Kelas (Misal: U-45 KG PUTRA)" style="flex: 2; min-width: 200px;">
                <select id="new-cat-type" style="flex: 1; min-width: 150px;">
                    <option value="pemula">Pemula</option>
                    <option value="prestasi">Prestasi</option>
                </select>
                <input type="text" id="new-cat-court" placeholder="Lap (Misal: 1, 2, A)" value="1" style="flex: 1; min-width: 120px;">
                <button id="btn-add-cat" class="btn-add" onclick="addCategory()">+ Tambah</button>
                <button id="btn-cancel-edit" class="btn-delete" style="display:none; margin-top:0;" onclick="cancelEdit()">Batal</button>
            </div>
            <div id="category-list-container"></div>
        </div>
    </div>

    <div id="tab-competitors" class="tab-content">
        <h1>Input Peserta Massal (Copy-Paste Excel)</h1>
        <div class="input-card">
            <div style="display: flex; gap: 15px; margin-bottom: 15px; flex-wrap: wrap;">
                <div style="flex: 1; min-width: 150px;">
                    <label style="font-weight: bold; font-size: 14px;">1. Pilih Lapangan:</label>
                    <select id="select-court-input" onchange="filterClassesByCourt()"></select>
                </div>
                <div style="flex: 2; min-width: 200px;">
                    <label style="font-weight: bold; font-size: 14px;">2. Pilih Kelas:</label>
                    <select id="select-category-input" onchange="loadCompetitorInput()"></select>
                </div>
                <div style="flex: 1; min-width: 150px;">
                    <label style="font-weight: bold; font-size: 14px;">3. Max Beda Tinggi:</label>
                    <div style="display: flex; align-items: center; gap: 5px; margin-top:5px;">
                        <input type="number" id="height-tolerance" value="5" style="width:60px; padding:6px; border-radius:4px; border:1px solid #ccc;" onchange="renderMiniPreview()"> 
                        <span style="font-size:12px; font-weight:bold;">Cm</span>
                    </div>
                    
                    <div style="margin-top: 10px;">
                        <label style="font-weight: bold; font-size: 14px;">4. Max Atlet / Pool (Pemula):</label>
                        <div style="display: flex; align-items: center; gap: 5px; margin-top:5px;">
                            <input type="number" id="max-per-pool" value="4" min="2" max="4" style="width:60px; padding:6px; border-radius:4px; border:1px solid #ccc;" onchange="renderMiniPreview()"> 
                            <span style="font-size:12px; font-weight:bold;">Orang</span>
                        </div>
                    </div>

                    <div style="margin-top: 15px; display: flex; flex-direction: column; gap: 5px;">
                        <label style="font-size: 12px; display: flex; align-items: center; gap: 5px; cursor: pointer; font-weight: bold; color: #2c3e50;">
                            <input type="checkbox" id="show-warning-check" checked onchange="renderMiniPreview()"> Tampilkan ⚠️ Peringatan
                        </label>
                        <label style="font-size: 12px; display: flex; align-items: center; gap: 5px; cursor: pointer; font-weight: bold; color: #2c3e50;">
                            <input type="checkbox" id="show-stats-check" checked onchange="renderMiniPreview()"> Tampilkan 🔢 Angka BB/TB
                        </label>
                    </div>
                </div>
            </div>
            
            <div style="background: #e8f4f8; border-left: 4px solid #3498db; padding: 10px; margin-bottom: 10px; font-size: 12px; color: #2c3e50;">
                <b>💡 CARA INPUT (EXCEL):</b> Paste data dari Excel ke kotak di bawah. Wajib Format 4 Kolom: <b>[Nama]</b>, <b>[Dojang]</b>, <b>[BB]</b>, <b>[TB]</b>.
            </div>

            <textarea id="competitor-input" placeholder="Contoh Paste Excel:&#10;Dhimas&#9;Garuda&#9;35&#9;140" oninput="renderInputTable()"></textarea>
            <div id="table-preview-container" style="margin-top: 10px; margin-bottom: 15px; max-height: 250px; overflow-y: auto; border: 1px solid #bdc3c7; display:none; border-radius:4px;"></div>

            <div style="margin-top: 10px; margin-bottom: 30px; display:flex; gap:10px; flex-wrap:wrap;">
                <button class="btn-save" onclick="saveCompetitors()" style="flex:2; min-width:150px;">💾 Simpan & Timpa Peserta</button>
                <button class="btn-random" id="btn-smart-match" onclick="smartMatch()" style="display:none; background:#8e44ad; flex:2; min-width:200px;">⚖️ Smart Match</button>
                <button class="btn-random" id="btn-random-specific" onclick="randomizeCurrentClass()" style="display:none; flex:1; min-width:150px;">🎲 Acak Biasa</button>
            </div>
            
            <div style="border-top: 2px dashed #bdc3c7; padding-top: 20px;">
                <h3 style="margin-top: 0; color: var(--primary);">👀 Live Preview Bagan</h3>
                <div id="mini-preview" class="folio-page" style="min-height: auto; padding: 20px; box-shadow: none; border: 1px solid #ecf0f1; background: #fafafa; overflow-x: auto;"></div>
            </div>
        </div>
    </div>

    <div id="tab-rekap" class="tab-content">
        <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 20px;">
            <h2 style="margin: 0;">📋 Rekap Pertandingan per Dojang</h2>
            <div>
                <button onclick="renderDojangRecap()" style="background: #27ae60; color: white; padding: 10px 15px; border: none; border-radius: 4px; cursor: pointer; font-weight: bold;">🔄 Generate Data</button>
                <button onclick="printRecap()" style="background: #2980b9; color: white; margin-left: 10px; padding: 10px 15px; border: none; border-radius: 4px; cursor: pointer; font-weight: bold;">🖨️ Cetak Rekap</button>
            </div>
        </div>
        <div id="rekap-container" style="background: white; border: 1px solid #ccc; padding: 20px; border-radius: 5px; min-height: 200px;"></div>
    </div>

    <div id="tab-preview" class="tab-content">
        <div class="no-print" style="margin-bottom: 20px; background: white; padding: 15px; border-radius: 8px; box-shadow: 0 2px 10px rgba(0,0,0,0.1); display: flex; align-items: center; gap: 15px;">
            <label style="font-weight: bold;">🎯 Filter Cetak:</label>
            <select id="filter-court" onchange="renderAllPreviews()" style="width: 250px; padding: 10px; font-size: 14px; font-weight:bold;">
                <option value="all">-- Semua Lapangan --</option>
            </select>
            <div style="border-left: 2px solid #bdc3c7; padding-left: 15px; display: flex; gap: 15px;">
                <label style="font-size: 14px; display: flex; align-items: center; gap: 5px; cursor: pointer; font-weight:bold;">
                    <input type="checkbox" id="print-warning-check" checked onchange="renderAllPreviews()"> ⚠️ Peringatan
                </label>
                <label style="font-size: 14px; display: flex; align-items: center; gap: 5px; cursor: pointer; font-weight:bold;">
                    <input type="checkbox" id="print-stats-check" checked onchange="renderAllPreviews()"> 🔢 Angka BB/TB
                </label>
            </div>
        </div>
        <div id="folio-preview" class="folio-page"></div>
    </div>

    <div id="tab-juara" class="tab-content">
        <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 20px; flex-wrap:wrap; gap:10px;">
            <h1 style="margin: 0; color: #8e44ad;">🏆 Rekap & Klasemen Juara Umum</h1>
            <div>
                <button id="btn-toggle-juara" onclick="toggleJuaraInput()" style="background: #34495e; color: white; padding: 10px 15px; border: none; border-radius: 4px; cursor: pointer; font-weight: bold; margin-right: 5px;">➖ Sembunyikan Form</button>
                <button onclick="printJuara()" style="background: #2980b9; color: white; padding: 10px 15px; border: none; border-radius: 4px; cursor: pointer; font-weight: bold;">🖨️ Cetak List Juara Kelas</button>
                <button onclick="printKlasemen()" style="background: #e67e22; color: white; padding: 10px 15px; border: none; border-radius: 4px; cursor: pointer; font-weight: bold; margin-left: 5px;">🖨️ Cetak Klasemen Dojang</button>
            </div>
        </div>

        <div style="display: flex; gap: 20px; flex-wrap: wrap;">
            <div class="input-card" id="panel-input-juara" style="flex: 1; min-width: 320px; transition: 0.3s; display: block;">
                <h3 style="margin-top:0; color:#2c3e50; border-bottom:2px solid #8e44ad; padding-bottom:5px;">🥇 Input Hasil Juara Kelas</h3>
                <p style="font-size:12px; color:#7f8c8d; margin-bottom:15px;">Pilih kelas yang sudah selesai, lalu tetapkan juaranya dari tabel di bawah.</p>
                
                <label style="font-weight:bold; font-size:13px; display:block; margin-bottom:5px;">1. Pilih Kelas:</label>
                <select id="juara-cat-select" onchange="loadJuaraInput()" style="width:100%; padding:8px; margin-bottom:20px; border:1px solid #ccc; border-radius:4px; font-weight:bold;"></select>
                
                <div id="form-juara-inputs" style="display: none;">
                    <div id="juara-table-input-container" style="margin-bottom:15px; max-height:400px; overflow-y:auto; border:1px solid #bdc3c7; border-radius:4px;"></div>
                    <button onclick="saveJuara()" style="width:100%; background:#8e44ad; color:white; border:none; padding:12px; font-weight:bold; border-radius:4px; cursor:pointer; font-size:14px; box-shadow: 0 4px 6px rgba(0,0,0,0.1);">💾 Simpan Hasil Juara</button>
                </div>
                <div id="juara-empty-msg" style="text-align: center; color: #7f8c8d; font-size: 13px; padding: 20px; border: 1px dashed #ccc; border-radius: 5px;">Pilih kelas di atas terlebih dahulu.</div>
            </div>

            <div style="flex: 2; min-width: 400px; display: flex; flex-direction: column; gap: 20px;" id="panel-table-juara">
                
                <div class="input-card" style="background: #fffdf5; border: 1px solid #f1c40f;">
                    <div style="display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #f1c40f; padding-bottom: 5px; margin-bottom: 15px; flex-wrap:wrap;">
                        <h3 style="margin: 0; color: #d35400;">👑 KLASEMEN JUARA UMUM (PER DOJANG)</h3>
                        <div style="display: flex; gap: 10px; align-items: center; margin-top:5px;">
                            <label style="font-weight: bold; font-size: 12px;">Sortir by:</label>
                            <select id="sort-klasemen" onchange="renderKlasemen()" style="padding: 5px; border-radius: 3px; font-size: 12px; border: 1px solid #ccc;">
                                <option value="medal">Emas Terbanyak</option>
                                <option value="point">Poin Tertinggi (5-3-1)</option>
                            </select>
                        </div>
                    </div>
                    <div id="klasemen-container" style="max-height: 400px; overflow-y: auto;"></div>
                </div>

                <div class="input-card">
                    <div style="display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #8e44ad; padding-bottom: 5px; margin-bottom: 15px;">
                        <h3 style="margin: 0; color: #2c3e50;">📑 Tabel Rekap Juara Per Kelas</h3>
                        <button onclick="renderJuaraTable()" style="background:#8e44ad; color:white; border:none; padding:5px 10px; border-radius:4px; cursor:pointer; font-size:12px;">🔄 Refresh List</button>
                    </div>
                    <div id="juara-table-container" style="max-height: 400px; overflow-y: auto; padding-right: 5px;"></div>
                </div>

            </div>
        </div>
    </div>

    <div id="tab-scoring" class="tab-content" style="height: calc(100vh - 60px);">
        <div style="display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #2980b9; padding-bottom: 10px; margin-bottom: 15px; flex-wrap: wrap; gap: 10px;">
            <div style="display: flex; align-items: center; gap: 10px;">
                <h3 style="margin: 0; color: #2c3e50;">📟 Digital Scoring System</h3>
            </div>
            
            <div style="display: flex; align-items: center; gap: 10px; background: #e8f4f8; padding: 10px; border-radius: 6px; border: 1px solid #3498db; flex-wrap: wrap;">
                <label style="font-weight: bold; font-size: 13px; color:#2980b9;">🔄 SINKRONISASI BAGAN:</label>
                <select id="sync-court-select" onchange="loadSyncMatches()" style="padding: 6px; border-radius: 4px; border: 1px solid #bdc3c7; font-size: 13px; font-weight:bold;">
                    <option value="">-- Lapangan --</option>
                </select>
                <select id="sync-match-select" style="padding: 6px; border-radius: 4px; border: 1px solid #bdc3c7; font-size: 13px; font-weight:bold; min-width: 250px;">
                    <option value="">-- Pilih Partai (Otomatis dari Bagan) --</option>
                </select>
                <button onclick="sendToScoreboard()" style="background:#27ae60; color:white; border:none; padding:8px 15px; border-radius:4px; cursor:pointer; font-weight:bold; font-size: 13px; box-shadow: 0 2px 4px rgba(0,0,0,0.1);">📤 Kirim ke Papan Skor</button>
            </div>

            <button onclick="document.getElementById('frame-scoreboard').requestFullscreen()" style="background:#2980b9; color:white; border:none; padding:8px 15px; border-radius:4px; cursor:pointer; font-weight:bold;">
                🖥️ Full Screen Skor
            </button>
        </div>
        
        <iframe id="frame-scoreboard" src="scoreboard.html" style="width: 100%; height: calc(100% - 80px); border: 2px solid #bdc3c7; border-radius: 8px; box-sizing: border-box; background: #111;"></iframe>
    </div>

</div>

<script src="script.js"></script>
</body>
</html>
