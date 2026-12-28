# Auto Report SECM | Runbook DevOps

## 01 / Persiapan rilis

**Tujuan:** pasang autentikasi API tanpa mengubah alur upload, generate, review, dan download. Panduan ini untuk pembaruan service Windows yang sudah ada, dengan NSSM dan IIS di host yang sama.

**Acuan:** repo ilhaam43/document-csv-parser, branch `dev`. Patch `77dd646` hanya baseline autentikasi. Untuk hardening lanjutan, verifikasi SHA rilis yang disetujui, termasuk `report_web/uploads.py`, backend, templates dan static dari versi yang sama. Cek [batas upload dan kontrol server](windows-server-public-deployment.md#request-limits-and-incident-checks). Dokumen ini bukan bukti bahwa temuan sudah ditutup.

### Sebelum maintenance

- **PIC aplikasi:** setujui daftar username, penerima email jika dipakai, jam maintenance, dan operator UAT. Semua akun aplikasi punya tingkat akses yang sama. Jangan bagikan tautan job lintas tim.
- **DevOps:** pastikan metode deploy, nama service, direktori, port, dan akun Windows yang menjalankan Excel. Jika memakai Scheduled Task, container, atau proxy beda host, jangan memasang service kedua. Sesuaikan mekanisme deployment lebih dulu.
- **DevOps:** catat commit aktif, simpan konfigurasi service, proxy, dan versi secret yang berlaku di penyimpanan terbatas. Siapkan akses pemulihan. Jangan menyalin data laporan ke tiket.
- **Operator:** hentikan pengajuan baru, tunggu job aktif selesai, lalu unduh hasil yang diperlukan. Restart dapat memutus status job Daily. Batasi akses dari proxy selama pergantian versi.

### Periksa versi sebelum mengubah server

Contoh untuk deployment berbasis Git. Jalankan PowerShell Administrator dari server yang disetujui. Ganti nilai contoh sesuai inventaris. Jalankan tiap blok bertahap; berhenti jika perintah gagal.

```powershell
$App = 'C:\Apps\document-csv-parser'
$Svc = 'document-csv-parser'
$Port = 8000
$Url = 'https://reports.example.com'
Set-Location -LiteralPath $App
Get-Service -Name $Svc
git status -sb
git rev-parse HEAD
git fetch origin dev
git log -1 --oneline origin/dev
```

**Syarat lanjut:** checkout bersih di `dev`, commit tujuan sudah disetujui dan memuat patch. Jika memakai CI/CD, pilih artefak yang disetujui, bukan pull manual di server. Jangan timpa perubahan lokal.

**Urutan:** siapkan akun pada bagian 02, pasang rilis dan konfigurasi bagian 03, lalu jalankan seluruh pemeriksaan bagian 04 sebelum membuka akses.

### Rujukan konfigurasi

Panduan repo: `docs/windows-server-public-deployment.md`. Gunakan file Markdown untuk menyalin perintah. Verifikasi pengaturan environment dan proxy di dokumentasi resmi berikut.

- NSSM: https://nssm.cc/usage
- Uvicorn: https://www.uvicorn.org/settings/

## 02 / Akun dan token

**Satu user, satu token.** DevOps membuat kredensial produksi. Pengguna memasukkan username dan token asli sebagai password pada dialog browser. Service hanya menerima peta username ke hash SHA-256. Jangan pakai password buatan sendiri atau token lokal.

### Buat beberapa akun sekaligus

Gunakan PowerShell 7 di terminal privat yang disetujui, dengan Python 3 dan tanpa perekaman output rahasia. Bila sesi direkam, gunakan generator dan distribusi dari vault perusahaan, bukan blok yang menampilkan token ini. Jangan menonaktifkan kontrol audit.

```powershell
# HANYA untuk instalasi awal, bukan menambah ke daftar lama
$Users = @{}
$Names = @('operator01', 'operator02', 'operator03')
```

Untuk perubahan akun yang sudah ada, lewati blok awal. Muat JSON lengkap terbaru dari secret manager ke sesi admin sebagai `SECM_API_USERS`. Di PowerShell 7 gunakan `$Users = $env:SECM_API_USERS | ConvertFrom-Json -AsHashtable`. Pastikan daftar tidak kosong dan sesuai inventaris. Contoh penambahan: `$Names = @('operator04')`.

```powershell
foreach ($Name in $Names) {
    if ($Name -cnotmatch '^[a-z0-9_.@-]{1,128}$' -or $Users.Contains($Name)) {
        throw 'Nama tidak valid atau akun sudah ada.'
    }
    $token = python -c "import secrets; print(secrets.token_urlsafe(32))"
    if ($LASTEXITCODE -ne 0 -or $token -cnotmatch '^[A-Za-z0-9_-]{43}$') {
        throw 'Pembuatan token gagal.'
    }
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        $bytes = $sha.ComputeHash([Text.Encoding]::ASCII.GetBytes($token))
        $Users[$Name] = [BitConverter]::ToString($bytes).Replace('-','').ToLowerInvariant()
    } finally { $sha.Dispose() }
    Write-Host "$Name : $token"
    Remove-Variable token
}
```

Serahkan tiap token hanya kepada pemilik melalui password manager yang disetujui. Jangan kirim ke grup, email biasa, Git, atau tiket. Jika token hilang, buat yang baru.

### Tambah, rotasi, atau cabut

- **Tambah:** muat peta lama dan jalankan loop di atas untuk nama baru saja.
- **Rotasi:** pada salinan peta lama, hapus entri target dengan `$Users.Remove('operator02')`, isi `$Names = @('operator02')`, lalu jalankan loop. Jangan simpan sebelum token baru berhasil dibuat.
- **Cabut:** hapus hanya entri target dan lewati loop. Jangan menghapus akun terakhir tanpa rencana penghentian akses. Lanjut ke bagian 03 untuk menyimpan dan menerapkan perubahan.

## 03 / Konfigurasi dan redeploy

### Simpan konfigurasi service

Jalankan di sesi pembuatan akun. Periksa daftar user dan bandingkan dengan versi sebelumnya. Ambil isi variabel `$Json` di konsol privat dan simpan sebagai satu string JSON utuh di secret manager. Jangan gunakan format array, kutip luar tambahan, atau token asli.

```powershell
if (-not $Users -or $Users.Count -eq 0) { throw 'Daftar kosong' }
foreach ($entry in $Users.GetEnumerator()) {
    if ($entry.Key -cnotmatch '^[A-Za-z0-9_.@-]{1,128}$' -or
        $entry.Value -cnotmatch '^[a-f0-9]{64}$') { throw 'Format salah' }
}
$Users.Keys
$Json = $Users | ConvertTo-Json -Compress
```

- **SECM_API_USERS** wajib. Contoh bentuk saja: `{"operator01":"<hash01>","operator02":"<hash02>"}`. Ganti seluruh placeholder dengan hasil `$Json`. JSON kosong atau tidak valid menyebabkan HTTP 503.
- **SECM_EMAIL_RECIPIENTS** bila fitur email dipakai: alamat yang disetujui dipisah koma. Jika kosong, persiapan email ditolak. Set **SCREENSHOT_BASE_URL** ke URL HTTPS aplikasi ditambah `/screenshots`. Perbarui tool pengirim lokal; verifikasi juga kontrol SMTP.

Injeksikan melalui mekanisme secret service yang disetujui. Bila kebijakan mengizinkan NSSM, buka `nssm edit $Svc`, tab Environment, isi satu baris `NAMA=nilai` per variabel. Pertahankan variabel lain dan batasi akses konfigurasi. Jangan gunakan opsi penggantian seluruh environment. Variabel sesi PowerShell saja tidak mengubah service.

### Perbarui service yang sudah ada

Kembali ke sesi bagian 01. Setelah job selesai, hentikan service. Jika hanya rotasi akun, lewati Git dan installer, perbarui environment lalu restart service.

```powershell
Stop-Service -Name $Svc -ErrorAction Stop
git pull --ff-only origin dev
if ($LASTEXITCODE) { throw 'Pull gagal' }
git rev-parse HEAD
git merge-base --is-ancestor 77dd646 HEAD
if ($LASTEXITCODE) { throw 'Patch VA belum ada' }
```

Cocokkan kembali SHA dengan rilis yang disetujui. Untuk NSSM yang sudah ada, terapkan parameter peluncuran baru. Pastikan Python, NSSM, dan akun Excel sesuai server.

```powershell
.\deployment\windows\Install-DocumentCsvParserService.ps1 -AppPath $App -ServiceName $Svc -Port $Port -NoStart
```

Periksa kembali environment dan akun service sebelum start. Parameter yang diharapkan: satu worker, bind `127.0.0.1`, dan hanya percaya proxy `127.0.0.1`. Pull saja tidak memperbarui parameter NSSM.

## 04 / Verifikasi dan pemulihan

### IIS dan jaringan

- Gunakan HTTPS dengan sertifikat valid. Teruskan Host yang disetujui, Authorization dan WWW-Authenticate ke/dari aplikasi. Jangan biarkan IIS mengambil alih dialog Basic aplikasi. Timpa X-Forwarded-Proto dengan `https` dan X-Forwarded-For dengan IP klien tepercaya.
- Proxy semua route, termasuk `/outputs` dan `/screenshots`. Jangan sajikan direktori aplikasi langsung. Tutup akses jaringan langsung ke port backend. Batasi jaringan pengguna dan pisahkan server dari jaringan manajemen sesuai kebijakan.
- Redaksi kredensial di log, nonaktifkan cache respons, sesuaikan batas upload dan timeout transfer. Aktifkan pemantauan kegagalan login, pembatasan request dan aktivitas email. Jangan mengirim email produksi saat UAT.

### Start dan uji sebelum membuka akses

```powershell
Start-Service -Name $Svc -ErrorAction Stop
Get-Service -Name $Svc
Invoke-RestMethod "http://127.0.0.1:$Port/health"
.\deployment\windows\Test-DocumentCsvParserDeployment.ps1 -BaseUrl $Url
```

Tunggu service siap. Gunakan klien yang diizinkan untuk tes HTTPS. Skrip hanya memeriksa sebagian halaman; lengkapi dengan tes browser berikut.

- **Tanpa login:** health langsung di loopback mengembalikan `status: ok`. Melalui HTTPS, health, halaman, status job dan download yang dilindungi meminta login (401). Gunakan sesi browser baru.
- **Dengan login:** uji dua akun terpisah. Pastikan halaman terbuka, upload dan polling berjalan, hasil Reports 1-4, ZIP Pipeline, review serta unduhan Weekly sesuai sampel UAT. Periksa output sebelum menutup sesi. Link hasil akhir bisa sekali pakai.
- **Pembatasan:** dengan login, `POST /convert/path` serta `GET /docs`, `GET /redoc` dan `GET /openapi.json` harus 404. Pastikan respons tidak memuat path internal. Saat rotasi, cek token lama ditolak dan akun lain tetap aktif.

### Jika gagal

**401:** cek username, token dan forwarding header. **403:** cek HTTPS, origin dan penerima email. **429:** tunggu Retry-After; cek IP proxy sebelum mencoba lagi. **503:** cek JSON di proses service, bukan hanya di terminal. Jangan mengunggah ulang sebelum mengecek status job.

**Rollback:** pertahankan pembatasan akses. Pulihkan konfigurasi terakhir yang aman atau rilis terautentikasi yang disetujui, lalu uji ulang. Jangan membuka versi tanpa autentikasi atau mengaktifkan kembali token yang dicabut. Jika belum ada versi aman, tetap dalam maintenance dan eskalasi ke PIC.

**Serah terima:** laporkan SHA, waktu, hasil UAT dan kendala tanpa data sensitif. Minta retest ketiga ID ke tim Security. Status closed menunggu konfirmasi mereka.
