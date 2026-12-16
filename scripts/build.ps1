# ===========================================================================
#  Đóng gói add-in Trò chơi lớp học thành dist\TroChoiLopHoc.ppam
#  Yêu cầu: Windows có PowerPoint 2010 trở lên, PowerShell 3+ (.NET 4.5).
#  Cách chạy: bấm đúp DongGoi.bat (hoặc: powershell -ExecutionPolicy Bypass -File scripts\build.ps1)
# ===========================================================================
param([string]$OutDir = "", [switch]$RibbonOnly)
$ErrorActionPreference = "Stop"
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

$root = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
if ($OutDir -eq "") { $OutDir = Join-Path $root "dist" }
$buildDir = Join-Path $root "build"
$ribbon = Join-Path $root "ribbon\customUI.xml"
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$OutDir = (Resolve-Path $OutDir).Path
$ppam = Join-Path $OutDir "TroChoiLopHoc.ppam"
if ($RibbonOnly) {
    if (-not (Test-Path $ppam)) {
        Write-Host "Không thấy $ppam. Hãy lưu tay file .ppam vào đó trước (xem hướng dẫn trong README)." -ForegroundColor Red
        exit 1
    }
} elseif (Test-Path $ppam) { Remove-Item $ppam -Force }

if (Get-Process POWERPNT -ErrorAction SilentlyContinue) {
    Write-Host "Hãy đóng tất cả cửa sổ PowerPoint rồi chạy lại." -ForegroundColor Yellow
    exit 1
}

if (-not $RibbonOnly) {
# Tạm cho phép truy cập dự án VBA để nhập module, xong sẽ trả lại như cũ
$versions = @("14.0", "15.0", "16.0") | Where-Object { Test-Path "HKCU:\Software\Microsoft\Office\$_" }
$saved = @{}
foreach ($v in $versions) {
    $key = "HKCU:\Software\Microsoft\Office\$v\PowerPoint\Security"
    if (-not (Test-Path $key)) { New-Item -Path $key -Force | Out-Null }
    $saved[$v] = (Get-ItemProperty -Path $key -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
    Set-ItemProperty -Path $key -Name AccessVBOM -Value 1 -Type DWord
}

Write-Host "Đang tạo add-in bằng PowerPoint..."
$app = $null
try {
    $app = New-Object -ComObject PowerPoint.Application
    $pres = $app.Presentations.Add(0)
    foreach ($f in Get-ChildItem $buildDir -Filter *.bas) {
        if ($f.Name -ne "CLG_Runtime.bas") {
            Write-Host "  + $($f.Name)"
            [void]$pres.VBProject.VBComponents.Import($f.FullName)
        }
    }
    # Hop Tuy chinh: UserForm trong + doan ma dung giao dien (tao o, nut bang ma)
    $frmCode = Join-Path $buildDir "CLG_SettingsForm.frmcode"
    if (Test-Path $frmCode) {
        Write-Host "  + CLG_SettingsForm (hộp Tùy chỉnh)"
        $frm = $pres.VBProject.VBComponents.Add(3)   # 3 = vbext_ct_MSForm
        $frm.Name = "CLG_SettingsForm"
        $cm = $frm.CodeModule
        if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
        $cm.AddFromString([System.IO.File]::ReadAllText($frmCode))
    }
    # CLG_Evt dung kieu MSForms.CommandButton...: can tham chieu Microsoft Forms 2.0
    $fmGuid = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}"
    $hasFm = $false
    foreach ($r in $pres.VBProject.References) { if ($r.Guid -eq $fmGuid) { $hasFm = $true } }
    if (-not $hasFm) {
        try { [void]$pres.VBProject.References.AddFromGuid($fmGuid, 2, 0); Write-Host "  + tham chiếu Microsoft Forms 2.0" }
        catch { Write-Host "  (không thêm được tham chiếu Microsoft Forms 2.0)" -ForegroundColor Yellow }
    }
    foreach ($f in Get-ChildItem $buildDir -Filter *.cls) {
        Write-Host "  + $($f.Name)"
        [void]$pres.VBProject.VBComponents.Import($f.FullName)
    }
    # Luu ban .pptm truoc de co the mo ra kiem tra neu buoc tao .ppam loi
    $pptm = Join-Path $OutDir "TroChoiLopHoc_nguon.pptm"
    if (Test-Path $pptm) { Remove-Item $pptm -Force }
    $pres.SaveAs($pptm, 25)   # 25 = ppSaveAsOpenXMLPresentationMacroEnabled
    $saved1 = $false
    try {
        $pres.SaveAs($ppam, 30)   # 30 = ppSaveAsOpenXMLAddin
        $saved1 = $true
    } catch {
        Write-Host "  Lưu .ppam lần 1 không được, thử mở lại bản .pptm rồi lưu lần 2..." -ForegroundColor Yellow
    }
    $pres.Close()
    if (-not $saved1) {
        Start-Sleep -Seconds 1
        try {
            $pres = $app.Presentations.Open($pptm, 0, 0, 0)   # ReadOnly=0, Untitled=0, WithWindow=0
            $pres.SaveAs($ppam, 30)
            $pres.Close()
        } catch {
            try { $pres.Close() } catch {}
            Write-Host ""
            Write-Host "PowerPoint không tự lưu được .ppam. Hãy lưu tay (chỉ mất 1 phút):" -ForegroundColor Red
            Write-Host "  1. Mở $pptm (bật macro nếu được hỏi)." -ForegroundColor Yellow
            Write-Host "  2. File > Save As, chọn kiểu PowerPoint Add-in (*.ppam)," -ForegroundColor Yellow
            Write-Host "     lưu vào thư mục $OutDir với tên TroChoiLopHoc.ppam." -ForegroundColor Yellow
            Write-Host "     Nếu PowerPoint báo lỗi khi lưu, chụp màn hình thông báo gửi lại." -ForegroundColor Yellow
            Write-Host "  3. Đóng PowerPoint, bấm đúp GanRibbon.bat để gắn thẻ Ribbon và chép bộ cài." -ForegroundColor Yellow
            throw
        }
    }
    Remove-Item $pptm -Force -ErrorAction SilentlyContinue
}
finally {
    if ($app -ne $null) { $app.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
    foreach ($v in $versions) {
        $key = "HKCU:\Software\Microsoft\Office\$v\PowerPoint\Security"
        if ($saved[$v] -eq $null) { Remove-ItemProperty -Path $key -Name AccessVBOM -ErrorAction SilentlyContinue }
        else { Set-ItemProperty -Path $key -Name AccessVBOM -Value $saved[$v] -Type DWord }
    }
}

}

Write-Host "Đang gắn thẻ Ribbon..."
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$utf8 = New-Object System.Text.UTF8Encoding($false)

# Doc toan bo goi do PowerPoint luu, roi ghi lai thanh goi moi (khong sua tai cho:
# PowerPoint tu choi goi bi sua bang che do Update cua ZipArchive)
$parts = New-Object System.Collections.Specialized.OrderedDictionary
$zin = [System.IO.Compression.ZipFile]::OpenRead($ppam)
try {
    foreach ($e in $zin.Entries) {
        $ms = New-Object System.IO.MemoryStream
        $st = $e.Open(); $st.CopyTo($ms); $st.Close()
        $parts[$e.FullName] = $ms.ToArray()
    }
}
finally { $zin.Dispose() }

$rels = $utf8.GetString($parts["_rels/.rels"])
if ($rels -notmatch "customUI/customUI.xml") {
    $rels = $rels -replace "</Relationships>", '<Relationship Id="rIdCLGUI" Type="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" Target="customUI/customUI.xml"/></Relationships>'
}
$parts["_rels/.rels"] = $utf8.GetBytes($rels)
$ct = $utf8.GetString($parts["[Content_Types].xml"])
if ($ct -notmatch 'Extension="xml"') {
    $ct = $ct -replace '(<Types[^>]*>)', '$1<Default Extension="xml" ContentType="application/xml"/>'
}
$parts["[Content_Types].xml"] = $utf8.GetBytes($ct)
$parts["customUI/customUI.xml"] = [System.IO.File]::ReadAllBytes($ribbon)

# Icon rieng cho cac nut Ribbon (ribbon\icons\*.png)
$iconDir = Join-Path $root "ribbon\icons"
$uiRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
foreach ($png in Get-ChildItem $iconDir -Filter *.png) {
    $id = [System.IO.Path]::GetFileNameWithoutExtension($png.Name)
    $parts["customUI/images/$($png.Name)"] = [System.IO.File]::ReadAllBytes($png.FullName)
    $uiRels += '<Relationship Id="' + $id + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="images/' + $png.Name + '"/>'
}
$uiRels += '</Relationships>'
$parts["customUI/_rels/customUI.xml.rels"] = $utf8.GetBytes($uiRels)
$ct = $utf8.GetString($parts["[Content_Types].xml"])
if ($ct -notmatch 'Extension="png"') {
    $ct = $ct -replace '(<Types[^>]*>)', '$1<Default Extension="png" ContentType="image/png"/>'
}
$parts["[Content_Types].xml"] = $utf8.GetBytes($ct)

$order = @("[Content_Types].xml", "_rels/.rels") + @($parts.Keys | Where-Object { $_ -ne "[Content_Types].xml" -and $_ -ne "_rels/.rels" })
Remove-Item $ppam -Force
$zout = [System.IO.Compression.ZipFile]::Open($ppam, [System.IO.Compression.ZipArchiveMode]::Create)
try {
    foreach ($n in $order) {
        $e = $zout.CreateEntry($n, [System.IO.Compression.CompressionLevel]::Optimal)
        $st = $e.Open()
        $bytes = [byte[]]$parts[$n]
        if ($bytes.Length -gt 0) { $st.Write($bytes, 0, $bytes.Length) }
        $st.Close()
    }
}
finally { $zout.Dispose() }

# ---- Gói phát hành cho giáo viên: dist\TroChoiLopHoc-<phiên bản>\ và file zip ----
$ver = "0"
$mm = Select-String -Path (Join-Path $buildDir "modMain.bas") -Pattern 'APP_VERSION As String = "([^"]+)"' | Select-Object -First 1
if ($mm) { $ver = $mm.Matches[0].Groups[1].Value }
$rel = Join-Path $OutDir "TroChoiLopHoc-$ver"
$tep = Join-Path $rel "tep"
if (Test-Path $rel) { Remove-Item $rel -Recurse -Force }
New-Item -ItemType Directory -Force -Path $tep | Out-Null
Copy-Item $ppam $tep -Force
Copy-Item (Join-Path $buildDir "CLG_Runtime.bas") $tep -Force
$sample = Join-Path $root "samples\MauNhapLieu.xlsx"
if (Test-Path $sample) { Copy-Item $sample $tep -Force }
foreach ($f in @("GoiY.txt", "MauTheoMon.txt")) {
    $doc = Join-Path $root "docs\$f"
    if (Test-Path $doc) { Copy-Item $doc $tep -Force }
}
$phuluc = Join-Path $root "docs\PhuLuc_GoiY_40_tro.pdf"
if (Test-Path $phuluc) { Copy-Item $phuluc (Join-Path $tep "PhuLuc_GoiY.pdf") -Force }
foreach ($f in @("caidat.ps1", "gocaidat.ps1")) { Copy-Item (Join-Path $PSScriptRoot $f) $tep -Force }
[System.IO.File]::WriteAllText((Join-Path $tep "phienban.txt"), $ver, $utf8)
foreach ($f in @("1_CaiDat.bat", "2_GoCaiDat.bat")) { Copy-Item (Join-Path $PSScriptRoot $f) $rel -Force }
foreach ($f in @("HuongDanCaiDat.pdf", "DocTruoc.txt")) {
    $doc = Join-Path $root "docs\$f"
    if (Test-Path $doc) { Copy-Item $doc $rel -Force } else { Write-Host "  (thiếu docs\$f)" -ForegroundColor Yellow }
}
$zip = Join-Path $OutDir "TroChoiLopHoc-$ver-CaiDat.zip"
if (Test-Path $zip) { Remove-Item $zip -Force }
[System.IO.Compression.ZipFile]::CreateFromDirectory($rel, $zip, [System.IO.Compression.CompressionLevel]::Optimal, $true)
$sums = Join-Path $OutDir "SHA256SUMS.txt"
$h = (Get-FileHash $zip -Algorithm SHA256).Hash.ToLower()
[System.IO.File]::WriteAllText($sums, "$h  TroChoiLopHoc-$ver-CaiDat.zip`r`n", $utf8)

Write-Host ""
Write-Host "Xong: $ppam" -ForegroundColor Green
Write-Host "Gói cho giáo viên: $zip" -ForegroundColor Green
Write-Host "Mã SHA-256: $h  (đã ghi vào SHA256SUMS.txt)"
Write-Host ""
Write-Host "Trước khi phát hành: mở thư mục $rel, bấm đúp 1_CaiDat.bat để cài thử,"
Write-Host "mở PowerPoint kiểm tra thẻ Trò chơi lớp học, Alt+F11 > Debug > Compile không lỗi."
Write-Host "Sau đó tải $zip và SHA256SUMS.txt lên GitHub Releases (mã nguồn GitHub tự đính kèm)."
