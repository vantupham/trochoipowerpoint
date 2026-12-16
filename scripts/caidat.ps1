# ===========================================================================
#  Cài đặt / cập nhật add-in Trò chơi lớp học (bản phát hành)
#  Chạy bằng 1_CaiDat.bat. Không cần quyền quản trị: mọi thay đổi chỉ trong
#  tài khoản Windows đang dùng (thư mục AppData và nhánh HKCU của registry).
# ===========================================================================
$ErrorActionPreference = "Stop"
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

$name = "TroChoiLopHoc"
$here = $PSScriptRoot
$pkg = Split-Path $here -Parent
$docs = [Environment]::GetFolderPath("MyDocuments")
if (-not $docs) { $docs = Join-Path $env:USERPROFILE "Documents" }
$userDir = Join-Path $docs $name
New-Item -ItemType Directory -Force -Path $userDir | Out-Null
$log = Join-Path $userDir "caidat_log.txt"
$lessonDir = Join-Path $docs "Bài giảng có trò chơi"
$dest = Join-Path $env:APPDATA "Microsoft\AddIns\$name"
$ver = "?"
$verFile = Join-Path $here "phienban.txt"
if (Test-Path $verFile) { $ver = (Get-Content $verFile -Encoding UTF8 | Select-Object -First 1).Trim() }

function Log([string]$m) {
    try { Add-Content -Path $log -Value ("{0:yyyy-MM-dd HH:mm:ss}  {1}" -f (Get-Date), $m) -Encoding UTF8 } catch {}
}
function Ok([string]$m) { Write-Host "  [ĐẠT] $m" -ForegroundColor Green; Log "DAT      $m" }
function Warn([string]$m) { Write-Host "  [CẢNH BÁO] $m" -ForegroundColor Yellow; Log "CANHBAO  $m" }
function Info([string]$m) { Write-Host "         $m"; Log "         $m" }
function Fail([string]$m) {
    Write-Host ""
    Write-Host "  [LỖI] $m" -ForegroundColor Red
    Log "LOI      $m"
    Write-Host ""
    Write-Host "  Cài đặt chưa xong. Nhật ký: $log" -ForegroundColor Red
    Write-Host "  Cần hỗ trợ: gửi ảnh chụp màn hình này và tệp nhật ký cho tác giả."
    exit 1
}
function AskYes([string]$q) {
    $a = Read-Host "  $q (gõ C = có, K = không, rồi Enter)"
    return ($a -match '^\s*[cCyY]')
}
function RegGet($path, $nm) {
    try { return (Get-ItemProperty -Path $path -Name $nm -ErrorAction Stop).$nm } catch { return $null }
}

Log "===== Bắt đầu cài đặt phiên bản $ver từ $pkg ====="
Write-Host ""
Write-Host "  ============================================================" -ForegroundColor Cyan
Write-Host "   CÀI ĐẶT ADD-IN TRÒ CHƠI LỚP HỌC  ·  phiên bản $ver" -ForegroundColor Cyan
Write-Host "   Miễn phí cho giáo viên · Tác giả: Phạm Văn Tú" -ForegroundColor Cyan
Write-Host "  ============================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "  Trình cài sẽ: chép add-in vào AppData, đặt thư mục tin cậy cho PowerPoint,"
Write-Host "  đăng ký add-in tự mở cùng PowerPoint. Không cần quyền quản trị."
Write-Host "  Chỉ cài gói tải từ trang chính thức: github.com/vantupham/trochoipowerpoint"
Write-Host ""

# 1. Gỡ dấu "tải từ Internet" cho cả gói (nếu không, PowerPoint chặn macro)
try {
    Get-ChildItem -LiteralPath $pkg -Recurse -File | Unblock-File
    Ok "Đã gỡ dấu tải từ Internet cho các tệp trong gói."
} catch {
    Warn "Không gỡ được dấu tải từ Internet (PowerShell cũ). Thư mục cài vẫn được đặt là vị trí tin cậy."
}

# 2. Đủ tệp chưa (thường do bấm thẳng trong file zip, chưa giải nén)
$need = @("$name.ppam", "CLG_Runtime.bas", "gocaidat.ps1")
$miss = @($need | Where-Object { -not (Test-Path (Join-Path $here $_)) })
if ($miss.Count -gt 0) {
    Fail ("Thiếu tệp: " + ($miss -join ", ") + ". Hãy giải nén file zip trước (chuột phải file zip > Extract All > Extract), rồi bấm đúp 1_CaiDat.bat trong thư mục vừa giải nén.")
}
if ($pkg -match '\\AppData\\Local\\Temp\\') {
    Warn "Gói đang chạy từ thư mục tạm (có thể bạn mở thẳng trong file zip). Vẫn cài được, nhưng lần sau hãy giải nén trước."
}
Ok "Gói cài đặt đủ tệp."

# 3. PowerPoint
$pptExe = RegGet "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\powerpnt.exe" "(default)"
if (-not $pptExe) { $pptExe = RegGet "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\powerpnt.exe" "(default)" }
$versions = @(@("14.0", "15.0", "16.0") | Where-Object { Test-Path "HKCU:\Software\Microsoft\Office\$_" })
if (-not $pptExe -and $versions.Count -eq 0) {
    Fail "Không tìm thấy PowerPoint trên máy. Add-in cần Microsoft PowerPoint 2010 trở lên cho Windows (không chạy trên WPS, Mac hay PowerPoint Online)."
}
if ($versions.Count -eq 0) { $versions = @("16.0") }
$plat = RegGet "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration" "Platform"
if ($pptExe) { Info "PowerPoint: $pptExe" }
Info ("Office (khóa registry): " + ($versions -join ", ") + $(if ($plat) { "  ·  bản $plat" } else { "" }))
if ($versions -contains "14.0" -and $versions.Count -eq 1) {
    Warn "Office 2010 đã hết hỗ trợ từ Microsoft. Add-in vẫn chạy, nhưng nên dùng Office 2016 trở lên."
}
Ok "Đã tìm thấy PowerPoint."

# 4. Đóng PowerPoint
while (Get-Process POWERPNT -ErrorAction SilentlyContinue) {
    Write-Host "  PowerPoint đang mở. Hãy LƯU BÀI và ĐÓNG PowerPoint, rồi nhấn Enter để tiếp tục." -ForegroundColor Yellow
    [void](Read-Host)
}
Ok "PowerPoint đã đóng."

# 5. Chính sách của quản trị viên (máy trường, máy cơ quan)
$blocked = $false
foreach ($v in $versions) {
    foreach ($hive in @("HKCU", "HKLM")) {
        $p = "${hive}:\Software\Policies\Microsoft\Office\$v"
        if ((RegGet "$p\PowerPoint\Security" "VBAWarnings") -eq 4) { $blocked = $true; Warn "Quản trị viên đã TẮT mọi macro trong PowerPoint ($hive, $v)." }
        if ((RegGet "$p\Common\Security" "VBAOff") -eq 1) { $blocked = $true; Warn "Quản trị viên đã tắt VBA cho Office ($hive, $v)." }
        if ((RegGet "$p\PowerPoint\Security\Trusted Locations" "AllLocationsDisabled") -eq 1) { $blocked = $true; Warn "Quản trị viên đã cấm vị trí tin cậy ($hive, $v)." }
    }
}
if ($blocked) {
    Warn "Máy này do quản trị viên quản lý. Thẻ Trò chơi lớp học có thể không hiện hoặc chỉ dùng được trò không macro."
    Warn "Hãy nhờ bộ phận tin học của trường cho phép, hoặc cài trên máy cá nhân."
    if (-not (AskYes "Vẫn tiếp tục cài?")) { Fail "Đã dừng theo lựa chọn của bạn." }
} else {
    Ok "Không thấy chính sách chặn macro."
}

# 6. Chép tệp (cài đè khi cập nhật; thư viện, mặc định của bạn ở Documents\TroChoiLopHoc giữ nguyên)
$oldVer = $null
$oldVerFile = Join-Path $dest "phienban.txt"
if (Test-Path $oldVerFile) { $oldVer = (Get-Content $oldVerFile -Encoding UTF8 | Select-Object -First 1).Trim() }
try {
    New-Item -ItemType Directory -Force -Path $dest | Out-Null
    foreach ($f in Get-ChildItem -LiteralPath $here -File) {
        if ($f.Name -ne "caidat.ps1") { Copy-Item -LiteralPath $f.FullName -Destination $dest -Force }
    }
    $bat = "@echo off`r`nchcp 65001 >nul`r`npowershell -NoProfile -ExecutionPolicy Bypass -File `"%~dp0gocaidat.ps1`"`r`npause`r`n"
    [System.IO.File]::WriteAllText((Join-Path $dest "GoCaiDat.bat"), $bat, (New-Object System.Text.ASCIIEncoding))
    try { Get-ChildItem -LiteralPath $dest -File | Unblock-File } catch {}
} catch {
    Fail ("Không chép được tệp vào $dest. " + $_.Exception.Message)
}
if ($oldVer) { Ok "Đã cập nhật từ phiên bản $oldVer lên $ver (thư viện và mặc định của bạn được giữ)." }
else { Ok "Đã chép add-in vào $dest" }

# 7. Vị trí tin cậy và đăng ký add-in tự mở
$ppamDest = Join-Path $dest "$name.ppam"
New-Item -ItemType Directory -Force -Path $lessonDir | Out-Null
foreach ($v in $versions) {
    $base = "HKCU:\Software\Microsoft\Office\$v\PowerPoint"
    $tl = "$base\Security\Trusted Locations\$name"
    New-Item -Path $tl -Force | Out-Null
    Set-ItemProperty -Path $tl -Name Path -Value ($dest + "\")
    Set-ItemProperty -Path $tl -Name AllowSubfolders -Value 1 -Type DWord
    Set-ItemProperty -Path $tl -Name Description -Value "Tro choi lop hoc - add-in"
    $tl2 = "$base\Security\Trusted Locations\${name}_BaiGiang"
    New-Item -Path $tl2 -Force | Out-Null
    Set-ItemProperty -Path $tl2 -Name Path -Value ($lessonDir + "\")
    Set-ItemProperty -Path $tl2 -Name AllowSubfolders -Value 1 -Type DWord
    Set-ItemProperty -Path $tl2 -Name Description -Value "Tro choi lop hoc - bai giang"
    $ak = "$base\AddIns\$name"
    New-Item -Path $ak -Force | Out-Null
    Set-ItemProperty -Path $ak -Name Path -Value $ppamDest
    Set-ItemProperty -Path $ak -Name AutoLoad -Value 1 -Type DWord
}
Ok "Đã đặt vị trí tin cậy và đăng ký add-in tự mở cùng PowerPoint."
Ok "Thư mục lưu bài có trò chơi (macro chạy ngay): $lessonDir"

# 8. Quyền truy cập dự án VBA (AccessVBOM)
$vbomOn = $false
foreach ($v in $versions) { if ((RegGet "HKCU:\Software\Microsoft\Office\$v\PowerPoint\Security" "AccessVBOM") -eq 1) { $vbomOn = $true } }
Write-Host ""
Write-Host "  ---- Quyền chèn macro vào bài giảng ------------------------------" -ForegroundColor Cyan
Write-Host "  15 trên 47 trò (Vòng quay, Bốc thăm, Bảng điểm, Kéo co, Cờ ôn tập, Thoát hiểm,"
Write-Host "  Tìm từ, Công cụ lớp học, các trò kéo thả...) và cách chơi Kéo thả cần add-in"
Write-Host "  chèn mã macro vào bài giảng. Việc này cần bật 'Trust access to the VBA project"
Write-Host "  object model' (AccessVBOM) cho PowerPoint."
Write-Host "  LƯU Ý: khi bật, macro bất kỳ đang chạy trong PowerPoint đều sửa được mã VBA của"
Write-Host "  tệp khác. Chỉ nên bật trên máy cá nhân và không mở tệp .pptm lạ."
Write-Host "  Không bật thì vẫn dùng được 32 trò ở cách chơi Bấm. Chạy lại 1_CaiDat.bat để đổi ý."
Write-Host "  Tắt tay: PowerPoint > File > Options > Trust Center > Trust Center Settings > Macro Settings."
if ($vbomOn) { $want = AskYes "Hiện ĐANG BẬT. Giữ nguyên bật?" } else { $want = AskYes "Bật quyền này?" }
foreach ($v in $versions) {
    $sec = "HKCU:\Software\Microsoft\Office\$v\PowerPoint\Security"
    if (-not (Test-Path $sec)) { New-Item -Path $sec -Force | Out-Null }
    Set-ItemProperty -Path $sec -Name AccessVBOM -Value ([int]$want) -Type DWord
}
if ($want) { Ok "Đã bật quyền chèn macro: dùng được đủ 47 trò." } else { Warn "Không bật quyền chèn macro: dùng được 32 trò không macro." }

# 9. Tự kiểm tra
Write-Host ""
$bad = @()
if (-not (Test-Path $ppamDest)) { $bad += "thiếu $ppamDest" }
if (-not (Test-Path (Join-Path $dest "CLG_Runtime.bas"))) { $bad += "thiếu CLG_Runtime.bas" }
foreach ($v in $versions) {
    if ((RegGet "HKCU:\Software\Microsoft\Office\$v\PowerPoint\AddIns\$name" "Path") -ne $ppamDest) { $bad += "chưa đăng ký add-in ($v)" }
    if (-not (RegGet "HKCU:\Software\Microsoft\Office\$v\PowerPoint\Security\Trusted Locations\$name" "Path")) { $bad += "chưa có vị trí tin cậy ($v)" }
}
if ($bad.Count -gt 0) { Fail ("Tự kiểm tra không đạt: " + ($bad -join "; ")) }
Ok "Tự kiểm tra đạt."
Log "===== Cài xong phiên bản $ver ====="

Write-Host ""
Write-Host "  ============================================================" -ForegroundColor Green
Write-Host "   CÀI ĐẶT XONG  ·  phiên bản $ver" -ForegroundColor Green
Write-Host "   Mở PowerPoint, trên thanh Ribbon có thẻ 'Trò chơi lớp học'." -ForegroundColor Green
Write-Host "   Lưu bài có trò chơi macro (.pptm) vào: $lessonDir" -ForegroundColor Green
Write-Host "   Gỡ cài đặt: bấm đúp 2_GoCaiDat.bat (hoặc GoCaiDat.bat trong $dest)" -ForegroundColor Green
Write-Host "  ============================================================" -ForegroundColor Green
Write-Host ""
if (AskYes "Mở PowerPoint ngay?") {
    try { if ($pptExe) { Start-Process $pptExe } else { Start-Process "powerpnt.exe" } } catch { Warn "Không tự mở được PowerPoint, hãy mở bằng tay." }
}
