# ===========================================================================
#  Gỡ add-in Trò chơi lớp học (chạy bằng 2_GoCaiDat.bat hoặc GoCaiDat.bat)
# ===========================================================================
$ErrorActionPreference = "SilentlyContinue"
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
$name = "TroChoiLopHoc"
$docs = [Environment]::GetFolderPath("MyDocuments")
if (-not $docs) { $docs = Join-Path $env:USERPROFILE "Documents" }
$userDir = Join-Path $docs $name
$lessonDir = Join-Path $docs "Bài giảng có trò chơi"
function AskYes([string]$q) {
    $a = Read-Host "  $q (gõ C = có, K = không, rồi Enter)"
    return ($a -match '^\s*[cCyY]')
}

Write-Host ""
Write-Host "  === GỠ ADD-IN TRÒ CHƠI LỚP HỌC ===" -ForegroundColor Cyan
while (Get-Process POWERPNT -ErrorAction SilentlyContinue) {
    Write-Host "  Hãy lưu bài và đóng PowerPoint, rồi nhấn Enter." -ForegroundColor Yellow
    [void](Read-Host)
}
foreach ($v in @("14.0", "15.0", "16.0")) {
    $base = "HKCU:\Software\Microsoft\Office\$v\PowerPoint"
    Remove-Item "$base\AddIns\$name" -Recurse -Force
    Remove-Item "$base\Security\Trusted Locations\$name" -Recurse -Force
    Remove-Item "$base\Security\Trusted Locations\${name}_BaiGiang" -Recurse -Force
}
Write-Host "  [ĐÃ GỠ] Đăng ký add-in và hai vị trí tin cậy." -ForegroundColor Green

if (AskYes "Tắt quyền chèn macro vào bài giảng (AccessVBOM)? Nên chọn C nếu không còn dùng macro") {
    foreach ($v in @("14.0", "15.0", "16.0")) {
        $sec = "HKCU:\Software\Microsoft\Office\$v\PowerPoint\Security"
        if (Test-Path $sec) { Set-ItemProperty -Path $sec -Name AccessVBOM -Value 0 -Type DWord }
    }
    Write-Host "  [ĐÃ TẮT] Quyền chèn macro." -ForegroundColor Green
}

Remove-Item (Join-Path $env:APPDATA "Microsoft\AddIns\$name") -Recurse -Force
Write-Host "  [ĐÃ XÓA] Tệp add-in trong AppData." -ForegroundColor Green

if (Test-Path $userDir) {
    Write-Host "  Thư mục $userDir chứa thư viện trò chơi (.tcl) và mặc định của bạn."
    if (AskYes "Xóa luôn thư mục này? (mất thư viện đã lưu)") {
        Remove-Item $userDir -Recurse -Force
        Write-Host "  [ĐÃ XÓA] $userDir" -ForegroundColor Green
    } else {
        Write-Host "  Giữ nguyên $userDir"
    }
}
Write-Host "  Thư mục bài giảng '$lessonDir' được giữ nguyên (chỉ bỏ chế độ tin cậy)."
Write-Host ""
Write-Host "  Đã gỡ xong add-in Trò chơi lớp học." -ForegroundColor Green
