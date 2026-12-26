# 101: đẩy ghi chú cuối (RELEASE_NOTES, TECHNICAL_UPDATE_NOTES) lên repo + cập nhật nội dung Release
$V = Split-Path -Parent $PSScriptRoot
& "$V\publish\publish_v018.ps1"
