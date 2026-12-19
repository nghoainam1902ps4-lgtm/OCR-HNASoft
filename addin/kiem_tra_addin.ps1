# Dùng bởi kiem_tra_dong_bo.py: gọi KieuBridge.SelfCheck trong HnaVB.Core.dll với các quy chuẩn ở -KieuJson, ghi kết quả ra -Ra.
param($Dll, $KieuJson, $Ra)
$ErrorActionPreference = 'Stop'
$utf8 = New-Object Text.UTF8Encoding $false
$check = [Reflection.Assembly]::LoadFrom($Dll).GetType('HnaVB.Core.Serialization.KieuBridge').GetMethod('SelfCheck')
[IO.File]::WriteAllText($Ra, $check.Invoke($null, [object[]]@([IO.File]::ReadAllText($KieuJson, $utf8))), $utf8)
