# Dùng bởi kiem_tra_tron.py: trộn bằng HnaVB.Core.dll của add-in. Mỗi dòng của tệp việc là {"mau", "du_lieu", "tuy_chon", "ra": thư mục};
# ghi xem.json, từng văn bản, _gop.docx vào {"ra"}, hoặc loi.txt nếu mẫu / dữ liệu không dùng được.
param($Dll, $Viec)
$ErrorActionPreference = 'Stop'
$asm = [Reflection.Assembly]::LoadFrom($Dll)
$loai = $asm.GetType('HnaVB.Core.Merge.TronVanBan'); $json = $asm.GetType('OcrTiengViet.Json')
foreach ($dong in [IO.File]::ReadAllLines($Viec)) {
    $v = $json::Parse($dong); $o = $v['tuy_chon']; $ra = $v['ra']
    [void][IO.Directory]::CreateDirectory($ra)
    try {
        $t = [Activator]::CreateInstance($loai, [object[]]@($loai::DocTep($v['mau']), $loai::DocTep($v['du_lieu']), $v['du_lieu']))
        [IO.File]::WriteAllText("$ra\xem.json", $json::Serialize($t.Xem($o)))
        foreach ($kv in $t.TungTep($o)) { [IO.File]::WriteAllBytes("$ra\$($kv.Key).docx", $kv.Value) }
        [IO.File]::WriteAllBytes("$ra\_gop.docx", $t.MotTep($o, $null))
    } catch {
        $e = $_.Exception
        while ($e -and $e.GetType().Name -ne 'LoiTron') { $e = $e.InnerException }
        if (!$e) { throw }
        [IO.File]::WriteAllText("$ra\loi.txt", $e.Message)
    }
}
