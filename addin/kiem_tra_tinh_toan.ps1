# Kiểm thử phần tính của nút «Tính Toán» (HnaVB.Core.Calculation), không cần Word. Dùng bởi kiem_tra_dong_bo.py; thoát mã 1 nếu có lỗi.
param($Dll)
$ErrorActionPreference = 'Stop'; [Console]::OutputEncoding = New-Object Text.UTF8Encoding $false
[void][Reflection.Assembly]::LoadFrom($Dll)
$sai = 0; $so = 0
function Dung([string]$ten, $co, $can) { $script:so++; if ("$co" -cne "$can") { $script:sai++; "SAI $ten : ra «$co», cần «$can»" } }

# ---------------------------------------------------------------- biểu thức: [phép tính, kết quả (kiểu Việt Nam) hoặc «!» + một phần lời báo]
$E = [HnaVB.Core.Calculation.Expression]; $N = [HnaVB.Core.Calculation.VnNumber]
$tinh = @(
    @('17.350.000 x 8,5%', '1.474.750'), @('(1.200.000 + 350.000) / 2', '775.000'), @('2.000.000 + 10%', '2.200.000'), @('2.000.000 - 10%', '1.800.000'),
    @('10% + 5%', '0,15'), @('2 + 3 x 4', '14'), @('(2 + 3) x 4', '20'), @('100 : 4 : 5', '5'), @('100 − 30 – 20 - 10', '40'), @('-5 + 8', '3'), @('2 x -3', '-6'),
    @('1.500', '1.500'), @('1.234,56 + 0,44', '1.235'), @('0,1 + 0,2', '0,3'), @('1.5 x 2', '3'), @('0.500 x 2', '1'), @('1,234,567 x 2', '2.469.134'), @('1,234.50 x 2', '2.469'),
    @('1,234,567 + 1,234', '1.235.801'), @('1.000.000 + 1,234', '1.000.001,234'), @('1 200 000 + 300 000', '1.500.000'), @('1,5 triệu x 3', '4.500.000'), @('2 tỷ + 350 triệu', '2.350.000.000'),
    @('17.350.000 đồng x 2', '34.700.000'), @('3.500.000đ + 500.000 VNĐ', '4.000.000'), @('50 × 85.000 =', '4.250.000'), @('50 x 85.000 = 4.000.000', '4.250.000'), @('100 + 200.', '300'),
    @('12X5', '60'), @('12 * 5', '60'), @('100.000.000 x 7,2% : 12', '600.000'), @('999.999.999.999.999 + 1', '1.000.000.000.000.000'), @('1 : 3 x 3', '1'), @('5‰ x 1.000.000', '5.000'),
    @('', '!Chưa có'), @('5 : 0', '!chia được cho 0'), @('5 +', '!thiếu số'), @('(5 + 3', '!đóng ngoặc'), @('5 + 3)', '!Thừa dấu'), @('5 3', '!Thiếu dấu'), @('12/5/2026', '!ngày tháng'),
    @('5 người x 200.000', '!«người»'), @('4.5OO.000 x 2', '!«4.5OO.000»'), @('1.50.000 x 2', '!Không đọc được'), @('1.234.567 + 1,234,567', '!cùng một kiểu'), @('x 5', '!«x»'), @('* 5', '!Thiếu số'), @('3 $ 4', '!«$»'),
    @('99.999.999.999.999.999 x 99.999.999.999.999.999', '!quá lớn'))
foreach ($t in $tinh) { $r = $E::Evaluate($t[0], $false); $v = if ($r.Error) { '!' + $r.Error } else { $N::Format($N::Round($r.Value, $null)) }
    if ($t[1][0] -eq '!') { Dung $t[0] ($r.Error -and $r.Error.Contains($t[1].Substring(1))) $true; if (-not $r.Error) { "    ra $v" } } else { Dung $t[0] $v $t[1] } }
$r = $E::Evaluate('1,234 x 5', $false); Dung 'mập mờ 1' "$($r.IsUnclear) $($r.UnclearText) $($N::Format($r.Value)) $($N::Format($r.UnclearSecond))" 'True 1,234 6,17 1.234'
Dung 'mập mờ 2' ($N::Format($E::Evaluate('1,234 x 5', $true).Value)) '6.170'; Dung 'không mập mờ' $E::Evaluate('0,125 x 8', $false).IsUnclear $false
Dung 'đọc lại' $E::Evaluate('2.000.000+10%', $false).Reading '2.000.000 + 10% của 2.000.000'; Dung 'đọc lại 2' $E::Evaluate('(1,5 triệu+500.000):2', $false).Reading '(1.500.000 + 500.000) ÷ 2'
foreach ($t in @('1.300 + 350,5', 2), @('17.350.001 x 8,5%', 0), @('1,5 x 2,25', 2), @('2.000 + 3.000', 0), @('0,12345 + 1.000', '')) { Dung "tròn tự động $($t[0])" $E::Evaluate($t[0], $false).AutoPlaces $t[1] }
$r = $E::Evaluate('50 x 85.000 = 4.000.000', $false); Dung 'đã ghi' "$($r.HasEquals) $($r.Written) $($r.Length)" 'True 4.000.000 13'; Dung 'dấu chấm cuối' $E::Evaluate('100 + 200.', $false).Length 9
foreach ($t in @(1474750.5, 0, '1.474.751'), @(1474499, -3, '1.474.000'), @(1474500, -3, '1.475.000'), @(6.175, 2, '6,18'), @(-2.5, 0, '-3'), @(0, 0, '0')) { Dung "tròn $($t[0])" ($N::Format($N::Round([decimal]$t[0], $t[1]))) $t[2] }

# ---------------------------------------------------------------- bảng: mỗi dòng một chuỗi ô cách nhau «|»; «<» = gộp vào ô bên trái
function Bang([string[]]$dong) { $o = New-Object 'Collections.Generic.List[HnaVB.Core.Calculation.CalcCell]'; $r = 0
    foreach ($d in $dong) { $r++; $k = 0; $w = 0; $truoc = $null; foreach ($x in $d.Split('|')) { if ($x -eq '<') { $truoc.Span++ } else { $w++; $truoc = New-Object HnaVB.Core.Calculation.CalcCell; $truoc.Row = $r; $truoc.WordColumn = $w; $truoc.Column = $k; $truoc.Text = $x; $o.Add($truoc) }; $k++ } }
    New-Object HnaVB.Core.Calculation.TableCalc (, $o) }
function Ghi($p) { if ($p.Errors.Count) { '!' + ($p.Errors -join ' / ') } else { ($p.Writes | ForEach-Object { "$($_.Cell.Row).$($_.Cell.WordColumn)=$($_.Result)" + $(if ($_.Conflict) { '?' } elseif ($_.AlreadyRight) { '.' }) }) -join ' ' } }
$hang = 'STT|Tên hàng|Số lượng|Đơn giá|Thành tiền', '1|Máy in laser|2|3.500.000|', '2|Giấy A4|50|85.000|', '3|Mực in|10|450.000|', '4|Bàn phím|5|320.000|', '|Tổng cộng|<|<|'
$b = Bang $hang
Dung 'tiêu đề' "$($b.HeaderRows) $($b.Headers -join ',')" '1 STT,Tên hàng,Số lượng,Đơn giá,Thành tiền'; Dung 'cột số' ($b.NumberColumns() -join ',') '2,3'; Dung 'cột đích' ($b.TargetColumns() -join ',') '2,3,4'
Dung 'đoán nhân' ($b.GuessProduct() -join ',') '4,2,3'; Dung 'dòng tổng' $b.LastTotalRow() 6
Dung 'nhân + tổng' (Ghi $b.Multiply(4, 2, 3, $true, $null, $true)) '2.5=7.000.000 3.5=4.250.000 4.5=4.500.000 5.5=1.600.000 6.3=17.350.000'
$b = Bang 'STT|Tên|SL|Đơn giá|Thành tiền', '1|A|2|3.500.000|7.000.000', '2|B|50|85.000|4.200.000', '3|C|10|450.000|4.500.000 đ', 'Cộng|<|<|<|15.700.000'
Dung 'soát lại' (Ghi $b.Multiply(4, 2, 3, $true, $null, $true)) '2.5=7.000.000. 3.5=4.250.000? 4.5=4.500.000. 5.2=15.700.000.'
Dung 'soát lại, ghi đè' (Ghi $b.Multiply(4, 2, 3, $true, $null, $true, [Func[HnaVB.Core.Calculation.CalcWrite, bool]] { $true })) '2.5=7.000.000. 3.5=4.250.000? 4.5=4.500.000. 5.2=15.750.000?'
Dung 'bỏ một ô' (Ghi (Bang 'Tên|SL|Giá|Tiền', 'A|2|10|', 'B|3|10|').Multiply(3, 1, 2, $true, $null, $true, [Func[HnaVB.Core.Calculation.CalcWrite, bool]] { param($w) $w.Cell.Row -eq 2 })) '2.4=20 3.4=30 4.0=20'
Dung 'cộng theo số đang ghi' (Ghi $b.SumColumn(4, 5, $null, $true)) '5.2=15.700.000.'
$b = Bang 'STT|Tên|Số tiền', '1|A|7.000.000', '2|B|4.5OO.000', '3|C|-', 'Tổng số|<|'; Dung 'ô đọc không ra' (Ghi $b.SumColumn(2, 5, $null, $true)) '!Dòng 2, cột «Số tiền» không đọc được: «4.5OO.000».'
$b = Bang 'STT|Tên|Số tiền', '1|A|7.000.000', '2|B|Không có', '3|C|(500.000)'; $p = $b.SumColumn(2, $null, $null, $true); Dung 'thêm dòng, số âm' "$(Ghi $p) $($p.Total.NewRow) $($p.Notes.Count)" '5.0=6.500.000 True 1'
$b = Bang 'STT|Nội dung|Số tiền', '1|A|100.000', '2|B|200.000', 'Cộng nhóm 1|<|', '3|C|300.000', '4|Tổng công ty D|400.000', 'Cộng nhóm 2|<|', 'Tổng cộng|<|'
Dung 'cộng con 1' (Ghi $b.SumColumn(2, 4, $null, $true)) '4.2=300.000'; Dung 'cộng con 2' (Ghi $b.SumColumn(2, 7, $null, $true)) '7.2=700.000'; Dung 'tổng cuối' (Ghi $b.SumColumn(2, 8, $null, $true)) '8.2=1.000.000'
$b = Bang 'Chỉ tiêu|2025|2026|Tổng', 'Huy động|1.200|1.350|', 'Dư nợ|800,5|900|'; Dung 'tiêu đề năm' $b.HeaderRows 1; Dung 'cộng hàng' (Ghi $b.SumRows(3, [int[]](1, 2), $false, $null, $true)) '2.4=2.550 3.4=1.700,5'
Dung 'cộng hàng 2 số lẻ' (Ghi $b.SumRows(3, [int[]](1, 2), $false, 2, $false)) '2.4=2.550 3.4=1.700,5'
$b = Bang 'STT|Tên|SL|Giá|Tiền', 'A|B|1|2|3=1x2', '1|X|2|5.000|10.000', '2|Y|3|7.000|21.000'; Dung 'dòng đánh số cột' "$($b.HeaderRows) $($b.GuessProduct() -join ',')" '2 4,2,3'
$b = Bang 'Tên|Số', 'A|1,234', 'B|5,678'; Dung 'bảng mập mờ' "$($b.Unclear.Text) $(Ghi $b.SumColumn(1, $null, $null, $true))" '1,234 4.0=6,912'; $b.CommaIsThousand = $true; Dung 'bảng hiểu cách hai' (Ghi $b.SumColumn(1, $null, $null, $true)) '4.0=6.912'
$b = Bang 'Tên|Số', 'A|1,234', 'B|5,678,000'; Dung 'bảng kiểu Mỹ' "$($b.Unclear) $(Ghi $b.SumColumn(1, $null, $null, $true))" ' 4.0=5.679.234'
$b = Bang 'Khoản|Gốc|Lãi suất|Tiền lãi', 'A|100.000.000|7,5%|', 'B|50.000.000|8%|'; Dung 'phần trăm' (Ghi $b.Multiply(3, 1, 2, $false, $null, $true)) '2.4=7.500.000 3.4=4.000.000'
$b = Bang 'STT|Nội dung|Tiền', 'I|Nhóm|300', '1|A|100', '2|B|200'; Dung 'nhắc dòng nhóm' ($b.SumColumn(2, $null, $null, $true).Notes[0] -match 'hai lần') $true
$b = Bang 'STT|Chỉ tiêu|Kế hoạch|Thực hiện|Tỷ lệ', '1|A|200|190|', '2|B|0|5|', '3|C|1.500|1.725|', 'Cộng|<|1.700|1.920|'
Dung 'ô: số cùng hàng' ($b.NumbersInRow(2, 4) -join ',') '2,3'; Dung 'ô: phần trăm' (Ghi $b.TwoColumns(4, 3, '%', 2, $null, $true, 2)) '2.5=95%'; Dung 'ô: phần trăm dòng tổng' (Ghi $b.TwoColumns(4, 3, '%', 2, $null, $true, 5)) '5.4=112,94%'
Dung 'ô: chia 0' (Ghi $b.TwoColumns(4, 3, '/', 2, $null, $true, 3)) '!Dòng 2: cột «Kế hoạch» bằng 0, không chia được.'; $p = $b.TwoColumns(4, 3, '%', 2, $null, $true, $null); Dung 'mọi dòng, bỏ dòng chia 0' "$(Ghi $p) $($p.Notes.Count)" '2.5=95% 4.5=115% 1'
Dung 'ô: trừ' (Ghi $b.TwoColumns(4, 3, '-', 2, $null, $true, 4)) '4.5=225'; Dung 'ô: cộng trái' (Ghi $b.SumRows(4, [int[]](2, 3), $false, $null, $true, $null, 2)) '2.5=390'; Dung 'ô: cộng trên' (Ghi $b.SumColumn(2, 5, $null, $true)) '5.2=1.700.'
Dung 'ô: trung bình' (Ghi $b.StatAbove(5, 3, 'tb', $null, $true)) '5.3=640?'; Dung 'ô: lớn nhất' (Ghi $b.StatAbove(5, 3, 'max', $null, $true)) '5.3=1.725?'; Dung 'ô: đếm' (Ghi $b.StatAbove(4, 2, 'dem', $null, $true)) '4.3=2?'; Dung 'ô: không có số trên' (Ghi $b.StatAbove(2, 2, 'min', $null, $true)) '!Phía trên ô này không có số nào.'
Dung 'ô: tự gõ' (Ghi $b.Typed(2, 4, $E::Evaluate('190 - 200 x 50%', $false), $null, $true)) '2.5=90'; Dung 'ô: nhận được' "$($b.CanFill(2, 4)) $($b.CanFill(1, 4)) $($b.CanFill(2, 1))" 'True False False'
$b = Bang 'STT|Chỉ tiêu|Số tiền|Tỷ trọng|Tỷ lệ (%)|Tăng giảm', '1|A|200.000|||', '2|B|300.000|||', '3|C|500.000|||', 'Tổng cộng|<||||'
Dung 'tỷ trọng: chưa có tổng' (Ghi $b.Share(3, 2, $null, $true, 2)) '2.4=20%'; Dung 'tỷ trọng: mọi dòng' (Ghi $b.Share(3, 2, $null, $true, $null)) '2.4=20% 3.4=30% 4.4=50% 5.3=100%'; Dung 'tỷ trọng: cột (%)' (Ghi $b.Share(4, 2, $null, $true, 3)) '3.5=30'
$b = Bang 'STT|Chỉ tiêu|Số tiền|Tỷ trọng', '1|A|200.000|20%', '2|B|300.000|31%', '3|C|500.000|50%', 'Tổng cộng|<|1.000.000|'; Dung 'tỷ trọng: soát' (Ghi $b.Share(3, 2, $null, $true, $null)) '2.4=20%. 3.4=30%? 4.4=50%. 5.3=100%'; Dung 'cộng cột phần trăm' (Ghi $b.SumColumn(3, 5, $null, $true)) '5.3=101%'
$b = Bang 'STT|Chỉ tiêu|Số tiền|Tỷ trọng', '1|A|200.000|', '2|B|200.000|', 'Tổng cộng|<|1.000.000|'; $p = $b.Share(3, 2, $null, $true, 2); Dung 'tỷ trọng: dòng tổng ghi khác' "$(Ghi $p) $($p.Notes.Count)" '2.4=20% 1'
$b = Bang 'STT|Chỉ tiêu|Năm 2025|Năm 2026|Tăng giảm|Ghi chú (%)', '1|A|200.000|230.000||', '2|B|400.000|380.000||', '3|C|0|5||'; Dung 'tăng giảm' (Ghi $b.TwoColumns(4, 3, 't', 2, $null, $true, 2)) '2.5=15%'; Dung 'tăng giảm, cột (%)' (Ghi $b.TwoColumns(5, 3, 't', 2, $null, $true, 3)) '3.6=-5'; Dung 'tăng giảm từ 0' (Ghi $b.TwoColumns(4, 3, 't', 2, $null, $true, 4)) '!Dòng 3: cột «Năm 2025» bằng 0, không chia được.'
$b = Bang 'Khoản|Gốc|Lãi suất (%)|Tiền lãi', 'A|100.000.000|7,5|', 'B|50.000.000|8|'; Dung 'lãi suất (%) không dấu' (Ghi $b.Multiply(3, 1, 2, $false, $null, $true)) '2.4=7.500.000 3.4=4.000.000'; Dung 'lãi suất (%), một ô' (Ghi $b.TwoColumns(3, 1, '*', 2, $null, $true, 2)) '2.4=7.500.000'; Dung 'lớn nhất, cột (%)' (Ghi $b.StatAbove(3, 2, 'max', $null, $true)) '3.3=7,5.'
$chu = [HnaVB.Core.Calculation.CalcText]; foreach ($t in @('190.000 / 200.000', 'False True 95%'), @('190.000 / 200.000 x 100', 'False True 95%'), @('190.000 / 200.000 x 100%', 'True True 95%'), @('190.000 / 200.000 = 90%', 'True True 95%'), @('10% + 5%', 'True True 15%'), @('1 : 3', 'False True 33,33%'), @('5.000.000 : 4', 'False False 125.000.000%')) { $r = $E::Evaluate($t[0], $false); Dung "phần trăm $($t[0])" "$($r.IsPercent) $($r.LooksLikeRatio) $($chu::Percent($r.PercentValue, 2))" $t[1] }
foreach ($t in '2.000.000 x 15%', '2.000.000 + 10%', '17.350.000 x 8,5% = 5%') { Dung "không phải phần trăm $t" $E::Evaluate($t, $false).CanPercent 'False' }
$b = Bang 'A|B|C', 'x|190.000|', 'y|200.000|'; Dung 'ô: tự gõ ra %' (Ghi $b.Typed(2, 2, $E::Evaluate('190.000 / 200.000', $false), $null, $true, $true)) '2.3=95%'
# phần trăm chỉ ghi số, không kèm dấu «%»
$dl = 'STT|Chỉ tiêu|Số tiền|Tỷ trọng', '1|A|200.000|', '2|B|300.000|', '3|C|500.000|', 'Tổng cộng|<||'
$b = Bang $dl; Dung 'không dấu: cột không cho biết' "$($b.SignOf(3)) $(Ghi $b.Share(3, 2, $null, $true, 2))" ' 2.4=20%'; $b.NoSign = $true; Dung 'không dấu: theo lần trước' (Ghi $b.Share(3, 2, $null, $true, $null)) '2.4=20 3.4=30 4.4=50 5.3=100'
$b = Bang $dl; $b.PercentSign[3] = $false; Dung 'không dấu: tự chọn' (Ghi $b.Share(3, 2, $null, $true, 3)) '3.4=30'; Dung 'không dấu: tự gõ' (Ghi $b.Typed(2, 3, $E::Evaluate('1 : 3', $false), $null, $true, $true)) '2.4=33,33'
$b = Bang 'STT|Chỉ tiêu|Số tiền|Tỷ trọng', '1|A|200.000|20%', '2|B|300.000|', 'Tổng cộng|<|500.000|'; $b.NoSign = $true; Dung 'ô khác đã ghi %' "$($b.SignOf(3)) $(Ghi $b.Share(3, 2, $null, $true, 3))" 'True 3.4=60%'; $b.PercentSign[3] = $false; Dung 'bỏ dấu ở ô đang ghi 20%' (Ghi $b.Share(3, 2, $null, $true, 2)) '2.4=40?'
$b = Bang 'STT|Chỉ tiêu|Số tiền|Tỷ lệ (%)', '1|A|200.000|', '2|B|300.000|'; $b.PercentSign[3] = $true; Dung 'tiêu đề (%), vẫn muốn dấu' (Ghi $b.Share(3, 2, $null, $true, 2)) '2.4=40%'
$b = Bang 'STT|Chỉ tiêu|Kế hoạch|Thực hiện|Tỷ lệ (%)|<', 'STT|Chỉ tiêu|Kế hoạch|Thực hiện|So KH|Tỷ trọng', '1|A|200|190||', '2|B|400|500||'; Dung 'tiêu đề gộp có (%)' "$($b.HeaderRows) $($b.SignOf(2)) $($b.SignOf(4)) $(Ghi $b.TwoColumns(4, 3, '%', 2, $null, $true, $null))" '2  False 3.5=95 4.5=125'
$dl = 'Chỉ tiêu|Quý I|Quý II|Cả năm', 'A|10%|20%|', 'B|5%|15%|', 'Tổng cộng|||'; $b = Bang $dl; Dung 'cộng hàng %, có tổng' (Ghi $b.SumRows(3, [int[]](1, 2), $true, $null, $true)) '2.4=30% 3.4=20% 4.4=50%'; $b = Bang $dl; $b.PercentSign[3] = $false; Dung 'cộng hàng %, có tổng, không dấu' (Ghi $b.SumRows(3, [int[]](1, 2), $true, $null, $true)) '2.4=30 3.4=20 4.4=50'
Dung 'trong câu, không dấu' $chu::Percent(95, 2, $false) '95'
# theo hàng, theo cột: trừ, chia giữa hai cột hoặc hai hàng, công thức tự gõ với tên cột, tên hàng
function Ten([string[]]$ten, [int[]]$so) { $d = New-Object 'Collections.Generic.Dictionary[string,int]'; for ($i = 0; $i -lt $ten.Count; $i++) { $d[$ten[$i]] = $so[$i] }; , $d }
$cot = New-Object 'Collections.Generic.List[int]'; 1, 2 | ForEach-Object { $cot.Add($_) }
$dl = 'Chỉ tiêu|Năm trước|Năm nay|Chênh lệch|Tỷ lệ (%)', 'Thu nhập|1.500|1.800||', 'Chi phí|1.100|1.250||', 'Lợi nhuận||||'; $b = Bang $dl
Dung 'tên hàng' "$($b.RowLabel(2)) $($b.RowLabel(4))" 'Thu nhập Lợi nhuận'; Dung 'cột phần trăm' "$($b.IsRatioColumn(1)) $($b.IsRatioColumn(4))" 'False True'
Dung 'theo hàng: trừ' (Ghi $b.EachRow(3, 2, '-', 1, $false, $null, $true)) '2.4=300 3.4=150'; Dung 'theo hàng: % cột (%)' (Ghi $b.EachRow(4, 2, '%', 1, $false, $null, $true)) '2.5=120 3.5=113,64'
Dung 'theo cột: trừ' (Ghi $b.EachColumn(4, 2, '-', 3, $cot, $null, $true)) '4.2=400 4.3=550'; Dung 'theo cột: hàng kết quả trùng' (Ghi $b.EachColumn(2, 2, '-', 3, $cot, $null, $true)) '!Hàng kết quả phải khác hai hàng đem tính.'
Dung 'theo cột: tự gõ' (Ghi $b.EachColumnTyped(4, '[Thu nhập] − [chi  phí]', (Ten 'Thu nhập', 'Chi phí', 'Lợi nhuận' 2, 3, 4), $cot, $null, $true)) '4.2=400 4.3=550'
Dung 'theo hàng: tự gõ' (Ghi $b.EachRowTyped(3, '[Năm nay] - [Năm trước]', (Ten 'Năm trước', 'Năm nay' 1, 2), $false, $null, $true)) '2.4=300 3.4=150'
Dung 'tự gõ: không có tên' ((Ghi $b.EachRowTyped(3, '[Năm sau] - 1', (Ten 'Năm trước', 'Năm nay' 1, 2), $false, $null, $true)) -like '!Không có cột «Năm sau»*') $true
Dung 'tự gõ: chưa có tên' ((Ghi $b.EachRowTyped(3, '5 x 2', (Ten 'Năm trước', 'Năm nay' 1, 2), $false, $null, $true)) -like '!Công thức chưa có tên cột*') $true
Dung 'tự gõ: dùng hàng kết quả' ((Ghi $b.EachColumnTyped(4, '[Lợi nhuận] x 2', (Ten 'Thu nhập', 'Lợi nhuận' 2, 4), $cot, $null, $true)) -like '!Công thức đang dùng chính hàng kết quả*') $true
$dl = 'STT|Chỉ tiêu|Kế hoạch|Thực hiện|Tỷ lệ|Còn thiếu', '1|A|200|190||', '2|B|400|500||', 'Tổng cộng|<|600|690||'; $b = Bang $dl; $n = Ten 'Kế hoạch', 'Thực hiện' 2, 3
Dung 'theo hàng: %, cả dòng tổng' (Ghi $b.EachRow(4, 3, '%', 2, $true, $null, $true)) '2.5=95% 3.5=125% 4.4=115%'; Dung 'theo hàng: trừ, cộng dòng tổng' (Ghi $b.EachRow(5, 2, '-', 3, $true, $null, $true)) '2.6=10 3.6=-100 4.5=-90'
Dung 'tự gõ chia, cả dòng tổng' (Ghi $b.EachRowTyped(4, '[Thực hiện] : [Kế hoạch]', $n, $true, $null, $true)) '2.5=95% 3.5=125% 4.4=115%'; Dung 'tự gõ trừ, cộng dòng tổng' (Ghi $b.EachRowTyped(5, '[Kế hoạch] - [Thực hiện]', $n, $true, $null, $true)) '2.6=10 3.6=-100 4.5=-90'
$dl[3] = 'Tổng cộng|<||||'; $b = Bang $dl; Dung 'theo hàng: dòng tổng chưa có số' (Ghi $b.EachRow(4, 3, '%', 2, $true, $null, $true)) '2.5=95% 3.5=125% 4.4=115%'
$p = $b.SumColumns($b.NumberColumns(), 4, 3, $null, $true); Dung 'theo cột: cộng mọi cột' "$(Ghi $p) $($p.Total.Result)" '4.2=600 4.3=690 690'
$p = (Bang 'Tên|A|B', 'Hà Nội|10|25', 'Huế|30|45').SumColumns([int[]](1, 2), $null, 1, $null, $true); Dung 'theo cột: thêm một dòng' "$(Ghi $p) $(($p.Writes | ForEach-Object NewRow) -join ',')" '4.0=40 4.0=70 True,True'
$b = Bang 'Chỉ tiêu|Năm trước|Năm nay|Tỷ lệ (%)', 'Thu nhập|1.500|1.800|120', 'Chi phí|1.100|1.250|113,64', 'Lợi nhuận|||'; $p = $b.EachColumn(4, 2, '-', 3, [int[]](1, 2, 3), $null, $true)
Dung 'theo cột: cột % không tích sẵn' "$(Ghi $p) $(($p.Writes | ForEach-Object Optional) -join ',')" '4.2=400 4.3=550 4.4=6,36 False,False,True'
$b = Bang 'Chỉ tiêu|Q1|Q2', 'Kế hoạch|200|400', 'Thực hiện|190|500', 'Tỷ lệ HT||'; Dung 'theo cột: %' (Ghi $b.EachColumn(4, 3, '%', 2, $cot, $null, $true)) '4.2=95% 4.3=125%'
Dung 'theo cột: tự gõ %' (Ghi $b.EachColumnTyped(4, '[Thực hiện] : [Kế hoạch] x 100%', (Ten 'Kế hoạch', 'Thực hiện' 2, 3), $cot, $null, $true)) '4.2=95% 4.3=125%'
foreach ($t in @('Khoản|Gốc|Lãi suất|Tiền lãi', '7,5%'), @('Khoản|Gốc|Lãi suất (%)|Tiền lãi', '7,5')) { $b = Bang $t[0], "A|100.000.000|$($t[1])|"
    Dung "tự gõ nhân lãi suất $($t[1])" (Ghi $b.EachRowTyped(3, '[Gốc] x [Lãi suất]', (Ten 'Gốc', 'Lãi suất' 1, 2), $false, $null, $true)) '2.4=7.500.000' }
$p = (Bang 'Tên|A|B|C', 'x|5|0|').EachRowTyped(3, '[A] : [B]', (Ten 'A', 'B' 1, 2), $false, $null, $true); Dung 'tự gõ chia 0' "$($p.Notes.Count) $($p.Errors[0])" '1 Không có dòng nào đủ số để tính theo công thức.'
$b = Bang 'STT|Tên hàng|Số lượng|Đơn giá|Thành tiền', '1|Máy in|2|3.500.000|7.000.000', '2|Giấy A4|50|85.000|4.250.000', '|Tổng cộng|||'; $p = $b.SumColumns($b.NumberColumns(), 4, 4, $null, $true); Dung 'theo cột: không tích sẵn đơn giá' "$(Ghi $p) $(($p.Writes | ForEach-Object Optional) -join ',') $($p.Total.Result)" '4.3=52 4.4=3.585.000 4.5=11.250.000 False,True,False 11.250.000'
# dòng tổng: «Tổng» đi với tên chỉ tiêu («Tổng dư nợ», «Tổng tài sản») là dòng số liệu, không phải dòng tổng
$b = Bang 'Chỉ tiêu|Năm trước|Năm nay|Chênh lệch', 'Huy động vốn|1.200|1.350|', 'Tổng dư nợ|800|900|', 'Nợ xấu|8|9|'
Dung '«Tổng dư nợ»: trừ theo hàng' "$($b.LastTotalRow()) $(Ghi $b.EachRow(3, 2, '-', 1, $false, $null, $true))" ' 2.4=150 3.4=100 4.4=1'; Dung '«Tổng dư nợ»: có cộng dòng tổng' (Ghi $b.EachRow(3, 2, '-', 1, $true, $null, $true)) '2.4=150 3.4=100 4.4=1 5.0=251'
$b = Bang 'Chỉ tiêu|Số dư', 'Tổng tài sản|100', 'Tổng nguồn vốn|90', 'Tổng dư nợ|70', 'Lợi nhuận|5'; Dung '«Tổng …» là dòng số liệu' ($b.DataRows() -join ',') '2,3,4,5'
$b = Bang 'Chỉ tiêu|Số dư', 'Tổng dư nợ|800', 'Tổng nguồn vốn huy động|900', 'Tổng cộng|'; Dung '«Tổng dư nợ» + dòng tổng thật' "$($b.LastTotalRow()) $(Ghi $b.SumColumn(1, 4, $null, $true))" '4 4.2=1.700'
foreach ($t in 'TỔNG CỘNG', 'Tổng cộng:', 'Tổng', 'Tổng:', 'Tổng số', 'TỔNG SỐ', 'Tổng (1+2)', 'Tổng I', 'Tổng I+II', '* Tổng cộng', 'Tổng cộng (I+II)', 'Tổng cộng tài sản', 'Tổng tiền', 'Tổng số tiền', 'Tổng nhóm 1', 'Tổng mục A', 'Cộng', 'Cộng:', 'Cộng dồn', 'Cộng trang', 'Cộng nhóm 1', 'Cộng I', 'Cộng cả năm') { Dung "dòng tổng «$t»" (Bang 'Nội dung|Số tiền', 'A|1', "$t|2").IsTotalRow(3) $true }
foreach ($t in 'Tổng dư nợ', 'Tổng tài sản', 'Tổng nguồn vốn huy động', 'Tổng thu nhập', 'Tổng chi phí', 'Tổng hợp', 'Tổng doanh thu', 'Tổng số lao động', 'Tổng số tiền giải ngân', 'Tổng mức đầu tư', 'TỔNG VI PHẠM', 'TỔNG THU', 'Tổng mục tiêu', 'Tổng trang thiết bị', 'Tổng công ty D', 'Tổng cục Thuế', 'Cộng tác viên') { Dung "không phải dòng tổng «$t»" (Bang 'Nội dung|Số tiền', 'A|1', "$t|2").IsTotalRow(3) $false }
foreach ($t in 'Tổng thanh toán', 'Tổng tiền thanh toán', 'Tổng số tiền thanh toán', 'Tổng giá trị thanh toán', 'Tổng chung', 'Tổng toàn bộ') { Dung "dòng tổng cuối bảng «$t»" (Bang 'Nội dung|Số tiền', 'A|1', "$t|2").IsTotalRow(3) $true }
foreach ($t in 'Tổng giá trị tài sản', 'Tổng thanh lý') { Dung "không phải dòng tổng «$t»" (Bang 'Nội dung|Số tiền', 'A|1', "$t|2").IsTotalRow(3) $false }
# dòng tiêu đề: dòng số liệu đầu ghi số giống năm không bị coi là tiêu đề; tiêu đề lấy số làm tên cột không bị cộng
$b = Bang 'Nội dung|Số tiền (triệu đồng)', 'Lương|2000', 'Thưởng|500', 'Phụ cấp|300'; Dung 'số liệu giống năm' "$($b.HeaderRows) $(Ghi $b.SumColumn(1, $null, $null, $true))" '1 5.0=2.800'
$b = Bang 'Nội dung|Số tiền|Số khác', 'Lương|2000|1950', 'Thưởng|500|500'; Dung 'số liệu giống năm, hai cột' "$($b.HeaderRows) $(Ghi $b.SumColumn(1, $null, $null, $true))" '1 4.0=2.500'
$b = Bang 'STT|Nội dung|Số tiền', '|Lương|2000', '|Thưởng|500'; Dung 'số liệu giống năm, STT trống' "$($b.HeaderRows) $(Ghi $b.SumColumn(2, $null, $null, $true))" '1 4.0=2.500'
$b = Bang 'Kỳ hạn (tháng)|6|12', 'Số món|5|10', 'Số khách|10|20'; Dung 'tiêu đề là số' "$($b.HeaderRows) $($b.Headers -join ',') $(Ghi $b.SumColumn(1, $null, $null, $true))" '1 Kỳ hạn (tháng),6,12 4.0=15'
Dung 'tiêu đề là số + dòng đánh số cột' (Bang 'Nhóm nợ|1|2|3', '(1)|(2)|(3)|(4)', 'Dư nợ|500|20|5').HeaderRows 2; Dung 'bảng một dòng' (Bang (, 'Kỳ hạn (tháng)|6|12')).HeaderRows 0
$b = Bang 'Dư nợ gốc|500.000.000', 'Lãi trong hạn|12.500.000', 'Tổng cộng|'; Dung 'bảng không có tiêu đề' "$($b.HeaderRows) $(Ghi $b.SumColumn(1, 3, $null, $true))" '0 3.2=512.500.000'
Dung 'không tiêu đề, hai cột số' (Bang 'Dư nợ gốc|500.000.000|600.000.000', 'Lãi|12.500.000|15.000.000').HeaderRows 0; Dung 'không tiêu đề, một số nhỏ' (Bang 'Số món|5', 'Số khách|10').HeaderRows 0; Dung 'dòng đầu mở bằng số' (Bang '1|Lương|2000', '2|Thưởng|500').HeaderRows 0
foreach ($t in @('năm dưới ô gộp', 'Chỉ tiêu|Số dư|<', 'Chỉ tiêu|2024|2025'), @('năm dưới tên bảng gộp', 'KẾT QUẢ KINH DOANH|<|<', 'Chỉ tiêu|2024|2025'), @('năm ở dòng 2, ô đầu trống', 'STT|Chỉ tiêu|Thực hiện|<|So sánh|<', '||2024|2025|+/-|%')) { $b = Bang ($t[1], $t[2], ($t[2] -replace '[^|]+', '7' -replace '^7', 'Huy động'), ($t[2] -replace '[^|]+', '9' -replace '^9', 'Dư nợ')); Dung "tiêu đề hai dòng: $($t[0])" "$($b.HeaderRows) $($b.DataRows() -join ',')" '2 3,4' }
# dấu «%» trên tiêu đề: chỉ là đơn vị của cột khi không đi liền sau một con số
$b = Bang 'Tên|Thành tiền|Thuế GTGT (10%)|Tổng thanh toán', 'A|1.000.000|100.000|'; Dung 'tiêu đề (10%): tự gõ cộng' (Ghi $b.EachRowTyped(3, '[Thành tiền] + [Thuế GTGT (10%)]', (Ten 'Thành tiền', 'Thuế GTGT (10%)' 1, 2), $false, $null, $true)) '2.4=1.100.000'
Dung 'tiêu đề (10%): không phải cột phần trăm' "$($b.IsRatioColumn(2)) $($b.IsPercent(2, 2)) $($b.SignOf(2))" 'False False '
foreach ($t in 'Chiết khấu 5%', 'BHXH (8%)', 'Thuế TNCN 10%', 'Phí 0,5 %') { $b = Bang "Tên|Thành tiền|$t|KQ", 'A|1.000.000|50.000|'
    Dung "tiêu đề «$t»" "$(Ghi $b.TwoColumns(3, 2, '%', 1, $null, $true, 2)) $(Ghi $b.TwoColumns(3, 2, '/', 1, $null, $true, 2)) $(Ghi $b.TwoColumns(3, 1, '*', 2, $null, $true, 2)) $($b.IsRatioColumn(2))" '2.4=5% 2.4=0,05 2.4=50.000.000.000 False' }
foreach ($t in 'Tỷ lệ (%)', 'Lãi suất (%/năm)', '% hoàn thành', 'Lãi suất %', 'Mức (%) 2025') { $b = Bang "Tên|Gốc|$t|KQ", 'A|1.000.000|8|'
    Dung "tiêu đề «$t»" "$(Ghi $b.TwoColumns(3, 1, '*', 2, $null, $true, 2)) $($b.IsRatioColumn(2)) $($b.IsPercent(2, 2)) $($b.SignOf(2))" '2.4=80.000 True True False' }
# cộng theo cột, con trỏ không ở cột số (main = -1): tổng chính để ghi «Bằng chữ» là cột số tiền cuối, không phải cột tỷ lệ, đơn giá
foreach ($t in @('Số tiền|Tỷ lệ hoàn thành (%)', '80', '90', '3.000.000 False'), @('Thành tiền|Đơn giá', '500.000', '400.000', '3.000.000 False'), @('Thành tiền|Tỷ lệ (%)|Lãi suất', '80|7', '90|8', '3.000.000 False'), @('Số tiền|Phí', '80', '90', '170 False')) {
    $b = Bang "STT|Nội dung|$($t[0])", "1|A|1.000.000|$($t[1])", "2|B|2.000.000|$($t[2])", ('Tổng cộng|<||' + ($t[1] -replace '[^|]', '')); $p = $b.SumColumns($b.NumberColumns(), 4, -1, $null, $true); Dung "tổng chính: $($t[0])" "$($p.Total.Result) $($p.Total.Optional)" $t[3] }
$b = Bang 'STT|Nội dung|Đơn giá|Lãi suất', '1|A|500.000|7', '2|B|400.000|8', 'Tổng cộng|<||'; $p = $b.SumColumns($b.NumberColumns(), 4, -1, $null, $true); Dung 'tổng chính: cột nào cũng không tích sẵn' "$(Ghi $p) $($p.Total.Result) $($p.Total.Optional)" '4.2=900.000 4.3=15 15 True'
$b = Bang 'STT|Nội dung|Số tiền|Tỷ lệ (%)', '1|A|1.000.000|80', '2|B|2.000.000|90', 'Tổng cộng|<||'; $p = $b.SumColumns($b.NumberColumns(), 4, 3, $null, $true); Dung 'tổng chính: con trỏ ở cột tỷ lệ' "$($p.Total.Result) $($p.Total.Optional)" '170 True'
if ($sai) { "$sai / $so phép thử sai"; exit 1 }; "$so phép thử đều đúng"
