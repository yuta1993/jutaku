$ErrorActionPreference = 'Stop'
$book = 'C:\Users\nago-y\Desktop\claude-pj\jutaku\madori\間取り図_26.8坪案_v7_編集用.xlsx'

function Get-Rgb($r,$g,$b) { return ($r + ($g * 256) + ($b * 65536)) }
$cTxt   = Get-Rgb 25 23 20
$cRoomL = Get-Rgb 70 66 58
$cWallL = Get-Rgb 25 23 20
$cFurnL = Get-Rgb 140 134 124
$cDimL  = Get-Rgb 150 143 133
$cGray  = Get-Rgb 110 104 96
$cGhost = Get-Rgb 196 190 180
$fLdk   = Get-Rgb 250 248 243
$fRoom  = Get-Rgb 252 246 232
$fWet   = Get-Rgb 226 239 243
$fSto   = Get-Rgb 239 234 222
$fHall  = Get-Rgb 245 243 238
$fDoma  = Get-Rgb 228 222 210
$fGeya  = Get-Rgb 234 230 222
$fPorch = Get-Rgb 238 234 226
$fDeck  = Get-Rgb 236 228 213
$fPark  = Get-Rgb 236 234 229
$fAppr  = Get-Rgb 237 233 224
$fPink  = Get-Rgb 243 231 237
$fWhite = Get-Rgb 255 255 255

function Add-Box($ws,$L,$T,$W,$H,$fill,$line,$wt,$txt,$fs,$dash,$rounded,$tcol) {
  $styp = 1
  if ($rounded -eq 1) { $styp = 5 }
  $sh = $ws.Shapes.AddShape([int]$styp,[single]$L,[single]$T,[single]$W,[single]$H)
  $sh.Placement = 3
  $sh.Shadow.Visible = 0
  if ([int]$fill -lt 0) { $sh.Fill.Visible = 0 } else { $sh.Fill.Visible = -1; $sh.Fill.Solid(); $sh.Fill.ForeColor.RGB = [int]$fill }
  if ([int]$line -lt 0) { $sh.Line.Visible = 0 } else { $sh.Line.Visible = -1; $sh.Line.ForeColor.RGB = [int]$line; $sh.Line.Weight = [single]$wt }
  if ([int]$dash -gt 0) { $sh.Line.DashStyle = [int]$dash }
  if ($txt -ne '') {
    $tf = $sh.TextFrame
    $tf.MarginLeft = 0; $tf.MarginRight = 0; $tf.MarginTop = 0; $tf.MarginBottom = 0
    $tf.Characters().Text = $txt
    $tf.HorizontalAlignment = -4108
    $tf.VerticalAlignment = -4108
    $tf.Characters().Font.Size = [single]$fs
    $tf.Characters().Font.Name = 'Yu Gothic UI'
    $tf.Characters().Font.Color = [int]$tcol
  }
  return $sh
}
function Add-Txt($ws,$L,$T,$W,$H,$txt,$fs,$bold,$align,$orient,$color) {
  $sh = $ws.Shapes.AddTextbox(1,[single]$L,[single]$T,[single]$W,[single]$H)
  $sh.Placement = 3
  $sh.Fill.Visible = 0
  $sh.Line.Visible = 0
  $sh.Shadow.Visible = 0
  if ($orient -gt 1) { $sh.TextFrame2.Orientation = $orient }
  $tf = $sh.TextFrame
  $tf.MarginLeft = 0; $tf.MarginRight = 0; $tf.MarginTop = 0; $tf.MarginBottom = 0
  $tf.Characters().Text = $txt
  $tf.HorizontalAlignment = $align
  $tf.VerticalAlignment = -4108
  $tf.Characters().Font.Size = [single]$fs
  $tf.Characters().Font.Name = 'Yu Gothic UI'
  $tf.Characters().Font.Bold = $bold
  $tf.Characters().Font.Color = [int]$color
  return $sh
}
function Add-Ln($ws,$x1,$y1,$x2,$y2,$rgb,$wt,$dash) {
  $sh = $ws.Shapes.AddLine([single]$x1,[single]$y1,[single]$x2,[single]$y2)
  $sh.Placement = 3
  $sh.Line.ForeColor.RGB = [int]$rgb
  $sh.Line.Weight = [single]$wt
  if ([int]$dash -gt 0) { $sh.Line.DashStyle = [int]$dash }
  return $sh
}

# ==========================================================================
#  第10版＝L字LDK案（2026-08-07）
#  1F 外形：北の水回り帯だけ 6,370（7列）／3行目以降は 910 引き込んで 5,460（6列）
#           → 一番細いところでも 5,460 を確保（絶対条件①）
#  56 コマ ＝ 46.37㎡。LDK は 5,460×4,550 の長方形（30コマ＝15.3帖）で、
#  その南西に 洋室 3.0帖（2,730×1,820）を付けて LDK＋洋室 が L 字（絶対条件②）
# ==========================================================================
$OX = 1022   # 区画の西辺からの離れ（東は 1,023）
$OY = 600

# 1階外形（L字）：7点＝6辺
$Out1 = @(0,0, 6370,0, 6370,8190, 910,8190, 910,1820, 0,1820, 0,0)

$rooms1 = @(
 @(0,0,910,1820,       "ト`rイ`rレ`r1.0帖", 7, $fWet),
 @(910,0,1820,910,     "パント`rリー 0.5", 6, $fSto),
 @(910,910,1820,1820,  "廊下`r0.5帖", 6, $fHall),
 @(1820,0,3640,1820,   "洗面脱衣室・`rランドリー`r2.0帖", 7, $fWet),
 @(3640,0,5460,1820,   "浴　室 2.0帖`rUB1616", 8, $fWet),
 @(5460,0,6370,1820,   "階段`r1.0帖`r↑ UP", 6, $fHall),
 @(910,6370,3640,8190, "洋　室 3.0帖`rデッキ直結", 9, $fRoom),
 @(3640,6370,4550,7280,"収納`r0.5帖", 6, $fSto),
 @(4550,6370,6370,7280,"ホール 1.0帖", 7, $fHall),
 @(3640,7280,4550,8190,"SIC`r0.5帖", 6, $fSto),
 @(4550,7280,6370,8190,"玄　関 1.0帖", 8, $fDoma)
)
$furn1 = @(
 @(1900,1870,2780,2520, "冷", 8),
 @(2830,1870,3550,2520, "カップ`rボード", 6),
 @(950,3430,3500,4080,  "対面キッチン（南向き）", 6),
 @(3900,2500,5500,3600, "ダイニング", 7),
 @(1100,4600,3000,5500, "ソファ", 7),
 @(1100,5950,2600,6320, "テレビ", 7)
)

# 2階（5,460 × 7,280 ＝ 6列×8行 ＝ 48コマ ＝ 39.75㎡）。西の 910 と南の 910 が下屋
$rooms2 = @(
 @(910,0,3640,2730,    "子供室②`r4.5帖", 9, $fRoom),
 @(3640,0,4550,910,    "ホール`r0.5帖", 6, $fHall),
 @(4550,0,6370,910,    "", 6, $fHall),
 @(3640,910,4550,1820, "廊下", 6, $fHall),
 @(4550,910,6370,1820, "トイレ 1.0帖", 7, $fWet),
 @(3640,1820,4550,2730,"廊下", 6, $fHall),
 @(4550,1820,6370,2730,"納　戸 1.0帖", 7, $fSto),
 @(910,2730,2730,3640, "CL② 1.0帖", 7, $fSto),
 @(2730,2730,4550,3640,"廊　下", 7, $fHall),
 @(4550,2730,6370,3640,"WIC 1.0帖（寝室から出入り）", 6, $fSto),
 @(910,3640,2730,4550, "CL① 1.0帖", 7, $fSto),
 @(2730,3640,3640,4550,"廊下", 6, $fHall),
 @(910,4550,3640,7280, "子供室①`r4.5帖", 9, $fRoom),
 @(3640,3640,6370,7280,"", 9, $fRoom)
)
$furn2 = ,@(4400,5100,5800,7050,"ベッド", 7)
$lbl2  = ,@(3720,4250,1300,"寝　室 6.0帖", 9)

# ---- 区画（右から4番目）と外構 ----
$Poly   = @(0,0, 8415,0, 8415,18750, 0,20160, 0,0)
$Stalls = @(@(250,9950,'駐車③（縦列）2,500×5,000'), @(250,15050,'駐車① 2,500×5,000'), @(3000,13300,'駐車② 2,500×5,000'))
$Appr   = @(5700,9700,7000,18900)
$Porch  = @(3640,8190,6370,9100)   # 局所
$Deck   = @(0,8190,2730,9100)      # 局所

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.ScreenUpdating = $false
$wb = $xl.Workbooks.Open($book)
if ($wb.ReadOnly) { throw 'workbook opened READ-ONLY (別プロセスがロック中)' }

$N1 = '配置図（1階）(L字LDK案)'
$N2 = '配置図（2階）(L字LDK案)'
foreach ($w in @($wb.Worksheets)) { if ($w.Name -eq $N1 -or $w.Name -eq $N2) { $w.Delete() } }

$anchor = $null
foreach ($w in @($wb.Worksheets)) { if ($w.Name -eq '配置図（2階）(6370×7280案)') { $anchor = $w } }
if ($anchor -eq $null) { throw 'anchor sheet not found' }

# ======================= 1階シート =======================
$ws = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $anchor)
$ws.Name = $N1
$ws.Columns("A:T").ColumnWidth = 10
$cw = $ws.Columns("A").Width
$ws.Columns("A:T").ColumnWidth = (10 * 54 / $cw)
$ws.Rows("1:1").RowHeight = 120
$ws.Rows("2:34").RowHeight = 54
$S  = 54.0 / 910.0
$L0 = $ws.Range("C2").Left
$T0 = $ws.Range("C2").Top

Add-Txt $ws $L0 6 1010 24 '配 置 図（1 階）　L字LDK案　建物 6,370／5,460 × 8,190（L字）×【右から4番目の区画】　46.37 ㎡（14.0 坪）＝ 56 コマ（面積は据置）' 12 $true -4131 1 $cTxt | Out-Null
Add-Txt $ws $L0 32 1010 28 ("1マス＝910mm（1コマ）＝54pt。Alt キーを押しながらドラッグするとマス目に吸着します。`r" + '北の水回り帯だけ 6,370（7列）、3行目から南は 910 引き込んで 5,460（6列）。一番細いところでも 5,460 を確保。LDK は 5,460×4,550 の長方形＋南西の洋室 3.0帖 で L 字。') 8 $false -4131 1 $cGray | Out-Null

# 区画境界・道路
for ($i=0; $i -lt 4; $i++) {
  Add-Ln $ws ($L0+$S*$Poly[$i*2]) ($T0+$S*$Poly[$i*2+1]) ($L0+$S*$Poly[$i*2+2]) ($T0+$S*$Poly[$i*2+3]) $cWallL 1.75 5 | Out-Null
}
Add-Ln $ws $L0 ($T0+$S*21230) ($L0+$S*9000) ($T0+$S*19650) $cDimL 1 5 | Out-Null
Add-Txt $ws ($L0+$S*1900) ($T0+$S*20150) 240 16 '前 面 道 路（東南東側）' 8 $false -4131 1 $cGray | Out-Null
Add-Box $ws ($L0+$S*$OX) $T0 ($S*6370) ($S*600) $fPink $cFurnL 0.5 '後退 600（犬走り／西北西側）' 7 0 0 $cTxt | Out-Null

# 駐車・アプローチ
foreach ($p in $Stalls) {
  Add-Box $ws ($L0+$S*$p[0]) ($T0+$S*$p[1]) ($S*2500) ($S*5000) $fPark $cFurnL 0.75 '' 0 4 0 $cTxt | Out-Null
  Add-Box $ws ($L0+$S*($p[0]+375)) ($T0+$S*($p[1]+200)) ($S*1750) ($S*4600) $fWhite $cFurnL 0.75 '' 0 0 1 $cTxt | Out-Null
  Add-Box $ws ($L0+$S*($p[0]+600)) ($T0+$S*($p[1]+1150)) ($S*1300) ($S*2250) -1 $cFurnL 0.5 '' 0 0 1 $cTxt | Out-Null
  Add-Txt $ws ($L0+$S*$p[0]+2) ($T0+$S*$p[1]) 20 ($S*5000) $p[2] 7 $false -4108 2 $cGray | Out-Null
}
Add-Box $ws ($L0+$S*$Appr[0]) ($T0+$S*$Appr[1]) ($S*($Appr[2]-$Appr[0])) ($S*($Appr[3]-$Appr[1])) $fAppr $cFurnL 0.5 '' 0 0 0 $cTxt | Out-Null
Add-Txt $ws ($L0+$S*$Appr[0]) ($T0+$S*($Appr[1]+250)) ($S*1300) 14 'アプローチ' 7 $false -4108 1 $cGray | Out-Null

# ポーチ・デッキ
Add-Box $ws ($L0+$S*($OX+$Porch[0])) ($T0+$S*($OY+$Porch[1])) ($S*($Porch[2]-$Porch[0])) ($S*($Porch[3]-$Porch[1])) $fPorch $cFurnL 0.5 'ポーチ 2.48㎡' 7 0 0 $cTxt | Out-Null
Add-Box $ws ($L0+$S*($OX+$Deck[0])) ($T0+$S*($OY+$Deck[1])) ($S*($Deck[2]-$Deck[0])) ($S*($Deck[3]-$Deck[1])) $fDeck $cFurnL 0.5 'ウッドデッキ 2.48㎡' 7 0 0 $cTxt | Out-Null

# 建物ベース（L字＝2枚）
Add-Box $ws ($L0+$S*$OX) ($T0+$S*$OY) ($S*6370) ($S*1820) $fLdk -1 0 '' 8 0 0 $cTxt | Out-Null
Add-Box $ws ($L0+$S*($OX+910)) ($T0+$S*($OY+1820)) ($S*5460) ($S*6370) $fLdk -1 0 '' 8 0 0 $cTxt | Out-Null

foreach ($r in $rooms1) {
  Add-Box $ws ($L0+$S*($OX+$r[0])) ($T0+$S*($OY+$r[1])) ($S*($r[2]-$r[0])) ($S*($r[3]-$r[1])) $r[6] $cRoomL 1 $r[4] $r[5] 0 0 $cTxt | Out-Null
}
# 階段の段板（北へ上る直線部・6段）
foreach ($y in @(303,607,910,1213,1517)) {
  Add-Ln $ws ($L0+$S*($OX+5460)) ($T0+$S*($OY+$y)) ($L0+$S*($OX+6370)) ($T0+$S*($OY+$y)) $cFurnL 0.5 0 | Out-Null
}
foreach ($f in $furn1) {
  Add-Box $ws ($L0+$S*($OX+$f[0])) ($T0+$S*($OY+$f[1])) ($S*($f[2]-$f[0])) ($S*($f[3]-$f[1])) $fWhite $cFurnL 0.5 $f[4] $f[5] 0 0 $cTxt | Out-Null
}
Add-Txt $ws ($L0+$S*($OX+4000)) ($T0+$S*($OY+4600)) ($S*2200) 22 "Ｌ Ｄ Ｋ　15.3 帖" 11 $true -4108 1 $cTxt | Out-Null
Add-Txt $ws ($L0+$S*($OX+4000)) ($T0+$S*($OY+5050)) ($S*2200) 16 "5,460 × 4,550（30コマ）" 7 $false -4108 1 $cGray | Out-Null

# 外形（L字・実線）
for ($i=0; $i -lt 6; $i++) {
  Add-Ln $ws ($L0+$S*($OX+$Out1[$i*2])) ($T0+$S*($OY+$Out1[$i*2+1])) ($L0+$S*($OX+$Out1[$i*2+2])) ($T0+$S*($OY+$Out1[$i*2+3])) $cWallL 2.25 0 | Out-Null
}

# 寸法
Add-Txt $ws $L0 ($T0-60) ($S*8415) 16 '8,415（区画の北辺）' 9 $false -4108 1 $cDimL | Out-Null
Add-Txt $ws ($L0+$S*$OX) ($T0-26) ($S*6370) 16 '6,370 ＝ 910×7（北の水回り帯）' 8 $false -4108 1 $cDimL | Out-Null
Add-Txt $ws ($L0-34) ($T0-44) 90 16 '1,022' 7 $false -4108 1 $cDimL | Out-Null
Add-Txt $ws ($L0+$S*($OX+6370)-46) ($T0-44) 90 16 '1,023' 7 $false -4108 1 $cDimL | Out-Null
Add-Txt $ws ($L0+$S*$OX) ($T0+$S*($OY+2600)) ($S*910) ($S*3000) "910 引き込み`r↓`rここから南は`r間口 5,460`r（最も細い部分）" 7 $false -4108 1 $cDimL | Out-Null
Add-Txt $ws ($L0-40) $T0 36 ($S*600) '600' 7 $false -4108 2 $cDimL | Out-Null
Add-Txt $ws ($L0-40) ($T0+$S*600) 36 ($S*8190) '8,190（建物 奥行）' 8 $false -4108 2 $cDimL | Out-Null
Add-Txt $ws ($L0-40) ($T0+$S*8790) 36 ($S*11370) '11,370（南の空き）' 8 $false -4108 2 $cDimL | Out-Null
Add-Txt $ws ($L0-84) $T0 36 ($S*20160) '20,160（区画 西辺）' 8 $false -4108 2 $cDimL | Out-Null
Add-Txt $ws ($L0+$S*8433) $T0 36 ($S*18750) '18,750（区画 東辺）' 8 $false -4108 2 $cDimL | Out-Null
Add-Txt $ws ($L0+$S*8477) ($T0+$S*8790) 36 ($S*9960) '9,960（南の空き）' 8 $false -4108 2 $cDimL | Out-Null

# 方位
$nx = $L0+$S*8415+118
$ny = $T0+$S*300
Add-Box $ws $nx $ny 40 40 -1 $cGray 1 '' 0 0 1 $cTxt | Out-Null
$tri = $ws.Shapes.AddShape(7,[single]($nx+13),[single]($ny+3),[single]14,[single]34)
$tri.Placement = 3
$tri.Shadow.Visible = 0
$tri.Fill.Visible = -1
$tri.Fill.Solid()
$tri.Fill.ForeColor.RGB = [int]$cGray
$tri.Line.Visible = 0
$tri.Rotation = 68
Add-Txt $ws ($nx-8) ($ny+42) 56 14 '真北' 8 $false -4108 1 $cGray | Out-Null
Add-Txt $ws ($nx-46) ($ny+60) 150 62 "真北は紙面の上から`r時計回り 約68°`r上＝西北西／下＝東南東`r右＝北北東／左＝南南西" 7 $false -4131 1 $cGray | Out-Null
Add-Txt $ws ($nx-46) ($ny+132) 178 250 ("【この案のねらい】`r" +
 "①一番細いところでも 5,460`r　北の水回り帯だけ 6,370（7列）`r　3行目から南は 5,460（6列）`r" +
 "②LDK は 5,460×4,550 の長方形`r　その南西に 洋室 3.0帖 を付け`r　LDK＋洋室 で L 字`r" +
 "④風水：水回りは紙面の上＝北〜北西`r　玄関は紙面の右下＝南東`r　キッチンは西〜北西・南向き対面`r　洋室（3帖間）は南〜南西`r" +
 "`r面積 56コマ＝46.37㎡（1階）`r延べ床＋ポーチ＝26.80坪（据置）`r建蔽 28.3%／容積 52.6%`r" +
 "両脇の空き 1,022／1,023`r（細い部分は西側 1,932）") 7 $false -4131 1 $cGray | Out-Null

# ======================= 2階シート =======================
$ws2 = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $ws)
$ws2.Name = $N2
$ws2.Columns("A:T").ColumnWidth = 10
$cw2 = $ws2.Columns("A").Width
$ws2.Columns("A:T").ColumnWidth = (10 * 54 / $cw2)
$ws2.Rows("1:1").RowHeight = 120
$ws2.Rows("2:34").RowHeight = 54
$L0 = $ws2.Range("C2").Left
$T0 = $ws2.Range("C2").Top

Add-Txt $ws2 $L0 6 1010 24 '配 置 図（2 階）　L字LDK案　2階 5,460 × 7,280 ＝ 48 コマ ＝ 39.75 ㎡（12.0 坪）' 12 $true -4131 1 $cTxt | Out-Null
Add-Txt $ws2 $L0 32 1010 28 ("1マス＝910mm（1コマ）＝54pt。前のシート「配置図（1階）(L字LDK案)」に対応する2階です。`r" + '【絶対条件】寝室 6.0帖（2,730×3,640）／WIC は寝室から直接出入り／子供室①②に専用 CL。太点線＝1階の外形（L字）。') 8 $false -4131 1 $cGray | Out-Null

for ($i=0; $i -lt 4; $i++) {
  Add-Ln $ws2 ($L0+$S*$Poly[$i*2]) ($T0+$S*$Poly[$i*2+1]) ($L0+$S*$Poly[$i*2+2]) ($T0+$S*$Poly[$i*2+3]) $cWallL 1.75 5 | Out-Null
}
Add-Ln $ws2 $L0 ($T0+$S*21230) ($L0+$S*9000) ($T0+$S*19650) $cDimL 1 5 | Out-Null
Add-Txt $ws2 ($L0+$S*1900) ($T0+$S*20150) 240 16 '前 面 道 路（東南東側）' 8 $false -4131 1 $cGray | Out-Null
Add-Box $ws2 ($L0+$S*$OX) $T0 ($S*6370) ($S*600) $fPink $cGhost 0.5 '後退 600（犬走り／西北西側）' 7 0 0 $cGhost | Out-Null

foreach ($p in $Stalls) {
  Add-Box $ws2 ($L0+$S*$p[0]) ($T0+$S*$p[1]) ($S*2500) ($S*5000) $fPark $cGhost 0.5 '' 0 4 0 $cGhost | Out-Null
  Add-Txt $ws2 ($L0+$S*$p[0]+2) ($T0+$S*$p[1]) 20 ($S*5000) $p[2] 7 $false -4108 2 $cGhost | Out-Null
}
Add-Box $ws2 ($L0+$S*$Appr[0]) ($T0+$S*$Appr[1]) ($S*($Appr[2]-$Appr[0])) ($S*($Appr[3]-$Appr[1])) $fPark $cGhost 0.5 '' 0 0 0 $cGhost | Out-Null
Add-Txt $ws2 ($L0+$S*$Appr[0]) ($T0+$S*($Appr[1]+250)) ($S*1300) 14 'アプローチ' 7 $false -4108 1 $cGhost | Out-Null
Add-Box $ws2 ($L0+$S*($OX+$Porch[0])) ($T0+$S*($OY+$Porch[1])) ($S*($Porch[2]-$Porch[0])) ($S*($Porch[3]-$Porch[1])) $fPark $cGhost 0.5 'ポーチ（1階）' 7 0 0 $cGhost | Out-Null
Add-Box $ws2 ($L0+$S*($OX+$Deck[0])) ($T0+$S*($OY+$Deck[1])) ($S*($Deck[2]-$Deck[0])) ($S*($Deck[3]-$Deck[1])) $fPark $cGhost 0.5 'デッキ（1階）' 7 0 0 $cGhost | Out-Null

# 下屋（1階のみの部分）
Add-Box $ws2 ($L0+$S*$OX) ($T0+$S*$OY) ($S*910) ($S*1820) $fGeya $cGhost 0.75 "下屋`rトイレ`rの上" 6 0 0 $cGray | Out-Null
Add-Box $ws2 ($L0+$S*($OX+910)) ($T0+$S*($OY+7280)) ($S*5460) ($S*910) $fGeya $cGhost 0.75 '下 屋（1階のみ・洋室／ホール／玄関の上）　5,460 × 910' 7 0 0 $cGray | Out-Null

# 2階本体
Add-Box $ws2 ($L0+$S*($OX+910)) ($T0+$S*$OY) ($S*5460) ($S*7280) $fLdk -1 0 '' 8 0 0 $cTxt | Out-Null
foreach ($r in $rooms2) {
  Add-Box $ws2 ($L0+$S*($OX+$r[0])) ($T0+$S*($OY+$r[1])) ($S*($r[2]-$r[0])) ($S*($r[3]-$r[1])) $r[6] $cRoomL 1 $r[4] $r[5] 0 0 $cTxt | Out-Null
}
foreach ($f in $furn2) {
  Add-Box $ws2 ($L0+$S*($OX+$f[0])) ($T0+$S*($OY+$f[1])) ($S*($f[2]-$f[0])) ($S*($f[3]-$f[1])) $fWhite $cFurnL 0.5 $f[4] $f[5] 0 0 $cTxt | Out-Null
}
foreach ($b in $lbl2) {
  Add-Txt $ws2 ($L0+$S*($OX+$b[0])) ($T0+$S*($OY+$b[1])) ($S*$b[2]) 22 $b[3] $b[4] $false -4108 1 $cTxt | Out-Null
}
# 階段：西の1コマ＝最後の3段／東の1コマ＝踊り場（1階の直線部の到達端の真上）
foreach ($x in @(4778,5005,5233)) {
  Add-Ln $ws2 ($L0+$S*($OX+$x)) ($T0+$S*$OY) ($L0+$S*($OX+$x)) ($T0+$S*($OY+910)) $cFurnL 0.5 0 | Out-Null
}
Add-Ln $ws2 ($L0+$S*($OX+5460)) ($T0+$S*$OY) ($L0+$S*($OX+5460)) ($T0+$S*($OY+910)) $cRoomL 0.75 0 | Out-Null
Add-Txt $ws2 ($L0+$S*($OX+5460)) ($T0+$S*($OY+250)) ($S*910) 26 "階段 1.0帖`r踊り場 ↓DN" 6 $false -4108 1 $cTxt | Out-Null

# 外形（1階＝太点線／2階＝実線）
for ($i=0; $i -lt 6; $i++) {
  Add-Ln $ws2 ($L0+$S*($OX+$Out1[$i*2])) ($T0+$S*($OY+$Out1[$i*2+1])) ($L0+$S*($OX+$Out1[$i*2+2])) ($T0+$S*($OY+$Out1[$i*2+3])) $cWallL 2.25 4 | Out-Null
}
Add-Box $ws2 ($L0+$S*($OX+910)) ($T0+$S*$OY) ($S*5460) ($S*7280) -1 $cWallL 2.25 '' 8 0 0 $cTxt | Out-Null

# 寸法
Add-Txt $ws2 $L0 ($T0-60) ($S*8415) 16 '8,415（区画の北辺）' 9 $false -4108 1 $cDimL | Out-Null
Add-Txt $ws2 ($L0+$S*($OX+910)) ($T0-26) ($S*5460) 16 '5,460 ＝ 910×6（2階）' 8 $false -4108 1 $cDimL | Out-Null
Add-Txt $ws2 ($L0-40) ($T0+$S*600) 36 ($S*7280) '7,280（2階 ＝ 910×8）' 8 $false -4108 2 $cDimL | Out-Null
Add-Txt $ws2 ($L0-84) $T0 36 ($S*20160) '20,160（区画 西辺）' 8 $false -4108 2 $cDimL | Out-Null
Add-Txt $ws2 ($L0+$S*8433) $T0 36 ($S*18750) '18,750（区画 東辺）' 8 $false -4108 2 $cDimL | Out-Null

$nx = $L0+$S*8415+118
$ny = $T0+$S*300
Add-Box $ws2 $nx $ny 40 40 -1 $cGray 1 '' 0 0 1 $cTxt | Out-Null
$tri2 = $ws2.Shapes.AddShape(7,[single]($nx+13),[single]($ny+3),[single]14,[single]34)
$tri2.Placement = 3
$tri2.Shadow.Visible = 0
$tri2.Fill.Visible = -1
$tri2.Fill.Solid()
$tri2.Fill.ForeColor.RGB = [int]$cGray
$tri2.Line.Visible = 0
$tri2.Rotation = 68
Add-Txt $ws2 ($nx-8) ($ny+42) 56 14 '真北' 8 $false -4108 1 $cGray | Out-Null
Add-Txt $ws2 ($nx-46) ($ny+60) 150 62 "真北は紙面の上から`r時計回り 約68°`r上＝西北西／下＝東南東`r右＝北北東／左＝南南西" 7 $false -4131 1 $cGray | Out-Null
Add-Txt $ws2 ($nx-46) ($ny+132) 178 250 ("【2階の構成】`r" +
 "寝室 6.0帖（2,730×3,640）`r" +
 "WIC 1.0帖 は寝室の北に直結`r（廊下からは入れない＝寝室専用）`r" +
 "子供室①② 4.5帖（2,730角）に`r専用 CL①② 1.0帖ずつ`r" +
 "納戸 1.0帖（廊下から）`r" +
 "収納合計 4.0帖`r（CL①1.0＋CL②1.0＋WIC1.0＋納戸1.0）`r" +
 "トイレは紙面の上＝北〜北西`r（1階 浴室の真上＝配管）`r" +
 "階段は1階の直線部が北端で西へ`r折れた先（踊り場＋最後の3段）`r上り切りはホール 0.5帖`r" +
 "`r下屋＝西の 910×1,820（トイレの上）`r　　　＋南の 5,460×910") 7 $false -4131 1 $cGray | Out-Null

$wb.Save()
$wb.Close($false)
$xl.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
[GC]::Collect()
[GC]::WaitForPendingFinalizers()
Write-Output 'L-PLAN SHEETS ADDED'
