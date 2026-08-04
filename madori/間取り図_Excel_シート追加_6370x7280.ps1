$ErrorActionPreference = 'Stop'
$book = 'C:\Users\nago-y\Desktop\claude-pj\jutaku\madori\間取り図_26.8坪案_v7_編集用.xlsx'

function Get-Rgb($r,$g,$b) { return ($r + ($g * 256) + ($b * 65536)) }
$cTxt   = Get-Rgb 25 23 20
$cRoomL = Get-Rgb 70 66 58
$cWallL = Get-Rgb 25 23 20
$cFurnL = Get-Rgb 140 134 124
$cDimL  = Get-Rgb 150 143 133
$cGray  = Get-Rgb 110 104 96
$fLdk   = Get-Rgb 250 248 243
$fRoom  = Get-Rgb 252 246 232
$fWet   = Get-Rgb 226 239 243
$fSto   = Get-Rgb 239 234 222
$fHall  = Get-Rgb 245 243 238
$fDoma  = Get-Rgb 228 222 210
$fPorch = Get-Rgb 238 234 226
$fDeck  = Get-Rgb 236 228 213
$fPark  = Get-Rgb 236 234 229
$fAppr  = Get-Rgb 237 233 224
$fPink  = Get-Rgb 243 231 237
$fWhite = Get-Rgb 255 255 255

function Add-Box($ws,$L,$T,$W,$H,$fill,$line,$wt,$txt,$fs,$dash,$rounded) {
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
    $tf.Characters().Font.Color = [int]$cTxt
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

# ---- 建物 6,370（横）× 7,280（縦） 56コマ＝46.37㎡ ----
$OX = 1020   # 区画の西辺からの離れ（東は 1,025）
$OY = 600
$rooms = @(
 @(4550,0,6370,1820,   "浴　室 2.0帖`rUB1616", 8, $fWet),
 @(2730,0,4550,1820,   "洗面脱衣室・ランドリー`r2.0帖", 7, $fWet),
 @(1820,0,2730,910,    "パントリー`r0.5帖", 7, $fSto),
 @(4550,1820,6370,2730,"トイレ 1.0帖", 7, $fWet),
 @(4550,2730,6370,3640,"階段 1.0帖　UP →", 7, $fHall),
 @(5460,4550,6370,5460,"収納`r0.5帖", 7, $fSto),
 @(4550,5460,5460,6370,"ホール`r0.5帖", 7, $fHall),
 @(5460,5460,6370,6370,"SIC`r0.5帖", 7, $fSto),
 @(4550,6370,6370,7280,"玄　関 1.0帖", 8, $fDoma),
 @(0,4550,1820,7280,   "洋　室`r3.0帖`rデッキ直結", 9, $fRoom)
)
$furn = @(
 @(120,120,1010,770,   "冷", 8),
 @(1060,120,1760,770,  "カップ`rボード", 6),
 @(150,1680,2700,2330, "対面キッチン（南向き）", 6),
 @(600,2900,2100,3850, "ダイニング", 7),
 @(2100,4700,3150,5250,"テレビ", 7),
 @(2100,6100,3600,7000,"ソファ", 7)
)

# ---- 区画（右から4番目） ----
$Poly = @(0,0, 8415,0, 8415,18750, 0,20160, 0,0)
$Stalls = @(@(250,9450,'駐車③（縦列）2,500×5,000'), @(250,14650,'駐車① 2,500×5,000'), @(3100,13000,'駐車② 2,500×5,000'))
$Appr = @(5800,8790,7100,18900)

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.ScreenUpdating = $false
$wb = $xl.Workbooks.Open($book)
foreach ($w in @($wb.Worksheets)) { if ($w.Name -like '*6370*') { $w.Delete() } }
$ws = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item(2))
$ws.Name = '配置図（1階）(6370×7280案)'

$ws.Columns("A:T").ColumnWidth = 10
$cw = $ws.Columns("A").Width
$ws.Columns("A:T").ColumnWidth = (10 * 54 / $cw)
$ws.Rows("1:1").RowHeight = 120
$ws.Rows("2:34").RowHeight = 54
$S = 54.0 / 910.0
$L0 = $ws.Range("C2").Left
$T0 = $ws.Range("C2").Top

Add-Txt $ws $L0 6 980 24 '配 置 図（1 階）　修正案を 建物 6,370 × 7,280 に組み替え ×【右から4番目の区画】　46.37 ㎡（14.0 坪）＝ 56 コマ（面積は据置）' 12 $true -4131 1 $cTxt | Out-Null
Add-Txt $ws $L0 32 1000 28 ("1マス＝910mm（1コマ）＝54pt。Alt キーを押しながらドラッグするとマス目に吸着します。`r間口を 7,280→6,370 に縮め、奥行を 6,370→7,280 に伸ばした版。建物の両脇が 568／567 → " + '約1,020／1,025 に広がります。') 8 $false -4131 1 $cGray | Out-Null

# 区画境界・道路
for ($i=0; $i -lt 4; $i++) {
  Add-Ln $ws ($L0+$S*$Poly[$i*2]) ($T0+$S*$Poly[$i*2+1]) ($L0+$S*$Poly[$i*2+2]) ($T0+$S*$Poly[$i*2+3]) $cWallL 1.75 5 | Out-Null
}
Add-Ln $ws $L0 ($T0+$S*21230) ($L0+$S*9000) ($T0+$S*19650) $cDimL 1 5 | Out-Null
Add-Txt $ws ($L0+$S*1900) ($T0+$S*20150) 240 16 '前 面 道 路（東南東側）' 8 $false -4131 1 $cGray | Out-Null
Add-Box $ws ($L0+$S*$OX) $T0 ($S*6370) ($S*600) $fPink $cFurnL 0.5 '後退 600（犬走り／西北西側）' 7 0 0 | Out-Null

# 駐車・アプローチ
foreach ($p in $Stalls) {
  Add-Box $ws ($L0+$S*$p[0]) ($T0+$S*$p[1]) ($S*2500) ($S*5000) $fPark $cFurnL 0.75 '' 0 4 0 | Out-Null
  Add-Box $ws ($L0+$S*($p[0]+375)) ($T0+$S*($p[1]+200)) ($S*1750) ($S*4600) $fWhite $cFurnL 0.75 '' 0 0 1 | Out-Null
  Add-Box $ws ($L0+$S*($p[0]+600)) ($T0+$S*($p[1]+1150)) ($S*1300) ($S*2250) -1 $cFurnL 0.5 '' 0 0 1 | Out-Null
  Add-Txt $ws ($L0+$S*$p[0]+2) ($T0+$S*$p[1]) 20 ($S*5000) $p[2] 7 $false -4108 2 $cGray | Out-Null
}
Add-Box $ws ($L0+$S*$Appr[0]) ($T0+$S*$Appr[1]) ($S*($Appr[2]-$Appr[0])) ($S*($Appr[3]-$Appr[1])) $fAppr $cFurnL 0.5 '' 0 0 0 | Out-Null
Add-Txt $ws ($L0+$S*$Appr[0]) ($T0+$S*($Appr[1]+250)) ($S*1300) 14 'アプローチ' 7 $false -4108 1 $cGray | Out-Null

# ポーチ（玄関の南）・デッキ（洋室の南）
Add-Box $ws ($L0+$S*($OX+3640)) ($T0+$S*($OY+7280)) ($S*2730) ($S*910) $fPorch $cFurnL 0.5 'ポーチ 2.48㎡' 7 0 0 | Out-Null
Add-Box $ws ($L0+$S*$OX) ($T0+$S*($OY+7280)) ($S*1820) ($S*1365) $fDeck $cFurnL 0.5 'ウッドデッキ 2.48㎡' 7 0 0 | Out-Null

# 建物
Add-Box $ws ($L0+$S*$OX) ($T0+$S*$OY) ($S*6370) ($S*7280) $fLdk -1 0 '' 8 0 0 | Out-Null
foreach ($r in $rooms) {
  Add-Box $ws ($L0+$S*($OX+$r[0])) ($T0+$S*($OY+$r[1])) ($S*($r[2]-$r[0])) ($S*($r[3]-$r[1])) $r[6] $cRoomL 1 $r[4] $r[5] 0 0 | Out-Null
}
foreach ($x in @(4853,5156,5460,5763,6066)) {
  Add-Ln $ws ($L0+$S*($OX+$x)) ($T0+$S*($OY+2730)) ($L0+$S*($OX+$x)) ($T0+$S*($OY+3640)) $cFurnL 0.5 0 | Out-Null
}
foreach ($f in $furn) {
  Add-Box $ws ($L0+$S*($OX+$f[0])) ($T0+$S*($OY+$f[1])) ($S*($f[2]-$f[0])) ($S*($f[3]-$f[1])) $fWhite $cFurnL 0.5 $f[4] $f[5] 0 0 | Out-Null
}
Add-Txt $ws ($L0+$S*($OX+2500)) ($T0+$S*($OY+3050)) ($S*2400) 22 "Ｌ Ｄ Ｋ　16.3 帖" 11 $true -4108 1 $cTxt | Out-Null
Add-Box $ws ($L0+$S*$OX) ($T0+$S*$OY) ($S*6370) ($S*7280) -1 $cWallL 2.25 '' 8 0 0 | Out-Null

# 寸法
Add-Txt $ws $L0 ($T0-60) ($S*8415) 16 '8,415（区画の北辺）' 9 $false -4108 1 $cDimL | Out-Null
Add-Txt $ws ($L0+$S*$OX) ($T0-26) ($S*6370) 16 '6,370 ＝ 910×7（建物）' 8 $false -4108 1 $cDimL | Out-Null
Add-Txt $ws ($L0-34) ($T0-44) 90 16 '1,020' 7 $false -4108 1 $cDimL | Out-Null
Add-Txt $ws ($L0+$S*($OX+6370)-46) ($T0-44) 90 16 '1,025' 7 $false -4108 1 $cDimL | Out-Null
Add-Txt $ws ($L0-40) $T0 36 ($S*600) '600' 7 $false -4108 2 $cDimL | Out-Null
Add-Txt $ws ($L0-40) ($T0+$S*600) 36 ($S*7280) '7,280（建物）' 8 $false -4108 2 $cDimL | Out-Null
Add-Txt $ws ($L0-40) ($T0+$S*7880) 36 ($S*12280) '12,280（南の空き）' 8 $false -4108 2 $cDimL | Out-Null
Add-Txt $ws ($L0-84) $T0 36 ($S*20160) '20,160（区画 西辺）' 8 $false -4108 2 $cDimL | Out-Null
Add-Txt $ws ($L0+$S*8433) $T0 36 ($S*18750) '18,750（区画 東辺）' 8 $false -4108 2 $cDimL | Out-Null
Add-Txt $ws ($L0+$S*8477) ($T0+$S*7880) 36 ($S*10870) '10,870（南の空き）' 8 $false -4108 2 $cDimL | Out-Null

# 方位
$nx = $L0+$S*8415+118
$ny = $T0+$S*300
Add-Box $ws $nx $ny 40 40 -1 $cGray 1 '' 0 0 1 | Out-Null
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
Add-Txt $ws ($nx-46) ($ny+132) 165 100 "【この案のねらい】`r間口 7,280→6,370（▲910）`r奥行 6,370→7,280（＋910）`r面積は 56コマ＝46.37㎡ で不変`r両脇の空き 568/567 → 1,020/1,025`r（＋約450mmずつ広がる）" 7 $false -4131 1 $cGray | Out-Null

$wb.Save()
$wb.Close($false)
$xl.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
[GC]::Collect()
[GC]::WaitForPendingFinalizers()
Write-Output 'SHEET ADDED'
