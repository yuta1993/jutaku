$ErrorActionPreference = 'Stop'

# =====================================================================
#  住宅プラン 26.8坪案 第7版（風水配置 × 右から4番目の区画）Excel 編集用
#  シート構成： 配置図（1階） / 配置図（2階） / メモ
#  1マス（セル）＝ 910mm ＝ 54pt。Alt ドラッグでマス目に吸着する。
# =====================================================================
$out = 'C:\Users\nago-y\Desktop\claude-pj\jutaku\madori\間取り図_26.8坪案_v7_編集用.xlsx'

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
$fGeya  = Get-Rgb 242 239 232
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

# ---------- 第7版・風水配置 の間取り（建物ローカル座標） ----------
$rooms1 = @(
 @(5460,0,7280,1820,   "浴　室 2.0帖`rUB1616", 8, $fWet),
 @(4550,0,5460,1820,   "洗面`r脱衣室`r1.0帖", 7, $fWet),
 @(3640,0,4550,1820,   "トイレ`r1.0帖", 7, $fWet),
 @(910,0,2730,910,     "パントリー 1.0帖", 7, $fSto),
 @(3640,1820,5460,2730,"廊　下 1.0帖", 7, $fHall),
 @(5460,1820,7280,2730,"階段 1.0帖　UP →", 7, $fHall),
 @(0,4550,2730,6370,   "洋　室 3.0帖`rデッキ直結・南向き", 9, $fRoom),
 @(5460,4550,6370,5460,"ホール`r0.5帖", 7, $fHall),
 @(6370,4550,7280,5460,"SIC`r0.5帖", 7, $fSto),
 @(5460,5460,7280,6370,"玄　関 1.0帖", 8, $fDoma)
)
$furn1 = @(
 @(1900,700,2550,3250, "対面`rキッチン`r東向き", 6),
 @(120,120,1010,1000,  "冷", 8),
 @(120,1060,770,2900,  "カップ`rボード", 6),
 @(2900,2900,4400,3850,"ダイニング", 7),
 @(3000,4700,4500,5600,"ソファ", 7)
)
$rooms2 = @(
 @(0,0,2730,2730,      "子供室②`r4.5帖", 9, $fRoom),
 @(2730,0,3640,1820,   "CL②`r1.0帖", 7, $fSto),
 @(3640,0,4550,1820,   "トイレ`r1.0帖", 7, $fWet),
 @(4550,0,7280,910,    "WIC 1.5帖", 7, $fSto),
 @(4550,910,5460,2730, "廊下", 7, $fHall),
 @(2730,1820,4550,2730,"廊　下", 7, $fHall),
 @(5460,910,6370,2730, "ホール`r1.0帖", 7, $fHall),
 @(6370,910,7280,2730, "階段`r1.0帖`rDN", 7, $fHall),
 @(2730,2730,3640,3640,"廊下", 7, $fHall),
 @(0,2730,2730,5460,   "子供室①`r4.5帖", 9, $fRoom),
 @(2730,3640,3640,5460,"CL①`r1.0帖", 7, $fSto),
 @(3640,2730,7280,5460,"寝　室`r6.0帖", 10, $fRoom)
)

function Draw-Floor1($ws,$L0,$T0,$S,$ox,$oy) {
  Add-Box $ws ($L0+$S*$ox) ($T0+$S*$oy) ($S*7280) ($S*6370) $fLdk -1 0 '' 8 0 0 | Out-Null
  foreach ($r in $rooms1) {
    Add-Box $ws ($L0+$S*($ox+$r[0])) ($T0+$S*($oy+$r[1])) ($S*($r[2]-$r[0])) ($S*($r[3]-$r[1])) $r[6] $cRoomL 1 $r[4] $r[5] 0 0 | Out-Null
  }
  foreach ($x in @(5763,6066,6370,6673,6976)) {
    Add-Ln $ws ($L0+$S*($ox+$x)) ($T0+$S*($oy+1820)) ($L0+$S*($ox+$x)) ($T0+$S*($oy+2730)) $cFurnL 0.5 0 | Out-Null
  }
  foreach ($f in $furn1) {
    Add-Box $ws ($L0+$S*($ox+$f[0])) ($T0+$S*($oy+$f[1])) ($S*($f[2]-$f[0])) ($S*($f[3]-$f[1])) $fWhite $cFurnL 0.5 $f[4] $f[5] 0 0 | Out-Null
  }
  Add-Txt $ws ($L0+$S*($ox+200)) ($T0+$S*($oy+3250)) ($S*2500) 22 "Ｌ Ｄ Ｋ　16.3 帖" 11 $true -4108 1 $cTxt | Out-Null
  Add-Box $ws ($L0+$S*$ox) ($T0+$S*$oy) ($S*7280) ($S*6370) -1 $cWallL 2.25 '' 8 0 0 | Out-Null
}
function Draw-Floor2($ws,$L0,$T0,$S,$ox,$oy) {
  Add-Box $ws ($L0+$S*$ox) ($T0+$S*($oy+5460)) ($S*7280) ($S*910) $fGeya $cFurnL 0.75 '下 屋（1階のみ・洋室／LDK／玄関の上）　7,280 × 910' 7 4 0 | Out-Null
  Add-Box $ws ($L0+$S*$ox) ($T0+$S*$oy) ($S*7280) ($S*5460) $fLdk -1 0 '' 8 0 0 | Out-Null
  foreach ($r in $rooms2) {
    Add-Box $ws ($L0+$S*($ox+$r[0])) ($T0+$S*($oy+$r[1])) ($S*($r[2]-$r[0])) ($S*($r[3]-$r[1])) $r[6] $cRoomL 1 $r[4] $r[5] 0 0 | Out-Null
  }
  Add-Ln $ws ($L0+$S*($ox+6370)) ($T0+$S*($oy+1820)) ($L0+$S*($ox+7280)) ($T0+$S*($oy+1820)) $cFurnL 0.5 0 | Out-Null
  foreach ($y in @(1214,1517)) {
    Add-Ln $ws ($L0+$S*($ox+6370)) ($T0+$S*($oy+$y)) ($L0+$S*($ox+7280)) ($T0+$S*($oy+$y)) $cFurnL 0.5 0 | Out-Null
  }
  Add-Box $ws ($L0+$S*($ox+3800)) ($T0+$S*($oy+3050)) ($S*1400) ($S*1900) $fWhite $cFurnL 0.5 'ベッド' 7 0 0 | Out-Null
  Add-Box $ws ($L0+$S*$ox) ($T0+$S*$oy) ($S*7280) ($S*5460) -1 $cWallL 2.25 '' 8 0 0 | Out-Null
}

# ---------- 敷地（右から4番目の区画）・外構 ----------
$lot = @{
  Label='右から4番目の区画';
  Poly=@(0,0, 8415,0, 8415,18750, 0,20160, 0,0);
  W=8415; WTx='8,415'; DepW=20160; DepWTx='20,160'; DepE=18750; DepETx='18,750';
  Ox=568; WestTx='568'; EastTx='567'; SouthWTx='13,190'; SouthETx='11,780';
  Stalls=@(@(300,8400,'駐車③ 縦列'), @(300,13700,'駐車① 2,500×5,000'), @(3200,12800,'駐車② 2,500×5,000'));
  Appr=@(6300,7880,7600,18887); Road=@(0,21230,9000,19650); RoadTx=@(1900,20150);
  Note='玄関が紙面の右（南東）なので、アプローチは玄関の真下（東寄り）。駐車は西側に縦列2台＋中央1台。間口が狭く建物の両脇は 568／567。'
}
function Draw-Site($ws,$L0,$T0,$S) {
  $bx = $lot.Poly
  $n = ($bx.Count / 2) - 1
  for ($i=0; $i -lt $n; $i++) {
    Add-Ln $ws ($L0+$S*$bx[$i*2]) ($T0+$S*$bx[$i*2+1]) ($L0+$S*$bx[$i*2+2]) ($T0+$S*$bx[$i*2+3]) $cWallL 1.75 5 | Out-Null
  }
  Add-Ln $ws ($L0+$S*$lot.Road[0]) ($T0+$S*$lot.Road[1]) ($L0+$S*$lot.Road[2]) ($T0+$S*$lot.Road[3]) $cDimL 1 5 | Out-Null
  Add-Txt $ws ($L0+$S*$lot.RoadTx[0]) ($T0+$S*$lot.RoadTx[1]) 240 16 '前 面 道 路（東南東側）' 8 $false -4131 1 $cGray | Out-Null
  Add-Box $ws ($L0+$S*$lot.Ox) $T0 ($S*7280) ($S*600) $fPink $cFurnL 0.5 '後退 600（犬走り／西北西側）' 7 0 0 | Out-Null
  foreach ($p in $lot.Stalls) {
    Add-Box $ws ($L0+$S*$p[0]) ($T0+$S*$p[1]) ($S*2500) ($S*5000) $fPark $cFurnL 0.75 '' 0 4 0 | Out-Null
    Add-Box $ws ($L0+$S*($p[0]+375)) ($T0+$S*($p[1]+200)) ($S*1750) ($S*4600) $fWhite $cFurnL 0.75 '' 0 0 1 | Out-Null
    Add-Box $ws ($L0+$S*($p[0]+600)) ($T0+$S*($p[1]+1150)) ($S*1300) ($S*2250) -1 $cFurnL 0.5 '' 0 0 1 | Out-Null
    Add-Txt $ws ($L0+$S*$p[0]-16) ($T0+$S*($p[1]-330)) ($S*2500+32) 14 $p[2] 7 $false -4108 1 $cGray | Out-Null
  }
  $a = $lot.Appr
  Add-Box $ws ($L0+$S*$a[0]) ($T0+$S*$a[1]) ($S*($a[2]-$a[0])) ($S*($a[3]-$a[1])) $fAppr $cFurnL 0.5 '' 0 0 0 | Out-Null
  Add-Txt $ws ($L0+$S*$a[0]-20) ($T0+$S*($a[3]+140)) ($S*($a[2]-$a[0])+40) 14 'アプローチ' 7 $false -4108 1 $cGray | Out-Null
  # ポーチ＝玄関（東）の南／デッキ＝洋室（西）の南
  Add-Box $ws ($L0+$S*($lot.Ox+4550)) ($T0+$S*6970) ($S*2730) ($S*910) $fPorch $cFurnL 0.5 'ポーチ 2.48㎡' 7 0 0 | Out-Null
  Add-Box $ws ($L0+$S*($lot.Ox+910)) ($T0+$S*6970) ($S*1820) ($S*1365) $fDeck $cFurnL 0.5 'ウッドデッキ 2.48㎡' 7 0 0 | Out-Null
}
function Draw-Dims($ws,$L0,$T0,$S,$isF2) {
  Add-Txt $ws $L0 ($T0-60) ($S*$lot.W) 16 ($lot.WTx + '（区画の北辺）') 9 $false -4108 1 $cDimL | Out-Null
  Add-Txt $ws ($L0+$S*$lot.Ox) ($T0-26) ($S*7280) 16 '7,280 ＝ 910×8（建物）' 8 $false -4108 1 $cDimL | Out-Null
  Add-Txt $ws ($L0-34) ($T0-44) 68 16 $lot.WestTx 7 $false -4108 1 $cDimL | Out-Null
  Add-Txt $ws ($L0+$S*($lot.Ox+7280)-34) ($T0-44) 68 16 $lot.EastTx 7 $false -4108 1 $cDimL | Out-Null
  if ($isF2 -eq 1) { $bh = 5460 } else { $bh = 6370 }
  $d = $lot.DepW
  Add-Txt $ws ($L0-40) $T0 36 ($S*600) '600' 7 $false -4108 2 $cDimL | Out-Null
  Add-Txt $ws ($L0-40) ($T0+$S*600) 36 ($S*$bh) ([string]$bh + '（建物）') 8 $false -4108 2 $cDimL | Out-Null
  Add-Txt $ws ($L0-40) ($T0+$S*6970) 36 ($S*($d-6970)) ($lot.SouthWTx + '（南の空き）') 8 $false -4108 2 $cDimL | Out-Null
  Add-Txt $ws ($L0-84) $T0 36 ($S*$d) ($lot.DepWTx + '（区画 西辺）') 8 $false -4108 2 $cDimL | Out-Null
  Add-Txt $ws ($L0+$S*$lot.W+18) $T0 36 ($S*$lot.DepE) ($lot.DepETx + '（区画 東辺）') 8 $false -4108 2 $cDimL | Out-Null
  Add-Txt $ws ($L0+$S*$lot.W+62) ($T0+$S*6970) 36 ($S*($lot.DepE-6970)) ($lot.SouthETx + '（南の空き）') 8 $false -4108 2 $cDimL | Out-Null
  $nx = $L0+$S*$lot.W+118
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
}

# =====================================================================
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.ScreenUpdating = $false
$wb = $xl.Workbooks.Add()
while ($wb.Worksheets.Count -lt 3) { $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item($wb.Worksheets.Count)) | Out-Null }
while ($wb.Worksheets.Count -gt 3) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
$wb.Worksheets.Item(1).Name = '配置図（1階）'
$wb.Worksheets.Item(2).Name = '配置図（2階）'
$wb.Worksheets.Item(3).Name = 'メモ'

for ($k=1; $k -le 2; $k++) {
  $ws = $wb.Worksheets.Item($k)
  $ws.Columns("A:T").ColumnWidth = 10
  $cw = $ws.Columns("A").Width
  $ws.Columns("A:T").ColumnWidth = (10 * 54 / $cw)
  $ws.Rows("1:1").RowHeight = 120
  $ws.Rows("2:32").RowHeight = 54
  $S = 54.0 / 910.0
  $L0 = $ws.Range("C2").Left
  $T0 = $ws.Range("C2").Top
  if ($k -eq 1) { $ttl = '配 置 図（1 階）' } else { $ttl = '配 置 図（2 階）' }
  Add-Txt $ws $L0 6 960 24 ($ttl + '　第7版・風水配置 ×【' + $lot.Label + '】敷地 163.7 ㎡（49.5 坪）　建物 7,280 × 6,370 ＝ 46.37 ㎡（14.0 坪）') 12 $true -4131 1 $cTxt | Out-Null
  Add-Txt $ws $L0 32 980 28 ("1マス＝910mm（1コマ）＝54pt。Alt キーを押しながらドラッグするとマス目に吸着します。`r水回り＝北〜北西／玄関＝南東（絶対条件）。" + $lot.Note) 8 $false -4131 1 $cGray | Out-Null
  Draw-Site $ws $L0 $T0 $S
  if ($k -eq 1) { Draw-Floor1 $ws $L0 $T0 $S $lot.Ox 600 } else { Draw-Floor2 $ws $L0 $T0 $S $lot.Ox 600 }
  Draw-Dims $ws $L0 $T0 $S ($k - 1)
}

$ws = $wb.Worksheets.Item(3)
$ws.Columns("A").ColumnWidth = 24
$ws.Columns("B").ColumnWidth = 20
$ws.Columns("C").ColumnWidth = 88
$ws.Cells.Item(1,1).Value2 = '住宅プラン 26.8坪案［第7版・風水配置］×【右から4番目の区画】　Excel 編集用'
$ws.Cells.Item(1,1).Font.Size = 14
$ws.Cells.Item(1,1).Font.Bold = $true
$ws.Cells.Item(2,1).Value2 = 'シート構成：配置図（1階）／配置図（2階）／メモ。敷地・外構と間取りを同じ縮尺で1枚に重ねています。出典：間取り図_26.8坪案_v7_配置図_印刷用.html'
$tbl = @(
 @(4,'面積','',''),
 @(5,'1階','46.37 ㎡（14.0坪）','7,280 × 6,370 ＝ 56 コマ（総矩形）'),
 @(6,'2階','39.75 ㎡（12.0坪）','7,280 × 5,460 ＝ 48 コマ（南 910 は下屋）'),
 @(7,'延べ床','86.12 ㎡（26.05坪）','104 コマ × 0.8281'),
 @(8,'＋ポーチ 2.48㎡','88.60 ㎡ ＝ 26.80 坪','デッキ 2.48㎡ は別途。第6版から坪数は変えていない'),
 @(9,'建蔽率 / 容積率','28.3% / 52.6%','限度 60% / 200%'),
 @(11,'方位','',''),
 @(12,'真北','紙面の上から時計回り 約68°','原図・区画図の方位記号を実測（67〜68°）'),
 @(13,'紙面の向き','上＝西北西／右＝北北東','下＝東南東／左＝南南西'),
 @(14,'絶対条件','水回り＝北西／玄関＝南東','第7版で達成。北西＝紙面の上（やや右）、南東＝紙面の下（やや左）'),
 @(16,'1階の部屋（風水配置）','',''),
 @(17,'浴室 UB1616','2.0 帖','紙面の上・右＝北。洗面脱衣の東'),
 @(18,'洗面脱衣室 / トイレ','1.0 / 1.0 帖','紙面の上・中央＝北〜北西。南側に廊下'),
 @(19,'キッチン','（LDK内）','紙面の上・左＝西〜北西。対面カウンターは東向き、背面に冷蔵庫＋カップボード'),
 @(20,'パントリー','1.0 帖','キッチンの北（910×1,820）'),
 @(21,'廊下','1.0 帖','水回りの南。トイレ・洗面・階段に接し、南はLDKへ開口'),
 @(22,'階段','1.0 帖','紙面の中央右＝東北東。L字（1階は上る直線部のみ・東端で北へ折れる）'),
 @(23,'LDK','16.3 帖','中央を東西に貫く。キッチン→ダイニング→リビング'),
 @(24,'洋室','3.0 帖','紙面の下・左＝南。ウッドデッキ直結'),
 @(25,'玄関 / ホール / SIC','1.0 / 0.5 / 0.5 帖','紙面の下・右＝南東。ポーチはその南'),
 @(27,'2階の部屋','',''),
 @(28,'子供室①','4.5 帖 ＋ CL① 1.0帖','2,730 角＋東隣に専用クローゼット'),
 @(29,'子供室②','4.5 帖 ＋ CL② 1.0帖','2,730 角＋東隣に専用クローゼット'),
 @(30,'寝室','6.0 帖','3,640×2,730。紙面の下・右'),
 @(31,'トイレ','1.0 帖','紙面の上・中央＝北西。1階トイレの真上＝配管がまとまる'),
 @(32,'WIC / ホール / 廊下','1.5 / 1.0 / 2.5 帖','WICは北〜北東。上り切りのホールから廊下へ'),
 @(33,'収納 合計','3.5 帖','CL①1.0＋CL②1.0＋WIC1.5'),
 @(35,'区画（敷地）','',''),
 @(36,'右から4番目','163.7 ㎡（49.5 坪）','北辺 8,415／西辺 20,160／東辺 18,750。前面道路は東南東側'),
 @(37,'建物の離れ','北600／西568／東567','間口が狭く、両脇は 568／567 しか残らない（犬走り600は不可）'),
 @(38,'南の空き','13,190（西）／11,780（東）','駐車は西側に縦列2台＋中央1台。アプローチは玄関の真下（東寄り）')
)
foreach ($t in $tbl) {
  $ws.Cells.Item($t[0],1).Value2 = $t[1]
  $ws.Cells.Item($t[0],2).Value2 = $t[2]
  $ws.Cells.Item($t[0],3).Value2 = $t[3]
  if ($t[2] -eq '') { $ws.Cells.Item($t[0],1).Font.Bold = $true }
}
$notes = @(
 @(40,'◆ 施主指定の絶対条件（改訂しても必ず守る）'),
 @(41,'　1. 子供室①②には必ず専用のクローゼットを付ける（共用の廊下収納で代用しない）'),
 @(42,'　2. 水回りは北西、玄関は南東（真方位で判断。紙面の上＝西北西／下＝東南東）'),
 @(43,'　3. 寸法は 910 の倍数を守る（外周は必須。内部間仕切りの 455 刻みは可）'),
 @(44,'　4. UB1616＝1,820角／トイレ＝910×1,365 以上／洗面脱衣＝1,820×910 以上'),
 @(45,'　5. 階段は「1階＝上る直線部のみ／曲がった先は2階に描く」で作図する'),
 @(47,'◆ この Excel の使い方'),
 @(48,'　・シートは「配置図（1階）」「配置図（2階）」の2枚。敷地・駐車・外構と間取りを同じ縮尺で重ねて描いています。'),
 @(49,'　・1マス（セル）＝910mm（1コマ）＝54pt。Alt キーを押しながら図形をドラッグ／リサイズするとマス目に吸着します。'),
 @(50,'　・部屋は「四角形＋文字」の1図形です。動かす・伸ばす・文字を書き換えるだけで間取りを検討できます。'),
 @(51,'　・面積の確認：図形の幅÷54＝コマ数。コマ数 × 0.8281 ＝ ㎡。1帖 ＝ 約2コマ。'),
 @(52,'　・車・ポーチ・デッキ・駐車マス・区画の境界線も図形なので、台数やサイズ、境界の位置を自由に変えられます。'),
 @(54,'◆ 注意'),
 @(55,'　本図は間取り・配置の当たりを取るための検討スケッチです。構造・階段の納まり・採光換気の法規チェック、'),
 @(56,'　境界の確定と外構（擁壁・高低差）は設計室での確認が必要です。区画形状は分譲図の 8,415・163.7㎡ から復元したものです。')
)
foreach ($n in $notes) {
  $ws.Cells.Item($n[0],1).Value2 = $n[1]
  if ($n[1].StartsWith('◆')) { $ws.Cells.Item($n[0],1).Font.Bold = $true }
}

$wb.Worksheets.Item(1).Activate()
$wb.SaveAs($out, 51)
$wb.Close($false)
$xl.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
[GC]::Collect()
[GC]::WaitForPendingFinalizers()
Write-Output 'SAVED v7 xlsx'
