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
$fBase  = Get-Rgb 250 248 243
$fRoom  = Get-Rgb 252 246 232
$fWet   = Get-Rgb 226 239 243
$fSto   = Get-Rgb 239 234 222
$fHall  = Get-Rgb 245 243 238
$fGeya  = Get-Rgb 234 230 222
$fPark  = Get-Rgb 245 244 241
$fWhite = Get-Rgb 255 255 255
$fPink  = Get-Rgb 246 238 242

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

# ============ 2階プラン定義 ============
# A) 第7版の2階（建物 7,280 × 6,370 ／ 2階 7,280 × 5,460 ・下屋は南の910帯）
$roomsA = @(
 @(0,0,2730,2730,      "子供室②`r4.5帖", 9, $fRoom),
 @(2730,0,4550,910,    "CL② 1.0帖", 7, $fSto),
 @(4550,0,6370,910,    "トイレ 1.0帖", 7, $fWet),
 @(6370,0,7280,910,    "収納`r0.5帖", 6, $fSto),
 @(2730,910,5460,1820, "廊　下 1.5帖", 7, $fHall),
 @(5460,910,6370,1820, "ホール`r0.5帖", 6, $fHall),
 @(6370,910,7280,2730, "", 7, $fHall),
 @(2730,1820,3640,3640,"廊下`r1.0帖", 7, $fHall),
 @(3640,1820,6370,2730,"WIC 1.5帖（寝室から出入り）", 7, $fSto),
 @(0,2730,2730,5460,   "子供室①`r4.5帖", 9, $fRoom),
 @(2730,3640,3640,5460,"CL①`r1.0帖", 7, $fSto),
 @(3640,2730,7280,5460,"", 9, $fRoom)
)
$furnA  = ,@(5300,3400,6700,5300,"ベッド", 7)
$lblA   = ,@(3800,4900,1300,"寝　室 6.0帖", 9)
$stairA = @{ X1=6370; X2=7280; Ymid=1820; Steps=@(1140,1367,1594); DnY=950; LblY=2100 }

# B) 6,370×7,280 案の2階（2階 5,460 × 7,280 ・下屋は西の910帯）
$roomsB = @(
 @(910,0,3640,2730,    "子供室②`r4.5帖", 9, $fRoom),
 @(3640,0,5460,910,    "トイレ 1.0帖", 7, $fWet),
 @(5460,0,6370,910,    "収納`r0.5帖", 6, $fSto),
 @(3640,910,5460,1820, "廊　下", 7, $fHall),
 @(5460,910,6370,1820, "ホール`r0.5帖", 6, $fHall),
 @(3640,1820,4550,3640,"廊下", 7, $fHall),
 @(4550,1820,5460,3640,"WIC`r1.0帖`r（寝室`rから）", 6, $fSto),
 @(5460,1820,6370,3640,"", 7, $fHall),
 @(910,2730,2730,3640, "CL② 1.0帖", 7, $fSto),
 @(2730,2730,3640,4550,"廊下", 7, $fHall),
 @(910,3640,2730,4550, "CL① 1.0帖", 7, $fSto),
 @(910,4550,3640,7280, "子供室①`r4.5帖", 9, $fRoom),
 @(3640,3640,6370,7280,"", 9, $fRoom)
)
$furnB  = ,@(4300,4300,5800,6600,"ベッド", 7)
$lblB   = ,@(3700,6900,1300,"寝　室 6.0帖", 9)
$stairB = @{ X1=5460; X2=6370; Ymid=2730; Steps=@(2047,2274,2501); DnY=1870; LblY=3000 }

$cfg = @(
 @{ Name='配置図（2階）'; After='配置図（2階）(6370×7280案)';
    OX=568; OY=600; W1=7280; D1=6370; W2=7280; D2=5460; GeyaMode='S';
    Rooms=$roomsA; Furn=$furnA; Lbl=$lblA; Stair=$stairA;
    Stalls=@(@(300,8400,'駐車③（縦列）'),@(300,13700,'駐車①'),@(3200,12800,'駐車②'));
    Appr=@(6300,7880,7600,18887); Porch=@(4550,6370,7280,7280); Deck=@(910,6370,2730,7735);
    Title='配 置 図（2 階）　第7版・風水配置 ×【右から4番目の区画】　2階 7,280 × 5,460 ＝ 48 コマ ＝ 39.75 ㎡（12.0 坪）';
    Note="1マス＝910mm（1コマ）＝54pt。Alt キーを押しながらドラッグするとマス目に吸着します。`r【絶対条件】寝室は 6.0帖（3,640×2,730）を下回らない／WIC は寝室から直接出入りする（2026-08-04 組み替え）。子供室①②には専用 CL①② 1.0帖。";
    Info="【2階の構成】`r寝室 6.0帖（3,640×2,730）※6帖以下禁止`rWIC 1.5帖 は寝室の北に直結`r（廊下からは入れない＝寝室専用）`r子供室①② 4.5帖（2,730角）に`r専用 CL①② 1.0帖ずつ`rトイレは紙面の上＝北〜北西`r（1階の洗面・浴室の真上＝配管）`r階段は1階の直線部の東端で北へ`r折れた先（踊り場＋最後の3段）`r上り切りはホール（0.5帖）`r収納合計 4.0帖`r（CL①1.0＋CL②1.0＋WIC1.5＋収納0.5）";
    DimS='7,280 ＝ 910×8（2階）'; DimD='5,460（2階）' },
 @{ Name='配置図（2階）(6370×7280案)'; After='配置図（1階）(6370×7280案)';
    OX=1020; OY=600; W1=6370; D1=7280; W2=5460; D2=7280; GeyaMode='W';
    Rooms=$roomsB; Furn=$furnB; Lbl=$lblB; Stair=$stairB;
    Stalls=@(@(250,9450,'駐車③（縦列）'),@(250,14650,'駐車①'),@(3100,13000,'駐車②'));
    Appr=@(5800,8790,7100,18900); Porch=@(3640,7280,6370,8190); Deck=@(0,7280,1820,8645);
    Title='配 置 図（2 階）　建物 6,370 × 7,280 案　2階 5,460 × 7,280 ＝ 48 コマ ＝ 39.75 ㎡（12.0 坪）';
    Note="1マス＝910mm（1コマ）＝54pt。3枚目「配置図（1階）(6370×7280案)」に対応する2階です。`r【絶対条件】寝室は 6.0帖（2,730×3,640）を下回らない／WIC は寝室から直接出入りする。2階は西端 910 を下屋にして 5,460×7,280（6列×8行）。太点線＝1階の外形。";
    Info="【2階の構成】`r寝室 6.0帖（2,730×3,640）※6帖以下禁止`rWIC 1.0帖 は寝室の北に直結`r（廊下からは入れない＝寝室専用）`r※この外形では 1.0帖 が上限`r子供室①② 4.5帖（2,730角）に`r専用 CL①② 1.0帖ずつ`rトイレは紙面の上＝北〜北西`r（1階の洗面・浴室の真上＝配管）`r階段は1階の直線部の東端で北へ`r折れた先（踊り場＋最後の3段）`r上り切りはホール（0.5帖）`r収納合計 3.5帖`r（CL①1.0＋CL②1.0＋WIC1.0＋収納0.5）";
    DimS='5,460 ＝ 910×6（2階）'; DimD='7,280（2階・1階と同じ）' }
)

$Poly = @(0,0, 8415,0, 8415,18750, 0,20160, 0,0)

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.ScreenUpdating = $false
$wb = $xl.Workbooks.Open($book)
if ($wb.ReadOnly) { throw 'workbook opened READ-ONLY (別プロセスがロック中)' }

foreach ($cf in $cfg) {
  foreach ($w in @($wb.Worksheets)) { if ($w.Name -eq $cf.Name) { $w.Delete() } }
  $anchor = $null
  foreach ($w in @($wb.Worksheets)) { if ($w.Name -eq $cf.After) { $anchor = $w } }
  if ($anchor -eq $null) { throw ('anchor not found: ' + $cf.After) }
  $ws = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $anchor)
  $ws.Name = $cf.Name

  $ws.Columns("A:T").ColumnWidth = 10
  $cw = $ws.Columns("A").Width
  $ws.Columns("A:T").ColumnWidth = (10 * 54 / $cw)
  $ws.Rows("1:1").RowHeight = 120
  $ws.Rows("2:34").RowHeight = 54
  $S = 54.0 / 910.0
  $L0 = $ws.Range("C2").Left
  $T0 = $ws.Range("C2").Top
  $OX = $cf.OX
  $OY = $cf.OY

  Add-Txt $ws $L0 6 1010 24 $cf.Title 12 $true -4131 1 $cTxt | Out-Null
  Add-Txt $ws $L0 32 1010 28 $cf.Note 8 $false -4131 1 $cGray | Out-Null

  for ($i=0; $i -lt 4; $i++) {
    Add-Ln $ws ($L0+$S*$Poly[$i*2]) ($T0+$S*$Poly[$i*2+1]) ($L0+$S*$Poly[$i*2+2]) ($T0+$S*$Poly[$i*2+3]) $cWallL 1.75 5 | Out-Null
  }
  Add-Ln $ws $L0 ($T0+$S*21230) ($L0+$S*9000) ($T0+$S*19650) $cDimL 1 5 | Out-Null
  Add-Txt $ws ($L0+$S*1900) ($T0+$S*20150) 240 16 '前 面 道 路（東南東側）' 8 $false -4131 1 $cGray | Out-Null
  Add-Box $ws ($L0+$S*$OX) $T0 ($S*$cf.W1) ($S*600) $fPink $cGhost 0.5 '後退 600（犬走り／西北西側）' 7 0 0 $cGhost | Out-Null

  foreach ($p in $cf.Stalls) {
    Add-Box $ws ($L0+$S*$p[0]) ($T0+$S*$p[1]) ($S*2500) ($S*5000) $fPark $cGhost 0.5 '' 0 4 0 $cGhost | Out-Null
    Add-Txt $ws ($L0+$S*$p[0]+2) ($T0+$S*$p[1]) 20 ($S*5000) $p[2] 7 $false -4108 2 $cGhost | Out-Null
  }
  $ap = $cf.Appr
  Add-Box $ws ($L0+$S*$ap[0]) ($T0+$S*$ap[1]) ($S*($ap[2]-$ap[0])) ($S*($ap[3]-$ap[1])) $fPark $cGhost 0.5 '' 0 0 0 $cGhost | Out-Null
  Add-Txt $ws ($L0+$S*$ap[0]) ($T0+$S*($ap[1]+250)) ($S*($ap[2]-$ap[0])) 14 'アプローチ' 7 $false -4108 1 $cGhost | Out-Null
  $po = $cf.Porch
  Add-Box $ws ($L0+$S*($OX+$po[0])) ($T0+$S*($OY+$po[1])) ($S*($po[2]-$po[0])) ($S*($po[3]-$po[1])) $fPark $cGhost 0.5 'ポーチ（1階）' 7 0 0 $cGhost | Out-Null
  $dk = $cf.Deck
  Add-Box $ws ($L0+$S*($OX+$dk[0])) ($T0+$S*($OY+$dk[1])) ($S*($dk[2]-$dk[0])) ($S*($dk[3]-$dk[1])) $fPark $cGhost 0.5 'デッキ（1階）' 7 0 0 $cGhost | Out-Null

  # 下屋
  if ($cf.GeyaMode -eq 'S') {
    Add-Box $ws ($L0+$S*$OX) ($T0+$S*($OY+$cf.D2)) ($S*$cf.W1) ($S*910) $fGeya $cGhost 0.75 '下 屋（1階のみ・洋室／LDK／玄関の上）　7,280 × 910' 7 0 0 $cGray | Out-Null
  } else {
    Add-Box $ws ($L0+$S*$OX) ($T0+$S*$OY) ($S*910) ($S*$cf.D1) $fGeya $cGhost 0.75 '' 0 0 0 $cGray | Out-Null
    Add-Txt $ws ($L0+$S*$OX) ($T0+$S*($OY+3000)) ($S*910) ($S*1200) "下 屋`r（1階のみ）`r910 × 7,280`r洋室・LDK`rキッチンの上" 7 $false -4108 1 $cGray | Out-Null
  }

  # 2階本体
  $bx = 0
  if ($cf.GeyaMode -eq 'W') { $bx = 910 }
  Add-Box $ws ($L0+$S*($OX+$bx)) ($T0+$S*$OY) ($S*$cf.W2) ($S*$cf.D2) $fBase -1 0 '' 8 0 0 $cTxt | Out-Null
  foreach ($r in $cf.Rooms) {
    Add-Box $ws ($L0+$S*($OX+$r[0])) ($T0+$S*($OY+$r[1])) ($S*($r[2]-$r[0])) ($S*($r[3]-$r[1])) $r[6] $cRoomL 1 $r[4] $r[5] 0 0 $cTxt | Out-Null
  }
  foreach ($f in $cf.Furn) {
    Add-Box $ws ($L0+$S*($OX+$f[0])) ($T0+$S*($OY+$f[1])) ($S*($f[2]-$f[0])) ($S*($f[3]-$f[1])) $fWhite $cFurnL 0.5 $f[4] $f[5] 0 0 $cTxt | Out-Null
  }
  foreach ($b in $cf.Lbl) {
    Add-Txt $ws ($L0+$S*($OX+$b[0])) ($T0+$S*($OY+$b[1])) ($S*$b[2]) 22 $b[3] $b[4] $false -4108 1 $cTxt | Out-Null
  }
  # 階段：踊り場と最後の3段
  $st = $cf.Stair
  foreach ($y in $st.Steps) {
    Add-Ln $ws ($L0+$S*($OX+$st.X1)) ($T0+$S*($OY+$y)) ($L0+$S*($OX+$st.X2)) ($T0+$S*($OY+$y)) $cFurnL 0.5 0 | Out-Null
  }
  Add-Ln $ws ($L0+$S*($OX+$st.X1)) ($T0+$S*($OY+$st.Ymid)) ($L0+$S*($OX+$st.X2)) ($T0+$S*($OY+$st.Ymid)) $cRoomL 0.75 0 | Out-Null
  Add-Txt $ws ($L0+$S*($OX+$st.X1)) ($T0+$S*($OY+$st.DnY)) ($S*910) 14 '↓ DN' 6 $false -4108 1 $cGray | Out-Null
  Add-Txt $ws ($L0+$S*($OX+$st.X1)) ($T0+$S*($OY+$st.LblY)) ($S*910) 26 "階段 1.0帖`r（踊り場）" 6 $false -4108 1 $cTxt | Out-Null

  # 外形（1階＝太点線／2階＝実線）
  Add-Box $ws ($L0+$S*$OX) ($T0+$S*$OY) ($S*$cf.W1) ($S*$cf.D1) -1 $cWallL 2.25 '' 8 4 0 $cTxt | Out-Null
  Add-Box $ws ($L0+$S*($OX+$bx)) ($T0+$S*$OY) ($S*$cf.W2) ($S*$cf.D2) -1 $cWallL 2.25 '' 8 0 0 $cTxt | Out-Null

  # 寸法
  Add-Txt $ws $L0 ($T0-60) ($S*8415) 16 '8,415（区画の北辺）' 9 $false -4108 1 $cDimL | Out-Null
  Add-Txt $ws ($L0+$S*($OX+$bx)) ($T0-26) ($S*$cf.W2) 16 $cf.DimS 8 $false -4108 1 $cDimL | Out-Null
  Add-Txt $ws ($L0-40) ($T0+$S*600) 36 ($S*$cf.D2) $cf.DimD 8 $false -4108 2 $cDimL | Out-Null
  Add-Txt $ws ($L0-84) $T0 36 ($S*20160) '20,160（区画 西辺）' 8 $false -4108 2 $cDimL | Out-Null
  Add-Txt $ws ($L0+$S*8433) $T0 36 ($S*18750) '18,750（区画 東辺）' 8 $false -4108 2 $cDimL | Out-Null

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
  Add-Txt $ws ($nx-46) ($ny+132) 175 190 $cf.Info 7 $false -4131 1 $cGray | Out-Null
}

$wb.Save()
$wb.Close($false)
$xl.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
[GC]::Collect()
[GC]::WaitForPendingFinalizers()
Write-Output 'BOTH 2F SHEETS REBUILT'
