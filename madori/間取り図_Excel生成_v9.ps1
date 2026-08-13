$ErrorActionPreference = 'Stop'
$out = 'C:\Users\nago-y\Desktop\claude-pj\jutaku\madori\間取り図_26.8坪案_v9_編集用.xlsx'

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

# ============ 第9版 = 間口 6,370 のまま L形（南東に玄関ウィング） ============
# 1F 本体 6,370 × 6,370（7列×7行＝49コマ）＋ 玄関ウィング 2,730 × 1,820（6コマ）＝ 55 コマ ＝ 45.55 m2
# 2F 6,370 × 6,370（7列×7行）＝ 49 コマ ＝ 40.58 m2 ／ ウィングの上は下屋
# 合計 104 コマ ＝ 86.12 m2 ＋ ポーチ 2.48 ＝ 88.60 m2 ＝ 26.80 坪（第7・8版と同じ）
$OX = 1022
$OY = 600

$rooms1 = @(
 @(0,0,910,1820,      "ト`rイ`rレ`r1.0帖", 6, $fWet),
 @(910,0,1820,910,    "パント`rリー0.5帖", 6, $fSto),
 @(910,910,1820,1820, "廊下`r0.5帖", 6, $fHall),
 @(1820,0,3640,1820,  "洗面脱衣室`rランドリー`r2.0帖", 7, $fWet),
 @(3640,0,5460,1820,  "浴室 UB1616`r2.0帖", 7, $fWet),
 @(5460,0,6370,1820,  "", 7, $fHall),
 @(0,4550,2730,6370,  "洋室 3.0帖`r（デッキ直結）", 8, $fRoom),
 @(3640,6370,5460,7280,"ホール 1.0帖", 7, $fHall),
 @(5460,6370,6370,7280,"収納`r0.5帖", 6, $fSto),
 @(3640,7280,4550,8190,"SIC`r0.5帖", 6, $fSto),
 @(4550,7280,6370,8190,"玄関土間 1.0帖", 7, $fHall)
)
$furn1 = @(
 @(1900,1870,2780,2520,"冷蔵庫", 6),
 @(2830,1870,3550,2520,"カップボード", 6),
 @(950,3430,3500,4080, "対面キッチン カウンター 2,550 × 650（南向き）", 7)
)
$lbl1 = @(
 @(4300,3250,2000,"L D K　14.8帖", 11),
 @(950,2900,1600,"キッチン", 8),
 @(2900,4150,1600,"ダイニング", 8),
 @(4300,5400,1600,"リビング", 8),
 @(4300,1900,2000,"階段 1.0帖（1階は直線部・上端で西へ折れる）", 6)
)

$rooms2 = @(
 @(0,0,2730,2730,     "子供室②`r4.5帖", 9, $fRoom),
 @(2730,0,4550,910,   "トイレ 1.0帖", 7, $fWet),
 @(4550,0,6370,910,   "", 7, $fHall),
 @(2730,910,3640,2730,"廊`r下", 7, $fHall),
 @(3640,910,4550,1820,"廊下", 6, $fHall),
 @(4550,910,5460,1820,"ホール`r0.5帖", 6, $fHall),
 @(5460,910,6370,1820,"収納`r0.5帖", 6, $fSto),
 @(3640,1820,6370,2730,"WIC 1.5帖（寝室から出入り）", 7, $fSto),
 @(0,2730,1820,3640,  "CL② 1.0帖", 7, $fSto),
 @(1820,2730,3640,3640,"廊　下", 7, $fHall),
 @(2730,3640,3640,4550,"廊下", 6, $fHall),
 @(0,3640,2730,6370, "子供室①`r4.5帖", 9, $fRoom),
 @(2730,4550,3640,6370,"CL①`r1.0帖", 6, $fSto),
 @(3640,2730,6370,6370,"", 9, $fRoom)
)
$furn2 = ,@(4400,4300,5800,6250,"ベッド", 7)
$lbl2 = @(
 @(3700,3050,2600,"寝　室 6.0帖（2,730 × 3,640）", 9),
 @(4550,120,1820,"階段 1.0帖（踊り場＋最後の3段）", 6)
)

$cfg = @(
 @{ Name='配置図（1階）'; Floor=1; Rooms=$rooms1; Furn=$furn1; Lbl=$lbl1;
    Title='配 置 図（1 階）　第9版＝間口 6,370 の L形 ×【右から4番目の区画】　1階 49＋6 ＝ 55 コマ ＝ 45.55 m2（13.8 坪）';
    Note="1マス＝910mm（1コマ）＝54pt。Alt キーを押しながらドラッグするとマス目に吸着します。`r間口 6,370 を保ったまま正方形をやめた版＝本体 6,370×6,370 ＋ 南東に玄関ウィング 2,730×1,820 が張り出す L形（外形 6,370 × 8,190）。水回りは紙面の上＝北〜北西、玄関はウィング＝南東。";
    Info="【第9版のねらい】`r間口 6,370 を死守しつつ`r正方形をやめる → 2階が7列使える`r→ 寝室の北に 2,730×910 の`r帯が丸ごと空くので WIC 1.5帖 が`r**きれいな長方形**で取れる`r（第8版は L形3コマだった）`r`r外形 6,370 × 8,190（1:1.29）`r本体 6,370×6,370 ＋ 玄関ウィング`r建物の両脇は各 1,022`r`r【1階の構成】`r北の帯（r1-r2）に水回りを集約`r浴室 2.0帖／洗面脱衣・ランドリー`r2.0帖／トイレ 1.0帖（北西）`r廊下 0.5帖 がトイレ・パントリー`r・洗面に接する`rキッチンは西〜北西・南向き対面`r階段は 910×1,820 の直線部のみ`r（上端で西へ折れ、先は2階）`r洋室 3.0帖＝紙面左下＝南〜南西`rデッキ直結`r玄関ウィング＝南東`r（土間1.0／SIC0.5／ホール1.0`r　／収納0.5）`rLDK 29 コマ＝14.8帖";
    DimS='6,370 ＝ 910×7'; DimD='8,190（本体 6,370 ＋ ウィング 1,820）' },
 @{ Name='配置図（2階）'; Floor=2; Rooms=$rooms2; Furn=$furn2; Lbl=$lbl2;
    Title='配 置 図（2 階）　第9版　2階 6,370 × 6,370 ＝ 49 コマ ＝ 40.58 m2（12.3 坪）';
    Note="1マス＝910mm（1コマ）＝54pt。太点線＝1階の外形（南東のウィングは下屋）。`r【絶対条件】寝室 6.0帖（2,730×3,640）／WIC 1.5帖（2,730×910）は寝室からのみ出入り／子供室①②に専用 CL①② 1.0帖。";
    Info="【2階の構成】`r7列使えるので寝室の北の帯を`rWIC が丸ごと使える`r`r寝室 6.0帖（2,730×3,640）`rWIC 1.5帖（2,730×910・長方形）`r寝室からのみ出入り`r（北は廊下・ホール・収納だが`r　開口は設けない＝寝室専用）`r`r子供室①② 4.5帖（2,730角）`rCL② 1.0帖＝北から②へ`rCL① 1.0帖＝東から①へ`r`rトイレ 1.0帖＝紙面の上＝北`r（1階 洗面脱衣室の真上＝配管）`r収納 0.5帖 はホールから`r`r階段は1階の直線部の上端で`r西へ折れた先（踊り場＋最後の`r3段）。上り切りはホール 0.5帖`r`r廊下 3.0帖（6コマ）`r収納合計 4.0帖`r（CL①1.0＋CL②1.0`r　＋WIC1.5＋収納0.5）";
    DimS='6,370 ＝ 910×7（2階）'; DimD='6,370 ＝ 910×7（2階）' }
)

$Poly = @(0,0, 8415,0, 8415,18750, 0,20160, 0,0)
$Stalls = @(@(300,9800,'駐車③（縦列）'),@(300,15000,'駐車①'),@(3100,13300,'駐車②'))
# 1階の外形（L形・局所座標）
$Edge = @(@(0,0,6370,0),@(6370,0,6370,8190),@(6370,8190,3640,8190),@(3640,8190,3640,6370),@(3640,6370,0,6370),@(0,6370,0,0))

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.ScreenUpdating = $false
$wb = $xl.Workbooks.Add()
while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }

$idx = 0
foreach ($cf in $cfg) {
  $idx = $idx + 1
  if ($idx -eq 1) { $ws = $wb.Worksheets.Item(1) } else { $ws = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item($wb.Worksheets.Count)) }
  $ws.Name = $cf.Name

  $ws.Columns("A:T").ColumnWidth = 10
  $cw = $ws.Columns("A").Width
  $ws.Columns("A:T").ColumnWidth = (10 * 54 / $cw)
  $ws.Rows("1:1").RowHeight = 120
  $ws.Rows("2:36").RowHeight = 54
  $S = 54.0 / 910.0
  $L0 = $ws.Range("C2").Left
  $T0 = $ws.Range("C2").Top

  Add-Txt $ws $L0 6 1010 24 $cf.Title 12 $true -4131 1 $cTxt | Out-Null
  Add-Txt $ws $L0 32 1010 28 $cf.Note 8 $false -4131 1 $cGray | Out-Null

  for ($i=0; $i -lt 4; $i++) {
    Add-Ln $ws ($L0+$S*$Poly[$i*2]) ($T0+$S*$Poly[$i*2+1]) ($L0+$S*$Poly[$i*2+2]) ($T0+$S*$Poly[$i*2+3]) $cWallL 1.75 5 | Out-Null
  }
  Add-Ln $ws $L0 ($T0+$S*21230) ($L0+$S*9000) ($T0+$S*19650) $cDimL 1 5 | Out-Null
  Add-Txt $ws ($L0+$S*1900) ($T0+$S*20150) 240 16 '前 面 道 路（東南東側）' 8 $false -4131 1 $cGray | Out-Null
  Add-Box $ws ($L0+$S*$OX) $T0 ($S*6370) ($S*600) $fPink $cGhost 0.5 '後退 600（犬走り／西北西側）' 7 0 0 $cGhost | Out-Null

  foreach ($p in $Stalls) {
    Add-Box $ws ($L0+$S*$p[0]) ($T0+$S*$p[1]) ($S*2500) ($S*5000) $fPark $cGhost 0.5 '' 0 4 0 $cGhost | Out-Null
    Add-Txt $ws ($L0+$S*$p[0]+2) ($T0+$S*$p[1]) 20 ($S*5000) $p[2] 7 $false -4108 2 $cGhost | Out-Null
  }
  Add-Box $ws ($L0+$S*6150) ($T0+$S*10700) ($S*1250) ($S*7900) $fPark $cGhost 0.5 '' 0 0 0 $cGhost | Out-Null
  Add-Txt $ws ($L0+$S*6150) ($T0+$S*10950) ($S*1250) 14 'アプローチ' 7 $false -4108 1 $cGhost | Out-Null
  Add-Box $ws ($L0+$S*($OX+3640)) ($T0+$S*($OY+8190)) ($S*2730) ($S*910) $fPark $cGhost 0.5 'ポーチ 2.48 m2（1階）' 7 0 0 $cGhost | Out-Null
  Add-Box $ws ($L0+$S*$OX) ($T0+$S*($OY+6370)) ($S*1820) ($S*1365) $fPark $cGhost 0.5 "ウッドデッキ`r1,820×1,365" 7 0 0 $cGhost | Out-Null

  if ($cf.Floor -eq 2) {
    Add-Box $ws ($L0+$S*($OX+3640)) ($T0+$S*($OY+6370)) ($S*2730) ($S*1820) $fGeya $cGhost 0.75 "下 屋（1階のみ）`r玄関ウィング`r2,730 × 1,820" 7 0 0 $cGray | Out-Null
  }

  Add-Box $ws ($L0+$S*$OX) ($T0+$S*$OY) ($S*6370) ($S*6370) $fBase -1 0 '' 8 0 0 $cTxt | Out-Null
  if ($cf.Floor -eq 1) {
    Add-Box $ws ($L0+$S*($OX+3640)) ($T0+$S*($OY+6370)) ($S*2730) ($S*1820) $fBase -1 0 '' 8 0 0 $cTxt | Out-Null
  }

  foreach ($r in $cf.Rooms) {
    Add-Box $ws ($L0+$S*($OX+$r[0])) ($T0+$S*($OY+$r[1])) ($S*($r[2]-$r[0])) ($S*($r[3]-$r[1])) $r[6] $cRoomL 1 $r[4] $r[5] 0 0 $cTxt | Out-Null
  }
  foreach ($f in $cf.Furn) {
    Add-Box $ws ($L0+$S*($OX+$f[0])) ($T0+$S*($OY+$f[1])) ($S*($f[2]-$f[0])) ($S*($f[3]-$f[1])) $fWhite $cFurnL 0.5 $f[4] $f[5] 0 0 $cTxt | Out-Null
  }
  foreach ($b in $cf.Lbl) {
    Add-Txt $ws ($L0+$S*($OX+$b[0])) ($T0+$S*($OY+$b[1])) ($S*$b[2]) 24 $b[3] $b[4] $false -4108 1 $cTxt | Out-Null
  }

  if ($cf.Floor -eq 1) {
    # 1階の階段＝c7 × r1..r2（910×1,820）を北へ上る。上端で西へ折れる
    foreach ($y in @(305,608,911,1214,1517)) {
      Add-Ln $ws ($L0+$S*($OX+5460)) ($T0+$S*($OY+$y)) ($L0+$S*($OX+6370)) ($T0+$S*($OY+$y)) $cFurnL 0.5 0 | Out-Null
    }
    Add-Txt $ws ($L0+$S*($OX+5460)) ($T0+$S*($OY+1450)) ($S*910) 14 'UP ↑' 6 $false -4108 1 $cGray | Out-Null
  } else {
    # 2階の階段＝c6..c7 × r1（踊り場＝東の1コマ／最後の3段は西へ）
    foreach ($x in @(4778,5005,5232)) {
      Add-Ln $ws ($L0+$S*($OX+$x)) ($T0+$S*$OY) ($L0+$S*($OX+$x)) ($T0+$S*($OY+910)) $cFurnL 0.5 0 | Out-Null
    }
    Add-Ln $ws ($L0+$S*($OX+5460)) ($T0+$S*$OY) ($L0+$S*($OX+5460)) ($T0+$S*($OY+910)) $cRoomL 0.75 0 | Out-Null
    Add-Txt $ws ($L0+$S*($OX+5460)) ($T0+$S*($OY+620)) ($S*910) 14 'DN ↓' 6 $false -4108 1 $cGray | Out-Null
  }

  foreach ($e in $Edge) {
    Add-Ln $ws ($L0+$S*($OX+$e[0])) ($T0+$S*($OY+$e[1])) ($L0+$S*($OX+$e[2])) ($T0+$S*($OY+$e[3])) $cWallL 2.25 4 | Out-Null
  }
  if ($cf.Floor -eq 1) {
    foreach ($e in $Edge) {
      Add-Ln $ws ($L0+$S*($OX+$e[0])) ($T0+$S*($OY+$e[1])) ($L0+$S*($OX+$e[2])) ($T0+$S*($OY+$e[3])) $cWallL 2.25 0 | Out-Null
    }
  } else {
    Add-Box $ws ($L0+$S*$OX) ($T0+$S*$OY) ($S*6370) ($S*6370) -1 $cWallL 2.25 '' 8 0 0 $cTxt | Out-Null
  }

  Add-Txt $ws $L0 ($T0-60) ($S*8415) 16 '8,415（区画の北辺）' 9 $false -4108 1 $cDimL | Out-Null
  Add-Txt $ws ($L0+$S*$OX) ($T0-26) ($S*6370) 16 $cf.DimS 8 $false -4108 1 $cDimL | Out-Null
  Add-Txt $ws ($L0-40) ($T0+$S*600) 36 ($S*6370) $cf.DimD 8 $false -4108 2 $cDimL | Out-Null
  Add-Txt $ws ($L0-84) $T0 36 ($S*20160) '20,160（区画 西辺）' 8 $false -4108 2 $cDimL | Out-Null
  Add-Txt $ws ($L0+$S*8433) $T0 36 ($S*18750) '18,750（区画 東辺）' 8 $false -4108 2 $cDimL | Out-Null
  Add-Txt $ws ($L0+$S*20) ($T0+$S*3000) 36 ($S*1000) '1,022' 7 $false -4108 2 $cDimL | Out-Null
  Add-Txt $ws ($L0+$S*7420) ($T0+$S*3000) 36 ($S*1000) '1,023' 7 $false -4108 2 $cDimL | Out-Null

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
  Add-Txt $ws ($nx-46) ($ny+132) 175 300 $cf.Info 7 $false -4131 1 $cGray | Out-Null
}

$wsm = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item($wb.Worksheets.Count))
$wsm.Name = 'メモ'
$wsm.Columns("A:A").ColumnWidth = 4
$wsm.Columns("B:B").ColumnWidth = 110
$memo = @(
 @('第9版（v9）＝間口 6,370 を保った L形プラン', 1),
 @('', 0),
 @('■ 何が変わったか', 1),
 @('間口 6,370 は死守（第8版は 5,460 に絞っていた）。正方形をやめる方法として、', 0),
 @('奥行を伸ばすのではなく「本体 6,370×6,370 ＋ 南東に玄関ウィング 2,730×1,820」の', 0),
 @('L形にした。外形は 6,370 × 8,190（1:1.29）。', 0),
 @('2階が7列（6,370）使えるので、寝室（2,730×3,640）の北の帯 2,730×910 を', 0),
 @('WIC が丸ごと使える → WIC 1.5帖 が L形ではなく「きれいな長方形」で取れる。', 0),
 @('', 0),
 @('■ 面積（第7・8版と同じ 26.80 坪）', 1),
 @('1階 本体 49 コマ ＋ 玄関ウィング 6 コマ ＝ 55 コマ ＝ 45.55 m2（13.78 坪）', 0),
 @('2階 6,370 × 6,370 ＝ 49 コマ ＝ 40.58 m2（12.27 坪）※ウィングの上は下屋', 0),
 @('延べ床 86.12 m2 ＋ ポーチ 2.48 m2 ＝ 88.60 m2 ＝ 26.80 坪', 0),
 @('建蔽率 45.55 / 163.7 ＝ 27.8%　容積率 86.12 / 163.7 ＝ 52.6%', 0),
 @('', 0),
 @('■ 方位（真北は紙面の上から時計回り 約68°）', 1),
 @('水回り（浴室・洗面脱衣・トイレ）は紙面の上の帯に集約＝北〜北西　条件クリア', 0),
 @('玄関は南東へ張り出したウィング＝南東　条件クリア', 0),
 @('洋室（3帖間）は紙面の左下＝南〜南西。ウッドデッキ直結。', 0),
 @('', 0),
 @('■ 絶対条件の照合', 1),
 @('(1) 子供室①②に専用クローゼット … CL① 1.0帖／CL② 1.0帖　OK', 0),
 @('(2) 水回り＝北西／玄関＝南東　OK', 0),
 @('(3) 寸法は 910 の倍数（外周・内部間仕切りとも）　OK', 0),
 @('(4) UB1616 1,820×1,820／トイレ 910×1,820／洗面脱衣 1,820×1,820　OK', 0),
 @('(5) 階段は1階＝直線部のみ（910×1,820・北へ上る）、上端で西へ折れた先が2階　OK', 0),
 @('(6) WIC は寝室から直接出入り（廊下・ホール側に開口を設けない）1.5帖　OK', 0),
 @('(7) 寝室は 6.0帖（2,730×3,640＝12コマ）　OK', 0),
 @('', 0),
 @('■ 4案の比較', 1),
 @('第7版 7,280×6,370   ：LDK 16.3帖／WIC 1.5帖／収納 4.0帖／両脇 568・567', 0),
 @('6,370×7,280 案      ：LDK 16.3帖／WIC 1.0帖／収納 3.5帖／両脇 1,020・1,025', 0),
 @('第8版 5,460×9,100   ：LDK 15.8帖／WIC 1.5帖（L形）／収納 4.0帖／両脇 1,477', 0),
 @('第9版 6,370×8,190 L ：LDK 14.8帖／WIC 1.5帖（長方形）／収納 4.0帖／両脇 1,022', 0),
 @('→ 間口 6,370 を保つと LDK が 14.8帖 まで下がる。玄関ウィングに 6 コマ使うため。', 0),
 @('　 LDK を優先するなら第7版、隣家との離れを優先するなら第8版。', 0),
 @('', 0),
 @('■ 注意', 1),
 @('検討スケッチです。構造・階段の納まり・採光換気の法規チェックは設計室に確認のこと。', 0),
 @('L形なので屋根は本体（切妻/寄棟）＋ウィングの下屋の2段構成になる。', 0),
 @('1マス＝910mm＝54pt。Alt キーを押しながら図形をドラッグするとマス目に吸着します。', 0)
)
$rw = 1
foreach ($m in $memo) {
  $cell = $wsm.Range(('B{0}' -f $rw))
  $cell.Value2 = $m[0]
  $cell.Font.Name = 'Yu Gothic UI'
  $cell.Font.Size = 10
  if ($m[1] -eq 1) { $cell.Font.Bold = $true }
  $rw = $rw + 1
}

$wb.Worksheets.Item(1).Activate()
if (Test-Path -LiteralPath $out) { Remove-Item -LiteralPath $out -Force }
$wb.SaveAs($out, 51)
$wb.Close($false)
$xl.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
[GC]::Collect()
[GC]::WaitForPendingFinalizers()
Write-Output 'V9 WORKBOOK CREATED'
