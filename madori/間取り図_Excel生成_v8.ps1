$ErrorActionPreference = 'Stop'
$out = 'C:\Users\nago-y\Desktop\claude-pj\jutaku\madori\間取り図_26.8坪案_v8_編集用.xlsx'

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

# ================= 第8版 = 縦長プラン 5,460 × 9,100 =================
# 1F 6列(5,460) × 10行(9,100) = 60 コマ − 南西の欠き込み4コマ = 56 コマ = 46.37 m2
# 2F 6列(5,460) × 8行(7,280) = 48 コマ = 39.75 m2 ／ 1階 r9-r10 の東側は下屋
$OX = 1478
$OY = 600

# ---- 1階 ----
$rooms1 = @(
 @(0,0,1820,910,       "トイレ 1.0帖", 7, $fWet),
 @(1820,0,3640,1820,   "洗面脱衣室`rランドリー`r2.0帖", 7, $fWet),
 @(3640,0,5460,1820,   "浴室 UB1616`r2.0帖", 7, $fWet),
 @(0,910,1820,1820,    "廊下 1.0帖", 7, $fHall),
 @(0,1820,910,2730,    "パン`rトリー`r0.5帖", 6, $fSto),
 @(3640,1820,5460,2730,"", 7, $fHall),
 @(0,5460,2730,7280,   "洋室 3.0帖`r（デッキ直結）", 8, $fRoom),
 @(3640,7280,4550,8190,"ホール`r0.5帖", 6, $fHall),
 @(4550,7280,5460,8190,"SIC`r0.5帖", 6, $fSto),
 @(3640,8190,5460,9100,"玄関土間 1.0帖", 7, $fHall)
)
$furn1 = @(
 @(1900,1870,2780,2520,"冷蔵庫", 6),
 @(2830,1870,3550,2520,"カップボード", 6),
 @(950,3430,3500,4080, "対面キッチン カウンター 2,550 × 650（南向き）", 7)
)
$lbl1 = @(
 @(2600,4550,2300,"L D K　15.8帖", 11),
 @(900,4300,1600,"ダイニング", 8),
 @(3000,6100,1600,"リビング", 8),
 @(3800,2000,1600,"階段 1.0帖（1階は直線部のみ）", 7)
)

# ---- 2階 ----
$rooms2 = @(
 @(0,0,2730,2730,      "子供室②`r4.5帖", 9, $fRoom),
 @(2730,0,3640,910,    "収納`r0.5帖", 6, $fSto),
 @(3640,0,5460,910,    "トイレ 1.0帖", 7, $fWet),
 @(2730,910,3640,2730, "廊`r下", 7, $fHall),
 @(3640,910,4550,1820, "ホール`r0.5帖", 6, $fHall),
 @(4550,910,5460,2730, "", 7, $fHall),
 @(3640,1820,4550,2730,"W I C", 7, $fSto),
 @(0,2730,1820,3640,   "CL② 1.0帖", 7, $fSto),
 @(1820,2730,3640,3640,"廊　下", 7, $fHall),
 @(3640,2730,5460,3640,"WIC 1.5帖`r（寝室から出入り）", 6, $fSto),
 @(0,3640,1820,4550,   "CL① 1.0帖", 7, $fSto),
 @(1820,3640,2730,4550,"廊下", 7, $fHall),
 @(0,4550,2730,7280,   "子供室①`r4.5帖", 9, $fRoom),
 @(2730,3640,5460,7280,"", 9, $fRoom)
)
$furn2 = ,@(3560,4900,4960,6850,"ベッド", 7)
$lbl2 = @(
 @(2800,4000,2600,"寝　室 6.0帖（2,730 × 3,640）", 9),
 @(4550,2020,910,"階段 1.0帖`r（踊り場）", 6)
)

$cfg = @(
 @{ Name='配置図（1階）'; Floor=1; Rooms=$rooms1; Furn=$furn1; Lbl=$lbl1;
    Title='配 置 図（1 階）　第8版＝縦長プラン ×【右から4番目の区画】　1階 5,460 × 9,100 − 欠き込み4コマ ＝ 56 コマ ＝ 46.37 m2（14.0 坪）';
    Note="1マス＝910mm（1コマ）＝54pt。Alt キーを押しながらドラッグするとマス目に吸着します。`r第7版（7,280×6,370）を間口▲910／奥行＋1,820 の縦長に組み替えた版。延べ床＋ポーチ＝26.80 坪は第7版と同じ。水回りは紙面の上＝北〜北西、玄関は紙面の右下＝南東。";
    Info="【第8版のねらい】`r正方形に近い 6,370×7,280 では`r2階の寝室直結 WIC が 1.0帖 止まり`rだった。縦長（1:1.67）にすると`r寝室 6.0帖 ＋ 直結 WIC 1.5帖 が`r同時に成立する。`r`r間口 5,460 なので建物の両脇が`r各 1,477 に広がる`r（6,370案は 1,020／1,025）。`r`r【1階の構成】`r北の帯（r1-r3）に水回りを集約`r浴室 2.0帖＝紙面右上＝北`r洗面脱衣・ランドリー 2.0帖`rトイレ 1.0帖＝北西`r廊下 1.0帖 が両方に接する`rキッチンは西〜北西・南向き対面`rパントリー 0.5帖 は廊下から`r階段は 1,820×910 の直線部のみ`r（東端で北へ折れ、先は2階）`r洋室 3.0帖＝紙面左下＝南〜南西`rデッキ直結`r玄関土間 1.0帖＝紙面右下＝南東`rLDK 31 コマ＝15.8帖";
    DimS='5,460 ＝ 910×6'; DimD='9,100 ＝ 910×10（1階）' },
 @{ Name='配置図（2階）'; Floor=2; Rooms=$rooms2; Furn=$furn2; Lbl=$lbl2;
    Title='配 置 図（2 階）　第8版＝縦長プラン　2階 5,460 × 7,280 ＝ 48 コマ ＝ 39.75 m2（12.0 坪）';
    Note="1マス＝910mm（1コマ）＝54pt。太点線＝1階の外形。`r【絶対条件】寝室 6.0帖（2,730×3,640）／WIC 1.5帖 は寝室からのみ出入り（廊下からは入れない）／子供室①②に専用 CL①② 1.0帖。";
    Info="【2階の構成】`r寝室 6.0帖（2,730×3,640）`rWIC 1.5帖（L形・3コマ）は`r寝室の北に直結。廊下からは`r入れない＝寝室専用。`r`r子供室①② 4.5帖（2,730角）`r専用 CL①② 1.0帖ずつ`r（CL②は北から②へ／`r　CL①は南から①へ直結）`r`rトイレ 1.0帖＝紙面の上＝北`r（1階 浴室の真上＝配管）`r収納 0.5帖 は廊下から`r`r階段は1階の直線部の東端で`r北へ折れた先（踊り場＋最後の`r3段）。上り切りはホール 0.5帖`r`r廊下 2.5帖（5コマ・L形）`r収納合計 4.0帖`r（CL①1.0＋CL②1.0`r　＋WIC1.5＋収納0.5）";
    DimS='5,460 ＝ 910×6（2階）'; DimD='7,280 ＝ 910×8（2階）' }
)

$Poly = @(0,0, 8415,0, 8415,18750, 0,20160, 0,0)
$Stalls = @(@(300,9400,'駐車③（縦列）'),@(300,14600,'駐車①'),@(3100,13800,'駐車②'))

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

  # 区画（敷地）
  for ($i=0; $i -lt 4; $i++) {
    Add-Ln $ws ($L0+$S*$Poly[$i*2]) ($T0+$S*$Poly[$i*2+1]) ($L0+$S*$Poly[$i*2+2]) ($T0+$S*$Poly[$i*2+3]) $cWallL 1.75 5 | Out-Null
  }
  Add-Ln $ws $L0 ($T0+$S*21230) ($L0+$S*9000) ($T0+$S*19650) $cDimL 1 5 | Out-Null
  Add-Txt $ws ($L0+$S*1900) ($T0+$S*20150) 240 16 '前 面 道 路（東南東側）' 8 $false -4131 1 $cGray | Out-Null
  Add-Box $ws ($L0+$S*$OX) $T0 ($S*5460) ($S*600) $fPink $cGhost 0.5 '後退 600（犬走り／西北西側）' 7 0 0 $cGhost | Out-Null

  # 外構（駐車・アプローチ・ポーチ・デッキ）
  foreach ($p in $Stalls) {
    Add-Box $ws ($L0+$S*$p[0]) ($T0+$S*$p[1]) ($S*2500) ($S*5000) $fPark $cGhost 0.5 '' 0 4 0 $cGhost | Out-Null
    Add-Txt $ws ($L0+$S*$p[0]+2) ($T0+$S*$p[1]) 20 ($S*5000) $p[2] 7 $false -4108 2 $cGhost | Out-Null
  }
  Add-Box $ws ($L0+$S*6100) ($T0+$S*10610) ($S*1300) ($S*8090) $fPark $cGhost 0.5 '' 0 0 0 $cGhost | Out-Null
  Add-Txt $ws ($L0+$S*6100) ($T0+$S*10860) ($S*1300) 14 'アプローチ' 7 $false -4108 1 $cGhost | Out-Null
  Add-Box $ws ($L0+$S*($OX+2730)) ($T0+$S*($OY+9100)) ($S*2730) ($S*910) $fPark $cGhost 0.5 'ポーチ 2.48 m2（1階）' 7 0 0 $cGhost | Out-Null
  Add-Box $ws ($L0+$S*$OX) ($T0+$S*($OY+7280)) ($S*1820) ($S*1820) $fPark $cGhost 0.5 "ウッドデッキ`r1,820 × 1,820`r（床面積外）" 7 0 0 $cGhost | Out-Null

  if ($cf.Floor -eq 2) {
    # 下屋（1階のみの部分＝玄関・ホール・SIC・LDK南ベイの上）
    Add-Box $ws ($L0+$S*($OX+1820)) ($T0+$S*($OY+7280)) ($S*3640) ($S*1820) $fGeya $cGhost 0.75 "下 屋（1階のみ）`r3,640 × 1,820`r玄関・ホール・SIC・LDK南ベイの上" 7 0 0 $cGray | Out-Null
  }

  # 建物本体
  $dep = 9100
  if ($cf.Floor -eq 2) { $dep = 7280 }
  Add-Box $ws ($L0+$S*$OX) ($T0+$S*$OY) ($S*5460) ($S*7280) $fBase -1 0 '' 8 0 0 $cTxt | Out-Null
  if ($cf.Floor -eq 1) {
    Add-Box $ws ($L0+$S*($OX+1820)) ($T0+$S*($OY+7280)) ($S*3640) ($S*1820) $fBase -1 0 '' 8 0 0 $cTxt | Out-Null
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

  # 階段の段板
  if ($cf.Floor -eq 1) {
    foreach ($x in @(3943,4246,4549,4852,5155)) {
      Add-Ln $ws ($L0+$S*($OX+$x)) ($T0+$S*($OY+1820)) ($L0+$S*($OX+$x)) ($T0+$S*($OY+2730)) $cFurnL 0.5 0 | Out-Null
    }
    Add-Txt $ws ($L0+$S*($OX+3700)) ($T0+$S*($OY+2450)) ($S*1700) 14 'UP →（東端で北へ折れる）' 6 $false -4131 1 $cGray | Out-Null
  } else {
    foreach ($y in @(1140,1367,1594)) {
      Add-Ln $ws ($L0+$S*($OX+4550)) ($T0+$S*($OY+$y)) ($L0+$S*($OX+5460)) ($T0+$S*($OY+$y)) $cFurnL 0.5 0 | Out-Null
    }
    Add-Ln $ws ($L0+$S*($OX+4550)) ($T0+$S*($OY+1820)) ($L0+$S*($OX+5460)) ($T0+$S*($OY+1820)) $cRoomL 0.75 0 | Out-Null
    Add-Txt $ws ($L0+$S*($OX+4550)) ($T0+$S*($OY+950)) ($S*910) 14 '↓ DN' 6 $false -4108 1 $cGray | Out-Null
  }

  # 外形（1階＝太点線で常に表示／2階＝実線）
  foreach ($e in @(@(0,0,5460,0),@(5460,0,5460,9100),@(5460,9100,1820,9100),@(1820,9100,1820,7280),@(1820,7280,0,7280),@(0,7280,0,0))) {
    Add-Ln $ws ($L0+$S*($OX+$e[0])) ($T0+$S*($OY+$e[1])) ($L0+$S*($OX+$e[2])) ($T0+$S*($OY+$e[3])) $cWallL 2.25 4 | Out-Null
  }
  if ($cf.Floor -eq 1) {
    foreach ($e in @(@(0,0,5460,0),@(5460,0,5460,9100),@(5460,9100,1820,9100),@(1820,9100,1820,7280),@(1820,7280,0,7280),@(0,7280,0,0))) {
      Add-Ln $ws ($L0+$S*($OX+$e[0])) ($T0+$S*($OY+$e[1])) ($L0+$S*($OX+$e[2])) ($T0+$S*($OY+$e[3])) $cWallL 2.25 0 | Out-Null
    }
  } else {
    Add-Box $ws ($L0+$S*$OX) ($T0+$S*$OY) ($S*5460) ($S*7280) -1 $cWallL 2.25 '' 8 0 0 $cTxt | Out-Null
  }

  # 寸法
  Add-Txt $ws $L0 ($T0-60) ($S*8415) 16 '8,415（区画の北辺）' 9 $false -4108 1 $cDimL | Out-Null
  Add-Txt $ws ($L0+$S*$OX) ($T0-26) ($S*5460) 16 $cf.DimS 8 $false -4108 1 $cDimL | Out-Null
  Add-Txt $ws ($L0-40) ($T0+$S*600) 36 ($S*$dep) $cf.DimD 8 $false -4108 2 $cDimL | Out-Null
  Add-Txt $ws ($L0-84) $T0 36 ($S*20160) '20,160（区画 西辺）' 8 $false -4108 2 $cDimL | Out-Null
  Add-Txt $ws ($L0+$S*8433) $T0 36 ($S*18750) '18,750（区画 東辺）' 8 $false -4108 2 $cDimL | Out-Null
  Add-Txt $ws ($L0+$S*($OX-1478)) ($T0+$S*4000) 36 ($S*1400) '1,477' 7 $false -4108 2 $cDimL | Out-Null
  Add-Txt $ws ($L0+$S*(6938)) ($T0+$S*4000) 36 ($S*1400) '1,477' 7 $false -4108 2 $cDimL | Out-Null

  # 方位（真北は紙面の上から時計回り68°）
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

# ---- メモシート ----
$wsm = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item($wb.Worksheets.Count))
$wsm.Name = 'メモ'
$wsm.Columns("A:A").ColumnWidth = 4
$wsm.Columns("B:B").ColumnWidth = 110
$memo = @(
 @('第8版（v8）＝縦長プラン 5,460 × 9,100', 1),
 @('', 0),
 @('■ なぜ縦長にしたか', 1),
 @('6,370 × 7,280（ほぼ正方形）だと2階が6列×8行になり、寝室12コマの北に WIC を置くと', 0),
 @('廊下が寝室に届かなくなるため、寝室直結の WIC は 1.0帖 が上限だった。', 0),
 @('間口を 910 詰めて奥行を 1,820 伸ばし 1:1.67 の縦長にすると、寝室 6.0帖 と', 0),
 @('寝室直結 WIC 1.5帖 が同時に成立する（廊下を L 形 5コマに圧縮できるため）。', 0),
 @('', 0),
 @('■ 面積（第7版と同じ 26.80 坪）', 1),
 @('1階 5,460 × 9,100 ＝ 60 コマ − 南西の欠き込み 4 コマ ＝ 56 コマ ＝ 46.37 m2（14.0 坪）', 0),
 @('2階 5,460 × 7,280 ＝ 48 コマ ＝ 39.75 m2（12.0 坪）※オーバーハングなし', 0),
 @('延べ床 86.12 m2 ＋ ポーチ 2.48 m2 ＝ 88.60 m2 ＝ 26.80 坪', 0),
 @('建蔽率 46.37 / 163.7 ＝ 28.3%　容積率 86.12 / 163.7 ＝ 52.6%', 0),
 @('', 0),
 @('■ 敷地に対する効果', 1),
 @('区画は右から4番目（北辺 8,415／西辺 20,160／東辺 18,750／163.7 m2）。', 0),
 @('建物の両脇の空き：6,370案 1,020／1,025 → 第8版 1,477／1,477（＋約450 ずつ）', 0),
 @('南の空き：西 10,460／東 9,050。駐車は西側に縦列2台＋中央1台、東にアプローチ 1,300。', 0),
 @('', 0),
 @('■ 方位（真北は紙面の上から時計回り 約68°）', 1),
 @('上＝西北西／右＝北北東／下＝東南東／左＝南南西', 0),
 @('水回り（浴室・洗面脱衣・トイレ）は紙面の上＝北〜北西にすべて集約 → 条件クリア', 0),
 @('玄関は紙面の右下＝南東 → 条件クリア　3帖間（洋室）は紙面の左下＝南〜南西', 0),
 @('', 0),
 @('■ 絶対条件の照合', 1),
 @('(1) 子供室①②に専用クローゼット … CL① 1.0帖／CL② 1.0帖（各室から直接）　OK', 0),
 @('(2) 水回り＝北西／玄関＝南東 … 上記のとおり　OK', 0),
 @('(3) 寸法は 910 の倍数 … 外周・内部間仕切りとも全て 910 の倍数　OK', 0),
 @('(4) UB1616 1,820×1,820／トイレ 1,820×910／洗面脱衣 1,820×1,820　OK', 0),
 @('(5) 階段は1階＝直線部のみ（1,820×910）、折れた先（踊り場＋最後の3段）は2階　OK', 0),
 @('(6) WIC は寝室から直接出入り（廊下からは入れない）… 1.5帖・L形3コマ　OK', 0),
 @('(7) 寝室は 6.0帖（2,730×3,640＝12コマ）　OK', 0),
 @('', 0),
 @('■ 第7版・6,370案との比較', 1),
 @('第7版（7,280×6,370）  ：LDK 16.3帖／WIC 1.5帖／収納計 4.0帖／両脇 568・567', 0),
 @('6,370×7,280 案        ：LDK 16.3帖／WIC 1.0帖／収納計 3.5帖／両脇 1,020・1,025', 0),
 @('第8版（5,460×9,100）  ：LDK 15.8帖／WIC 1.5帖／収納計 4.0帖／両脇 1,477・1,477', 0),
 @('→ 縦長にすると LDK が 0.5帖 減る代わりに、WIC 1.5帖 と隣家との離れを両取りできる。', 0),
 @('', 0),
 @('■ 注意', 1),
 @('検討スケッチです。構造・階段の納まり・採光換気の法規チェックは設計室に確認のこと。', 0),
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
Write-Output 'V8 WORKBOOK CREATED'
