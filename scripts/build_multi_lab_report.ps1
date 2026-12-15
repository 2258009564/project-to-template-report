param(
 [Parameter(Mandatory=$true)][string]$Source,
 [Parameter(Mandatory=$true)][string]$Plan,
 [Parameter(Mandatory=$true)][string]$Out,
 [string]$PdfOut='',
 [ValidateSet('Auto','PowerShell7','WindowsPowerShell')][string]$Runtime='Auto'
)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'word_runtime.ps1')
Invoke-WordRuntime -Runtime $Runtime -ScriptPath $PSCommandPath -BoundParameters $PSBoundParameters

$Source=(Resolve-Path -LiteralPath $Source).Path
$Plan=(Resolve-Path -LiteralPath $Plan).Path
$Out=[IO.Path]::GetFullPath($Out)
if($Source -eq $Out){throw 'Output path must differ from source template'}
$sourceHash=(Get-FileHash -LiteralPath $Source -Algorithm SHA256).Hash
$planData=Get-Content -LiteralPath $Plan -Raw -Encoding UTF8 | ConvertFrom-Json
if(-not $PdfOut -and $planData.PSObject.Properties.Match('pdf').Count -and $planData.pdf){
 $PdfOut=[string]$planData.pdf
}

function WordRgb([int]$r,[int]$g,[int]$b){return ($r+($g*256)+($b*65536))}
function Props($obj,$names){$h=[ordered]@{};foreach($n in $names){$h[$n]=$obj.$n};return $h}
function Geometry($doc){
 $a=@()
 foreach($s in $doc.Sections){
  $a+=,(Props $s.PageSetup @('PageWidth','PageHeight','TopMargin','BottomMargin','LeftMargin','RightMargin','HeaderDistance','FooterDistance','Orientation','DifferentFirstPageHeaderFooter'))
 }
 return ,$a
}

# VS Code Default Light+ syntax highlighter extended for VBScript/QTP + Python + PowerShell
function Get-CodeTokenColor([string]$lang,[string]$tokType,[string]$tok,[string]$prevTok,[string]$nextChar){
 if($tokType -eq 'comment'){return WordRgb 0 128 0}       # #008000
 if($tokType -eq 'string'){return WordRgb 163 21 21}      # #A31515
 if($tokType -eq 'number'){return WordRgb 9 134 88}       # #098658
 if($tokType -eq 'ident'){
  $lower=$tok.ToLowerInvariant()
  if($lang -eq 'vbscript' -or $lang -eq 'vbs'){
   $ctrl=@('if','then','else','elseif','end','for','to','step','next','do','while','loop','until','exit','select','case','with','on','error','resume','goto')
   $kw=@('dim','set','const','sub','function','public','private','byval','byref','option','explicit','and','or','not','mod','is','new','true','false','nothing','empty','null','call','redim')
   $builtin=@('cstr','cint','clng','trim','left','right','mid','len','instr','replace','split','ubound','lbound','date','dateadd','month','day','year','now','wait','createobject','msgbox','err')
   $qtpObj=@('window','dialog','browser','page','winedit','winbutton','wincombobox','winobject','winmenu','webedit','webbutton','link','checkpoint','datatable','reporter','systemutil','regexp')
   if($ctrl -contains $lower){return WordRgb 175 0 219}   # #AF00DB
   if($kw -contains $lower){return WordRgb 0 0 255}       # #0000FF
   if($qtpObj -contains $lower){return WordRgb 38 127 153}# #267F99
   if($builtin -contains $lower){return WordRgb 121 94 38}# #795E26
   if($nextChar -eq '('){return WordRgb 121 94 38}
   return WordRgb 0 16 128                                # #001080
  }
  $pyCtrl=@('if','elif','else','for','while','try','except','finally','with','as','return','yield','break','continue','pass','raise','import','from')
  $pyKw=@('def','class','lambda','and','or','not','in','is','None','True','False','global','nonlocal','assert','del','async','await')
  if($pyCtrl -contains $tok){return WordRgb 175 0 219}
  if($pyKw -contains $tok){return WordRgb 0 0 255}
  if($nextChar -eq '('){return WordRgb 121 94 38}
  return WordRgb 0 16 128
 }
 return 0
}

function Assert-NoSpecialSpaces([string]$s,[string]$where){
 if($null -eq $s){return}
 if($s.IndexOf([char]0x3000) -ge 0 -or $s.IndexOf([char]0x2007) -ge 0){
  throw "Forbidden U+3000/U+2007 space in $where"
 }
}

function Get-DisplayCols([string]$line){
 $cols=0
 foreach($ch in $line.ToCharArray()){
  if([int]$ch -gt 127){$cols+=2}else{$cols+=1}
 }
 return $cols
}

# Pre-validate entire plan before launching Word COM
$expIdx=0
foreach($exp in $planData.experiments){
 $expIdx++
 Assert-NoSpecialSpaces ([string]$exp.banner) "exp[$expIdx].banner"
 Assert-NoSpecialSpaces ([string]$exp.title) "exp[$expIdx].title"
 $bIdx=0
 foreach($b in $exp.blocks){
  $bIdx++
  if($b.kind -in @('h1','body','env_item','figure_caption','table_caption')){
   Assert-NoSpecialSpaces ([string]$b.text) "exp[$expIdx].blocks[$bIdx]"
  }elseif($b.kind -eq 'table'){
   foreach($row in $b.rows){foreach($cell in $row){Assert-NoSpecialSpaces ([string]$cell) "exp[$expIdx].table[$bIdx]"}}
  }elseif($b.kind -eq 'code'){
   $lines=if($b.PSObject.Properties.Match('lines').Count -and $b.lines){@($b.lines|ForEach-Object{[string]$_})}else{@(([string]$b.text -replace "`r`n","`n" -replace "`r","`n") -split "`n")}
   $li=0
   foreach($ln in $lines){
    $li++
    Assert-NoSpecialSpaces $ln "exp[$expIdx].code[$bIdx].line[$li]"
    $cols=Get-DisplayCols $ln
    if($cols -gt 84){throw "Code line too wide ($cols > 84 cols) in exp[$expIdx].code[$bIdx].line[$li]: $ln"}
   }
  }elseif($b.kind -eq 'image'){
   if(-not (Test-Path -LiteralPath ([string]$b.path))){throw "Missing image file: $($b.path)"}
  }else{
   throw "Unsupported block kind: $($b.kind)"
  }
 }
}

$app=$null;$doc=$null;$target=$null;$tmp=$null
try{
 $app=New-Object -ComObject Word.Application
 $app.Visible=$false
 $app.DisplayAlerts=0
 $app.AutomationSecurity=3
 $app.ScreenUpdating=$false

 $doc=$app.Documents.Open($Source,$false,$true,$false)
 $origGeometry=Geometry $doc

 # Measure original template Table 1 geometry BEFORE any edit (zero clipboard usage!)
 $tplTbl=$doc.Tables.Item(1)
 $tplColWidths=@()
 for($c=1;$c -le 6;$c++){$tplColWidths+=[double]$tplTbl.Cell(2,$c).Width}
 $tplRow1Height=[double]$tplTbl.Rows.Item(1).Height
 $tplRow2Height=[double]$tplTbl.Rows.Item(2).Height
 $tplPadL=[double]$tplTbl.LeftPadding
 $tplPadR=[double]$tplTbl.RightPadding

 [IO.Directory]::CreateDirectory((Split-Path -Parent $Out)) | Out-Null
 $tmp=Join-Path (Split-Path -Parent $Out) ([IO.Path]::GetFileNameWithoutExtension($Out)+'.'+[Guid]::NewGuid().ToString('N')+'.building.docx')
 Save-WordDocx -Document $doc -Path $tmp
 $target=$doc;$doc=$null

 # 1. Update cover metadata with pixel-aligned 4x2 borderless cover table (uniform label font + exact bottom borders!)
 $cov=$planData.cover
 if($cov){
  if($cov.term){
   $pTerm=$target.Paragraphs.Item(11).Range.Duplicate
   $pTerm.End=$pTerm.End-1
   $fNameFE=$pTerm.Font.NameFarEast; $fNameAsc=$pTerm.Font.NameAscii; $fSize=$pTerm.Font.Size
   $pTerm.Text=[string]$cov.term
   $pTerm.Font.NameFarEast=if($fNameFE){$fNameFE}else{'宋体'}
   $pTerm.Font.NameAscii=if($fNameAsc){$fNameAsc}else{'Times New Roman'}
   $pTerm.Font.Size=if($fSize -and $fSize -lt 9999){$fSize}else{10.5}
   $pTerm.Font.Bold=0
  }

  # Remove legacy crooked space-padded cover paragraphs (22..end) and replace with crisp centered 4x2 borderless cover table
  $coverFieldsStart=$target.Paragraphs.Item(22).Range.Start
  $cutTail=$target.Range($coverFieldsStart,$target.Content.End-1)
  $cutTail.Delete() | Out-Null

  $coverAnchor=$target.Paragraphs.Item($target.Paragraphs.Count)
  $coverAnchor.Format.Alignment=1
  $coverAnchor.Format.FirstLineIndent=0
  $coverAnchor.Format.LeftIndent=0
  $coverAnchor.Format.SpaceBefore=0
  $coverAnchor.Format.SpaceAfter=0
  $coverAnchor.Format.KeepWithNext=0
  $coverAnchor.Format.KeepTogether=0

  $coverFields=@(
   @('课程名称', [string]$cov.course),
   @('班级',     [string]$cov.class),
   @('学号',     [string]$cov.student_id),
   @('姓名',     [string]$cov.student_name)
  )
  # 4x3 borderless cover table:
  # Col 1 (62pt): Distributed CJK label (wdAlignParagraphDistribute=4) -> 课程名称/班级/学号/姓名 flush-aligned to 0.00pt!
  # Col 2 (16pt): Colon "：" -> all 4 colons vertically aligned to 0.00pt!
  # Col 3 (222pt): Centered value + uniform 0.75pt solid black bottom border (exact same left/right X on all 4 rows!)
  $trCov=$coverAnchor.Range.Duplicate; $trCov.End=$trCov.End-1; $trCov.Text=''
  $covTbl=$target.Tables.Add($trCov,$coverFields.Count,3)
  $covTbl.AllowAutoFit=$false
  $covTbl.PreferredWidthType=3; $covTbl.PreferredWidth=[float]300.0
  $covTbl.Rows.Alignment=1  # wdAlignRowCenter
  $covTbl.TopPadding=[float]6.0; $covTbl.BottomPadding=[float]3.0; $covTbl.LeftPadding=[float]0.0; $covTbl.RightPadding=[float]0.0
  $covTbl.Shading.Texture=0; $covTbl.Shading.BackgroundPatternColor=-16777216
  foreach($bIdx in -1,-2,-3,-4,-5,-6){$covTbl.Borders.Item($bIdx).LineStyle=0}

  $labelFontSize=[float]14.0  # 四号 matching original template cover
  for($ri=0;$ri -lt $coverFields.Count;$ri++){
   $rowObj=$covTbl.Rows.Item($ri+1)
   $rowObj.HeightRule=1; $rowObj.Height=[float]36.0; $rowObj.AllowBreakAcrossPages=0

   $lblRaw=[string]$coverFields[$ri][0]
   $valRaw=[string]$coverFields[$ri][1]

   # Col 1: Distributed equal-width label
   $c1=$covTbl.Cell($ri+1,1)
   $c1.Width=[float]62.0
   $c1.LeftPadding=[float]0.0; $c1.RightPadding=[float]0.0
   $c1.VerticalAlignment=3  # wdCellAlignVerticalBottom
   $c1.Range.Text=$lblRaw
   $c1.Range.Font.NameFarEast='宋体'; $c1.Range.Font.NameAscii='Times New Roman'; $c1.Range.Font.NameOther='Times New Roman'
   $c1.Range.Font.Size=$labelFontSize; $c1.Range.Font.Bold=-1; $c1.Range.Font.Underline=0; $c1.Range.Font.Color=0; $c1.Range.Font.Spacing=[float]0.0
   $c1.Range.ParagraphFormat.Alignment=4  # wdAlignParagraphDistribute (native Word 分散对齐)
   $c1.Range.ParagraphFormat.FirstLineIndent=[float]0; $c1.Range.ParagraphFormat.LeftIndent=[float]0; $c1.Range.ParagraphFormat.RightIndent=[float]0
   $c1.Range.ParagraphFormat.SpaceBefore=[float]0; $c1.Range.ParagraphFormat.SpaceAfter=[float]0
   $c1.Range.ParagraphFormat.LineSpacingRule=0; $c1.Range.ParagraphFormat.KeepWithNext=0; $c1.Range.ParagraphFormat.KeepTogether=0

   # Col 2: Vertically aligned colon
   $c2=$covTbl.Cell($ri+1,2)
   $c2.Width=[float]16.0
   $c2.LeftPadding=[float]0.0; $c2.RightPadding=[float]0.0
   $c2.VerticalAlignment=3
   $c2.Range.Text='：'
   $c2.Range.Font.NameFarEast='宋体'; $c2.Range.Font.NameAscii='Times New Roman'; $c2.Range.Font.NameOther='Times New Roman'
   $c2.Range.Font.Size=$labelFontSize; $c2.Range.Font.Bold=-1; $c2.Range.Font.Underline=0; $c2.Range.Font.Color=0; $c2.Range.Font.Spacing=[float]0.0
   $c2.Range.ParagraphFormat.Alignment=0
   $c2.Range.ParagraphFormat.FirstLineIndent=[float]0; $c2.Range.ParagraphFormat.LeftIndent=[float]0; $c2.Range.ParagraphFormat.RightIndent=[float]0
   $c2.Range.ParagraphFormat.SpaceBefore=[float]0; $c2.Range.ParagraphFormat.SpaceAfter=[float]0
   $c2.Range.ParagraphFormat.LineSpacingRule=0; $c2.Range.ParagraphFormat.KeepWithNext=0; $c2.Range.ParagraphFormat.KeepTogether=0

   # Col 3: Centered value over razor-sharp uniform 0.75pt solid black bottom border (never clear -1 inside loop!)
   $c3=$covTbl.Cell($ri+1,3)
   $c3.Width=[float]222.0
   $c3.LeftPadding=[float]4.0; $c3.RightPadding=[float]4.0
   $c3.VerticalAlignment=3
   $c3.Range.Text=$valRaw
   $c3.Range.Font.NameFarEast='宋体'; $c3.Range.Font.NameAscii='Times New Roman'; $c3.Range.Font.NameOther='Times New Roman'
   $c3.Range.Font.Size=$labelFontSize; $c3.Range.Font.Bold=0; $c3.Range.Font.Underline=0; $c3.Range.Font.Color=0; $c3.Range.Font.Spacing=[float]0.0
   $c3.Range.ParagraphFormat.Alignment=1
   $c3.Range.ParagraphFormat.FirstLineIndent=[float]0; $c3.Range.ParagraphFormat.LeftIndent=[float]0; $c3.Range.ParagraphFormat.RightIndent=[float]0
   $c3.Range.ParagraphFormat.SpaceBefore=[float]0; $c3.Range.ParagraphFormat.SpaceAfter=[float]0
   $c3.Range.ParagraphFormat.LineSpacingRule=0; $c3.Range.ParagraphFormat.KeepWithNext=0; $c3.Range.ParagraphFormat.KeepTogether=0
   $c3.Borders.Item(-3).LineStyle=1; $c3.Borders.Item(-3).LineWidth=6; $c3.Borders.Item(-3).Color=0
  }
 }else{
  $cutStart=$target.Paragraphs.Item(29).Range.Start
  $tail=$target.Range($cutStart,$target.Content.End-1)
  $tail.Delete() | Out-Null
 }

 # 3. Materialize reusable semantic styles (zero stray KeepTogether/KeepWithNext black-square marks!)
 function Ensure-Style([string]$name,[hashtable]$fontProps,[hashtable]$paraProps){
  try{$st=$target.Styles.Item($name)}catch{$st=$target.Styles.Add($name,1)}
  $st.BaseStyle=''
  foreach($k in $fontProps.Keys){
   $v=$fontProps[$k]
   if($k -in @('Size','Spacing')){$v=[float]$v}elseif($v -is [ValueType]){$v=[int]$v}
   $st.Font.GetType().InvokeMember($k,[Reflection.BindingFlags]::SetProperty,$null,$st.Font,@($v))|Out-Null
  }
  foreach($k in $paraProps.Keys){
   $v=$paraProps[$k]
   if($k -in @('SpaceBefore','SpaceAfter','LineSpacing','LeftIndent','RightIndent','FirstLineIndent')){$v=[float]$v}elseif($v -is [ValueType]){$v=[int]$v}
   $st.ParagraphFormat.GetType().InvokeMember($k,[Reflection.BindingFlags]::SetProperty,$null,$st.ParagraphFormat,@($v))|Out-Null
  }
  return $st
 }

 $stLabTitle=Ensure-Style 'WR_lab_title' @{NameFarEast='黑体';NameAscii='Times New Roman';NameOther='Times New Roman';Size=15.0;Bold=-1;Italic=0;Color=0} @{Alignment=1;SpaceBefore=0.0;SpaceAfter=6.0;LineSpacingRule=4;LineSpacing=22.0;LeftIndent=0.0;RightIndent=0.0;FirstLineIndent=0.0;KeepWithNext=-1;KeepTogether=0;WidowControl=-1;PageBreakBefore=0;OutlineLevel=1}
 $stH1=Ensure-Style 'WR_h1' @{NameFarEast='黑体';NameAscii='Times New Roman';NameOther='Times New Roman';Size=11.5;Bold=-1;Italic=0;Color=0} @{Alignment=0;SpaceBefore=6.0;SpaceAfter=3.0;LineSpacingRule=4;LineSpacing=18.0;LeftIndent=0.0;RightIndent=0.0;FirstLineIndent=0.0;KeepWithNext=-1;KeepTogether=0;WidowControl=-1;PageBreakBefore=0;OutlineLevel=2}
 $stBody=Ensure-Style 'WR_body' @{NameFarEast='宋体';NameAscii='Times New Roman';NameOther='Times New Roman';Size=10.5;Bold=0;Italic=0;Color=0} @{Alignment=3;SpaceBefore=0.0;SpaceAfter=2.0;LineSpacingRule=4;LineSpacing=18.0;LeftIndent=0.0;RightIndent=0.0;FirstLineIndent=21.0;KeepWithNext=0;KeepTogether=0;WidowControl=-1;PageBreakBefore=0;OutlineLevel=10}
 $stLabTitle.NextParagraphStyle=$stBody
 $stH1.NextParagraphStyle=$stBody
 $stEnv=Ensure-Style 'WR_env_item' @{NameFarEast='宋体';NameAscii='Times New Roman';NameOther='Times New Roman';Size=10.5;Bold=0;Italic=0;Color=0} @{Alignment=0;SpaceBefore=0.0;SpaceAfter=2.0;LineSpacingRule=4;LineSpacing=18.0;LeftIndent=0.0;RightIndent=0.0;FirstLineIndent=21.0;KeepWithNext=0;KeepTogether=0;WidowControl=-1;PageBreakBefore=0;OutlineLevel=10}
 $stFigCap=Ensure-Style 'WR_fig_cap' @{NameFarEast='宋体';NameAscii='Times New Roman';NameOther='Times New Roman';Size=9.5;Bold=0;Italic=0;Color=0} @{Alignment=1;SpaceBefore=2.0;SpaceAfter=6.0;LineSpacingRule=4;LineSpacing=14.0;LeftIndent=0.0;RightIndent=0.0;FirstLineIndent=0.0;KeepWithNext=0;KeepTogether=0;WidowControl=-1;PageBreakBefore=0;OutlineLevel=10}
 $stTblCap=Ensure-Style 'WR_tbl_cap' @{NameFarEast='宋体';NameAscii='Times New Roman';NameOther='Times New Roman';Size=9.5;Bold=-1;Italic=0;Color=0} @{Alignment=1;SpaceBefore=6.0;SpaceAfter=4.0;LineSpacingRule=4;LineSpacing=14.0;LeftIndent=0.0;RightIndent=0.0;FirstLineIndent=0.0;KeepWithNext=0;KeepTogether=0;WidowControl=-1;PageBreakBefore=0;OutlineLevel=10}
 $stTblCell=Ensure-Style 'WR_tbl_cell' @{NameFarEast='宋体';NameAscii='Times New Roman';NameOther='Times New Roman';Size=9.5;Bold=0;Italic=0;Color=0} @{Alignment=1;SpaceBefore=1.0;SpaceAfter=1.0;LineSpacingRule=4;LineSpacing=13.5;LeftIndent=0.0;RightIndent=0.0;FirstLineIndent=0.0;KeepWithNext=0;KeepTogether=0;WidowControl=-1;PageBreakBefore=0;OutlineLevel=10}
 $stHdrTblCell=Ensure-Style 'WR_hdr_tbl' @{NameFarEast='宋体';NameAscii='Times New Roman';NameOther='Times New Roman';Size=10.5;Bold=0;Italic=0;Color=0} @{Alignment=1;SpaceBefore=0.0;SpaceAfter=0.0;LineSpacingRule=0;LineSpacing=12.0;LeftIndent=0.0;RightIndent=0.0;FirstLineIndent=0.0;KeepWithNext=0;KeepTogether=0;WidowControl=-1;PageBreakBefore=0;OutlineLevel=10}
 $stImgPara=Ensure-Style 'WR_img_para' @{NameFarEast='宋体';NameAscii='Times New Roman';NameOther='Times New Roman';Size=10.5;Bold=0;Italic=0;Color=0} @{Alignment=1;SpaceBefore=4.0;SpaceAfter=1.0;LineSpacingRule=0;LineSpacing=12.0;LeftIndent=0.0;RightIndent=0.0;FirstLineIndent=0.0;KeepWithNext=0;KeepTogether=0;WidowControl=-1;PageBreakBefore=0;OutlineLevel=10}

 $sec=$target.Sections.Item(1)
 $textWidth=[double]($sec.PageSetup.PageWidth - $sec.PageSetup.LeftMargin - $sec.PageSetup.RightMargin)

 function Append-Paragraph([string]$text,[object]$style,[bool]$pageBreak=$false){
  $endPos=$target.Content.End-1
  $rng=$target.Range($endPos,$endPos)
  $rng.InsertParagraphAfter()
  $p=$target.Paragraphs.Item($target.Paragraphs.Count)
  $pr=$p.Range.Duplicate; $pr.End=$pr.End-1
  $pr.Text=$text
  $p.Style=$style
  $p.Range.Font.Reset(); $p.Range.ParagraphFormat.Reset(); $p.Range.HighlightColorIndex=0
  if($pageBreak){$p.Format.PageBreakBefore=-1}else{$p.Format.PageBreakBefore=0}
  return $p
 }

 function Append-TemplateHeaderTable([string]$expTitle,[string]$major,[string]$stuName,[string]$stuId,[string]$stuClass){
  $endPos=$target.Content.End-1
  $rng=$target.Range($endPos,$endPos)
  $rng.InsertParagraphAfter()
  $p=$target.Paragraphs.Item($target.Paragraphs.Count)
  $p.Style=$stBody; $p.Format.PageBreakBefore=0; $p.Format.KeepWithNext=0; $p.Format.KeepTogether=0
  $tr=$p.Range.Duplicate; $tr.End=$tr.End-1; $tr.Text=''
  $tb=$target.Tables.Add($tr,2,6)
  $tb.AllowAutoFit=$false
  $tb.Rows.Alignment=1
  $tb.TopPadding=2.0; $tb.BottomPadding=2.0; $tb.LeftPadding=$tplPadL; $tb.RightPadding=$tplPadR
  $tb.Shading.Texture=0; $tb.Shading.BackgroundPatternColor=-16777216
  foreach($bIdx in -1,-2,-3,-4,-5,-6){
   $tb.Borders.Item($bIdx).LineStyle=1
   $tb.Borders.Item($bIdx).LineWidth=4
   $tb.Borders.Item($bIdx).Color=-16777216
  }
  $tb.Rows.Item(1).HeightRule=1; $tb.Rows.Item(1).Height=$tplRow1Height; $tb.Rows.Item(1).AllowBreakAcrossPages=0
  $tb.Rows.Item(2).HeightRule=1; $tb.Rows.Item(2).Height=$tplRow2Height; $tb.Rows.Item(2).AllowBreakAcrossPages=0
  $scale = $textWidth / ($tplColWidths | Measure-Object -Sum).Sum
  for($c=1;$c -le 6;$c++){
   $w = [Math]::Round($tplColWidths[$c-1] * $scale, 2)
   $tb.Cell(1,$c).Width=$w
   $tb.Cell(2,$c).Width=$w
  }
  $tb.Cell(1,2).Merge($tb.Cell(1,4))
  $tb.Cell(1,2).Width=[Math]::Round(($tplColWidths[1]+$tplColWidths[2]+$tplColWidths[3])*$scale, 2)

  $vals=@(
   @(1,1,'实验名称',$true), @(1,2,$expTitle,$true), @(1,3,'专  业',$false), @(1,4,$major,$false),
   @(2,1,'姓  名',$false),  @(2,2,$stuName,$false), @(2,3,'学  号',$false), @(2,4,$stuId,$false), @(2,5,'班  级',$false), @(2,6,$stuClass,$false)
  )
  foreach($v in $vals){
   $cell=$tb.Cell([int]$v[0],[int]$v[1])
   $cell.Range.Text=[string]$v[2]
   $cell.VerticalAlignment=1
   $cell.Range.Style=$stHdrTblCell
   $cell.Range.Font.Reset(); $cell.Range.ParagraphFormat.Reset()
   if([bool]$v[3]){$cell.Range.Font.Bold=-1}
   $cell.Shading.Texture=0; $cell.Shading.BackgroundPatternColor=-16777216
  }
  return $tb
 }

 function Append-AcademicTable([object]$b){
  $rs=@($b.rows); $cols=@($rs[0]).Count
  if($cols -lt 1){throw 'Empty table'}
  foreach($row in $rs){if(@($row).Count -ne $cols){throw 'Ragged table'}}
  $tableStyle=if($b.PSObject.Properties.Match('style').Count -and $b.style){[string]$b.style}else{'three-line'}
  $endPos=$target.Content.End-1
  $rng=$target.Range($endPos,$endPos)
  $rng.InsertParagraphAfter()
  $p=$target.Paragraphs.Item($target.Paragraphs.Count)
  $p.Style=$stBody; $p.Format.PageBreakBefore=0; $p.Format.KeepWithNext=0; $p.Format.KeepTogether=0
  $tr=$p.Range.Duplicate; $tr.End=$tr.End-1; $tr.Text=''
  $tb=$target.Tables.Add($tr,$rs.Count,$cols)
  $tb.Shading.Texture=0; $tb.Shading.BackgroundPatternColor=-16777216
  $tb.Rows.Alignment=1
  $tb.TopPadding=3.0; $tb.BottomPadding=3.0; $tb.LeftPadding=4.0; $tb.RightPadding=4.0

  $hasColAligns=$b.PSObject.Properties.Match('col_aligns').Count -and $b.col_aligns
  $hasColWidths=$b.PSObject.Properties.Match('col_widths_pct').Count -and $b.col_widths_pct
  for($ri=0;$ri -lt $rs.Count;$ri++){
   $rowObj=$tb.Rows.Item($ri+1); $rowObj.AllowBreakAcrossPages=0
   for($ci=0;$ci -lt $cols;$ci++){
    $cell=$tb.Cell($ri+1,$ci+1)
    $cell.Range.Text=[string]$rs[$ri][$ci]
    $cell.VerticalAlignment=1
    $cell.Range.Style=$stTblCell
    $cell.Range.Font.Reset(); $cell.Range.ParagraphFormat.Reset()
    if($ri -gt 0 -and $hasColAligns){$cell.Range.ParagraphFormat.Alignment=[int]$b.col_aligns[$ci]}
    if($hasColWidths){$cell.Width=[Math]::Round($textWidth * ([double]$b.col_widths_pct[$ci] / 100.0), 2)}
    $cell.Shading.Texture=0; $cell.Shading.BackgroundPatternColor=-16777216
   }
  }
  $hdr=$tb.Rows.Item(1); $hdr.HeadingFormat=-1
  if($tableStyle -eq 'three-line'){
   foreach($bIdx in -1,-2,-3,-4,-5,-6){$tb.Borders.Item($bIdx).LineStyle=0}
   $tb.Borders.Item(-1).LineStyle=1; $tb.Borders.Item(-1).LineWidth=12; $tb.Borders.Item(-1).Color=0
   $tb.Borders.Item(-3).LineStyle=1; $tb.Borders.Item(-3).LineWidth=12; $tb.Borders.Item(-3).Color=0
   $hdr.Range.Font.Bold=-1
   $hdr.Borders.Item(-3).LineStyle=1; $hdr.Borders.Item(-3).LineWidth=6; $hdr.Borders.Item(-3).Color=0
   if(-not $hasColWidths){$tb.AutoFitBehavior(1)}
   $tb.PreferredWidthType=3; $tb.PreferredWidth=$textWidth
  }else{
   $tb.AllowAutoFit=$false; $tb.PreferredWidthType=3; $tb.PreferredWidth=$textWidth
   foreach($bIdx in -1,-2,-3,-4,-5,-6){$tb.Borders.Item($bIdx).LineStyle=1; $tb.Borders.Item($bIdx).LineWidth=4; $tb.Borders.Item($bIdx).Color=0}
   $hdr.Range.Font.Bold=-1
  }
  return $tb
 }

 function Append-CodeBox([object]$b){
  $codeLines=if($b.PSObject.Properties.Match('lines').Count -and $b.lines){@($b.lines|ForEach-Object{[string]$_})}else{@(([string]$b.text -replace "`r`n","`n" -replace "`r","`n") -split "`n")}
  if($codeLines.Count -lt 1){throw 'Empty code block'}
  $codeLang=if($b.PSObject.Properties.Match('language').Count -and $b.language){([string]$b.language).ToLowerInvariant()}else{'vbscript'}
  $codeSize=if($b.PSObject.Properties.Match('font_size').Count -and $b.font_size){[float]$b.font_size}else{[float]8.5}

  $endPos=$target.Content.End-1
  $rng=$target.Range($endPos,$endPos)
  $rng.InsertParagraphAfter()
  $p=$target.Paragraphs.Item($target.Paragraphs.Count)
  $p.Style=$stBody; $p.Format.PageBreakBefore=0; $p.Format.KeepWithNext=0; $p.Format.KeepTogether=0
  $tr=$p.Range.Duplicate; $tr.End=$tr.End-1; $tr.Text=''
  $tb=$target.Tables.Add($tr,1,1)
  $tb.AllowAutoFit=$false; $tb.PreferredWidthType=3; $tb.PreferredWidth=$textWidth; $tb.Rows.Alignment=1
  $tb.TopPadding=4.0; $tb.BottomPadding=4.0; $tb.LeftPadding=7.5; $tb.RightPadding=7.0
  $tb.Rows.Item(1).AllowBreakAcrossPages=0
  $borderColor=WordRgb 208 215 222
  foreach($bIdx in -1,-2,-3,-4){$tb.Borders.Item($bIdx).LineStyle=1; $tb.Borders.Item($bIdx).LineWidth=6; $tb.Borders.Item($bIdx).Color=$borderColor}
  foreach($bIdx in -5,-6){$tb.Borders.Item($bIdx).LineStyle=0}

  $cell=$tb.Cell(1,1); $cell.Width=$textWidth; $cell.VerticalAlignment=0
  $cell.Shading.Texture=0; $cell.Shading.BackgroundPatternColor=WordRgb 248 249 250
  $joined=$codeLines -join "`r"
  $cell.Range.Text=$joined
  $cr=$target.Range($cell.Range.Start,$cell.Range.Start+$joined.Length)
  $cr.Font.NameAscii='Consolas'; $cr.Font.NameOther='Consolas'; $cr.Font.NameFarEast='微软雅黑'
  $cr.Font.Size=$codeSize; $cr.Font.Bold=0; $cr.Font.Italic=0; $cr.Font.Color=0
  $cr.ParagraphFormat.Alignment=0; $cr.ParagraphFormat.SpaceBefore=0; $cr.ParagraphFormat.SpaceAfter=0
  $cr.ParagraphFormat.LeftIndent=0; $cr.ParagraphFormat.RightIndent=0; $cr.ParagraphFormat.FirstLineIndent=0
  $cr.ParagraphFormat.LineSpacingRule=4; $cr.ParagraphFormat.LineSpacing=[float]($codeSize*1.25)
  $cr.ParagraphFormat.KeepWithNext=0; $cr.ParagraphFormat.KeepTogether=0; $cr.ParagraphFormat.PageBreakBefore=0; $cr.ParagraphFormat.OutlineLevel=10; $cr.ParagraphFormat.WidowControl=-1

  if($codeLang -ne 'plain'){
   if($codeLang -eq 'vbscript' -or $codeLang -eq 'vbs'){
    $pat='(?<comment>''[^\r]*)|(?<string>"(?:""|[^"\r])*")|(?<number>\b\d+(?:\.\d+)?\b)|(?<ident>\b[A-Za-z_][A-Za-z0-9_]*\b)'
   }else{
    $pat='(?<comment>#[^\r]*|//[^\r]*)|(?<string>(?:[rRbBfFuU]{0,2})(?:"(?:\\.|[^"\\\r])*"|''(?:\\.|[^''\\\r])*''))|(?<number>\b(?:0[xX][0-9a-fA-F]+|\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)\b)|(?<ident>\b[A-Za-z_][A-Za-z0-9_]*\b)'
   }
   $rx=[regex]::new($pat)
   $baseStart=$cell.Range.Start; $prevIdent=''
   foreach($m in $rx.Matches($joined)){
    $tt=if($m.Groups['comment'].Success){'comment'}elseif($m.Groups['string'].Success){'string'}elseif($m.Groups['number'].Success){'number'}else{'ident'}
    $nextIdx=$m.Index+$m.Length; $nc=if($nextIdx -lt $joined.Length){$joined.Substring($nextIdx,1)}else{''}
    $cVal=Get-CodeTokenColor $codeLang $tt $m.Value $prevIdent $nc
    if($cVal -ne 0){$target.Range($baseStart+$m.Index,$baseStart+$m.Index+$m.Length).Font.Color=$cVal}
    if($tt -eq 'ident'){$prevIdent=$m.Value}elseif($tt -ne 'comment'){$prevIdent=''}
   }
  }
  return $tb
 }

 function Append-Image([object]$b){
  $p=Append-Paragraph '' $stImgPara $false
  $ir=$p.Range.Duplicate; $ir.End=$ir.End-1
  $pic=$target.InlineShapes.AddPicture([string]$b.path,$false,$true,$ir)
  $pic.LockAspectRatio=-1
  $wCm=if($b.PSObject.Properties.Match('width_cm').Count -and $b.width_cm){[double]$b.width_cm}else{13.4}
  $pic.Width=$wCm*28.3464567
  if($b.PSObject.Properties.Match('max_height_cm').Count -and $b.max_height_cm){
   $maxH=[double]$b.max_height_cm*28.3464567
   if($pic.Height -gt $maxH){$pic.Height=$maxH}
  }
  return @{para=$p; pic=$pic}
 }

 # 4. Assemble all experiments & track table/figure bindings for deterministic zero-token pagination cleanup
 $codeBoxCount=0; $imgCount=0; $dataTableCount=0
 $tblPairs=@(); $figPairs=@(); $expSpans=@()
 $studentMeta=$planData.student
 foreach($exp in $planData.experiments){
  $pTitle=Append-Paragraph ([string]$exp.banner) $stLabTitle $true
  $expStartP=$pTitle
  $expPics=@(); $expLastP=$pTitle
  Append-TemplateHeaderTable ([string]$exp.title) ([string]$studentMeta.major) ([string]$studentMeta.name) ([string]$studentMeta.student_id) ([string]$studentMeta.class) | Out-Null

  $pendingTblCap=$null; $pendingImg=$null
  foreach($b in $exp.blocks){
   switch([string]$b.kind){
    'h1'             {$expLastP=Append-Paragraph ([string]$b.text) $stH1 $false; $pendingTblCap=$null; $pendingImg=$null}
    'body'           {$expLastP=Append-Paragraph ([string]$b.text) $stBody $false; $pendingTblCap=$null; $pendingImg=$null}
    'env_item'       {$expLastP=Append-Paragraph ([string]$b.text) $stEnv $false; $pendingTblCap=$null; $pendingImg=$null}
    'table_caption'  {$expLastP=Append-Paragraph ([string]$b.text) $stTblCap $false; $pendingTblCap=$expLastP; $pendingImg=$null}
    'figure_caption' {
     $expLastP=Append-Paragraph ([string]$b.text) $stFigCap $false
     if($pendingImg){$figPairs+=,@{imgPara=$pendingImg.para; pic=$pendingImg.pic; capPara=$expLastP}; $pendingImg=$null}
    }
    'table'          {
     $tb=Append-AcademicTable $b; $dataTableCount++
     if($pendingTblCap){$tblPairs+=,@{capPara=$pendingTblCap; tbl=$tb}; $pendingTblCap=$null}
     $expLastP=$target.Paragraphs.Item($target.Paragraphs.Count)
    }
    'code'           {Append-CodeBox $b | Out-Null; $codeBoxCount++; $expLastP=$target.Paragraphs.Item($target.Paragraphs.Count); $pendingTblCap=$null; $pendingImg=$null}
    'image'          {
     $im=Append-Image $b; $imgCount++
     $pendingImg=$im; $expPics+=$im.pic; $expLastP=$im.para
    }
   }
  }
  $expSpans+=,@{title=[string]$exp.banner; startP=$expStartP; endP=$expLastP; pics=$expPics}
 }

 # Remove trailing empty paragraph if Word added one
 $lastP=$target.Paragraphs.Item($target.Paragraphs.Count)
 if(($lastP.Range.Text.Trim([char]13,[char]7,[char]32) -eq '') -and (-not $lastP.Range.Information(12)) -and ($lastP.Range.InlineShapes.Count -eq 0)){
  $delR=$target.Range($lastP.Range.Start-1,$lastP.Range.End-1)
  $delR.Delete() | Out-Null
 }

  # 5. Deterministic Zero-Token Auto-Pagination Fixer (walks fresh live Word COM ranges — immune to reference drift!)
 $autoFixes=@()
 $null=$target.Fields.Update()
 $target.Repaginate()

 for($pass=1;$pass -le 3;$pass++){
  $changed=$false
  # Fix A: Never allow a table caption ("表 X-Y ...") or 1-row table header to orphan at the bottom of a page!
  for($ti=1;$ti -le $target.Tables.Count;$ti++){
   $tb=$target.Tables.Item($ti)
   $prevR=$tb.Range.Previous(4,1)  # wdParagraph=4
   if(-not $prevR){continue}
   $capTxt=$prevR.Text.Trim([char]13,[char]7,[char]32)
   if($capTxt -match '^表\s*\d+-\d+'){
    $pCap=[int]$prevR.Information(3)
    $pR1=[int]$tb.Rows.Item(1).Range.Information(3)
    $pR2=if($tb.Rows.Count -ge 2){[int]$tb.Rows.Item(2).Range.Information(3)}else{$pR1}
    if(($pCap -ne $pR1) -or ($pCap -ne $pR2)){
     if($prevR.ParagraphFormat.PageBreakBefore -ne -1){
      $prevR.ParagraphFormat.PageBreakBefore=-1
      $autoFixes+="TableCaptionPageBreak: $capTxt (cap p$pCap -> r1 p$pR1, r2 p$pR2)"
      $changed=$true
      $target.Repaginate()
     }
    }
   }
  }

  # Fix B: Never allow an inline image and its following "图 X-Y ..." caption to split across pages!
  $changedB=$false
  $pCount=$target.Paragraphs.Count
  for($pi=1;$pi -lt $pCount;$pi++){
   $pImgObj=$target.Paragraphs.Item($pi)
   if($pImgObj.Range.InlineShapes.Count -gt 0){
    $pCapObj=$target.Paragraphs.Item($pi+1)
    $capTxt=$pCapObj.Range.Text.Trim([char]13,[char]7,[char]32)
    if($capTxt -match '^图\s*\d+-\d+'){
     $pgI=[int]$pImgObj.Range.Information(3)
     $pgC=[int]$pCapObj.Range.Information(3)
     if($pgI -ne $pgC -and $pImgObj.Format.PageBreakBefore -ne -1){
      $pImgObj.Format.PageBreakBefore=-1
      $autoFixes+="FigureCaptionPageBreak: $capTxt (img p$pgI -> cap p$pgC)"
      $changedB=$true
      $target.Repaginate()
     }
    }
   }
  }

  # Fix C: Pull sparse <140-char trailing orphan tails at the end of a lab back onto the previous page by gently scaling last 1-2 images!
  $changedC=$false
  $bannerIdx=@()
  for($pi=1;$pi -le $target.Paragraphs.Count;$pi++){
   $pt=$target.Paragraphs.Item($pi).Range.Text.Trim([char]13,[char]7,[char]32)
   if($pt -match '^实验[一二三四]'){ $bannerIdx+=$pi }
  }
  for($bi=0;$bi -lt $bannerIdx.Count;$bi++){
   $sIdx=$bannerIdx[$bi]
   $eIdx=if($bi -lt $bannerIdx.Count-1){$bannerIdx[$bi+1]-1}else{$target.Paragraphs.Count}
   $firstPg=[int]$target.Paragraphs.Item($sIdx).Range.Information(3)
   $lastPg=[int]$target.Paragraphs.Item($eIdx).Range.Information(3)
   if($lastPg -le $firstPg){continue}
   $tailChars=0; $tailHasObj=$false; $spanPics=@()
   for($pi=$sIdx;$pi -le $eIdx;$pi++){
    $po=$target.Paragraphs.Item($pi)
    if($po.Range.InlineShapes.Count -gt 0){
     for($si=1;$si -le $po.Range.InlineShapes.Count;$si++){$spanPics+=$po.Range.InlineShapes.Item($si)}
    }
    if([int]$po.Range.Information(3) -eq $lastPg){
     if($po.Range.Information(12) -or $po.Range.InlineShapes.Count -gt 0){$tailHasObj=$true}
     else{$tailChars+=$po.Range.Text.Trim([char]13,[char]7,[char]32).Length}
    }
   }
   if((-not $tailHasObj) -and $tailChars -gt 0 -and $tailChars -lt 140 -and $spanPics.Count -gt 0){
    $minW=[double](9.8 * 28.3464567)
    $nShrink=[Math]::Min(2,$spanPics.Count)
    $didShrink=$false
    for($k=1;$k -le $nShrink;$k++){
     $picObj=$spanPics[$spanPics.Count-$k]
     $newW=[double][Math]::Max($minW, [double]$picObj.Width * 0.88)
     if($newW -lt ([double]$picObj.Width - 1.0)){$picObj.Width=$newW; $didShrink=$true}
    }
    if($didShrink){
     $autoFixes+="SparseTailPull: $($target.Paragraphs.Item($sIdx).Range.Text.Trim()) (p$lastPg had $tailChars chars)"
     $changedC=$true
     $target.Repaginate()
    }
   }
  }
  if(-not ($changed -or $changedB -or $changedC)){break}
 }

 # Recompute accurate page map AFTER final auto-pagination
 $pageMap=@()
 foreach($p in $target.Paragraphs){
  $t=$p.Range.Text.Trim([char]13,[char]7)
  if($t -match '^(实验[一二三四]|一、|二、|三、|四、|五、|图 \d+-\d+|表 \d+-\d+)'){
   $pageMap+=,[ordered]@{page=$p.Range.Information(3);style=$p.Style.NameLocal;text=$t.Substring(0,[Math]::Min(64,$t.Length))}
  }
 }

 # 6. Structural & content verification
 $errors=@()
 $allText=$target.Content.Text
 if($allText.IndexOf([char]0x3000) -ge 0){$errors+='Document contains forbidden U+3000 full-width space'}
 if($allText.IndexOf([char]0x2007) -ge 0){$errors+='Document contains forbidden U+2007 figure space'}
 foreach($req in $planData.required){if(-not $allText.Contains([string]$req)){$errors+="Missing required text: $req"}}
 foreach($forb in $planData.forbidden){if($allText.Contains([string]$forb)){$errors+="Forbidden text found: $forb"}}
 if((Get-FileHash -LiteralPath $Source -Algorithm SHA256).Hash -ne $sourceHash){$errors+='Source template SHA-256 changed!'}
 if((ConvertTo-Json -InputObject (Geometry $target) -Compress) -ne (ConvertTo-Json -InputObject $origGeometry -Compress)){$errors+='Section geometry drifted from template!'}

 $pages=$target.ComputeStatistics(2)
 $qa=[ordered]@{
  source=$Source; source_sha256=$sourceHash; out=$Out;
  pages=$pages; sections=$target.Sections.Count; tables=$target.Tables.Count;
  data_tables=$dataTableCount; code_boxes=$codeBoxCount; inline_images=$target.InlineShapes.Count;
  auto_fixes=$autoFixes; errors=$errors; page_map=$pageMap
 }
 Write-WordJson -Value $qa -Path ($Out+'.qa.json')
 if($errors.Count -gt 0){throw ('Verification failed: '+($errors -join '; '))}

 function Set-DocProp([object]$d,[string]$propName,[string]$val){
  try{
   $bps=$d.BuiltInDocumentProperties
   $item=$bps.GetType().InvokeMember('Item',[Reflection.BindingFlags]::GetProperty,$null,$bps,@($propName))
   $item.GetType().InvokeMember('Value',[Reflection.BindingFlags]::SetProperty,$null,$item,@($val)) | Out-Null
  }catch{}
 }
 Set-DocProp $target 'Author' ([string]$studentMeta.name)
 Set-DocProp $target 'Title' ([string]$cov.course)
 $target.Save()
 if($PdfOut){
  [IO.Directory]::CreateDirectory((Split-Path -Parent $PdfOut)) | Out-Null
  $target.ExportAsFixedFormat($PdfOut,17)
 }
 $target.Close(0); $target=$null
 Move-Item -LiteralPath $tmp -Destination $Out -Force; $tmp=$null
 Write-Output ("BUILD PASS pages={0} tables={1} code_boxes={2} images={3} auto_fixes={4} errors=0" -f $pages,$qa.tables,$codeBoxCount,$qa.inline_images,$autoFixes.Count)
 foreach($af in $autoFixes){Write-Output ("  AUTO_FIX: " + $af)}
}catch{
 Write-Output $_.ScriptStackTrace
 throw
}finally{
 if($target){try{$target.Close(0)}catch{}}
 if($doc){try{$doc.Close(0)}catch{}}
 if($app){
  try{$app.Quit(0)}catch{}
  try{[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app)}catch{}
 }
 [GC]::Collect(); [GC]::WaitForPendingFinalizers()
 if($tmp -and (Test-Path -LiteralPath $tmp)){Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue}
}
