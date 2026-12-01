param(
 [Parameter(Mandatory=$true)][string]$WorkDir,
 [ValidateSet('Auto','PowerShell7','WindowsPowerShell')][string]$Runtime='Auto'
)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'word_runtime.ps1')
Invoke-WordRuntime -Runtime $Runtime -ScriptPath $PSCommandPath -BoundParameters $PSBoundParameters
$WorkDir=[IO.Path]::GetFullPath($WorkDir)
[IO.Directory]::CreateDirectory($WorkDir)|Out-Null
$engine=Join-Path $PSScriptRoot 'word_report.ps1'
$source=Join-Path $WorkDir 'fixture.docx';$profile=Join-Path $WorkDir 'profile.json'
$app=$null;$doc=$null
try{
 $app=New-Object -ComObject Word.Application;$app.Visible=$false;$app.DisplayAlerts=0
 $doc=$app.Documents.Add();$doc.Content.Text="封面文本`r目录`r一级样例`r二级样例`r正文样例`r"
 $doc.Content.Font.NameFarEast='宋体';$doc.Content.Font.NameAscii='Times New Roman';$doc.Content.Font.NameOther='Times New Roman';$doc.Content.Font.Size=12
 $doc.Paragraphs.Item(1).Range.Font.Size=24
 $doc.Paragraphs.Item(3).Range.Font.Size=16;$doc.Paragraphs.Item(3).Range.Font.Bold=-1
 $doc.Paragraphs.Item(3).Format.OutlineLevel=1
 $doc.Paragraphs.Item(4).Range.Font.Size=14;$doc.Paragraphs.Item(4).Format.OutlineLevel=2
 $doc.Paragraphs.Item(5).Format.FirstLineIndent=24
 Save-WordDocx -Document $doc -Path $source
}finally{if($doc){$doc.Close(0)};if($app){$app.Quit()}}
$hash=(Get-FileHash $source).Hash
& $engine -Mode inspect -Source $source -Out $profile -Runtime $Runtime
$p=Get-Content $profile -Raw -Encoding UTF8|ConvertFrom-Json
if($p.paragraphs[2].font.Size -ne 16 -or $p.paragraphs[4].paragraph.FirstLineIndent -ne 24){throw 'Direct format extraction failed'}
$cache=& $engine -Mode inspect -Source $source -Out $profile -Runtime $Runtime
if($cache -notcontains 'CACHE HIT'){throw 'Cache reuse failed'}
# A profile cached by the old 5.1 writer must remain Python-readable on a cache hit.
[IO.File]::WriteAllText($profile,[IO.File]::ReadAllText($profile),[Text.UTF8Encoding]::new($true))
$legacyCache=& $engine -Mode inspect -Source $source -Out $profile -Runtime $Runtime
if($legacyCache -notcontains 'CACHE HIT' -or [IO.File]::ReadAllBytes($profile)[0] -eq 239){throw 'Legacy cache BOM normalization failed'}
$plan=@{
 replace_from='目录';roles=@{
  title=@{sample=2;outline=10};h1=@{sample=3;outline=1};body=@{sample=5;outline=10}
  formula=@{sample=5;outline=10;paragraph=@{Alignment=1;FirstLineIndent=0}}
  tbl=@{sample=5;outline=10;font=@{Size=10.5};paragraph=@{Alignment=1;FirstLineIndent=0}}
 }
 cover_cells=@();blocks=@(
  @{kind='toc';role='title';text='目录'},
  @{kind='text';role='h1';text='一、验收'},
  @{kind='text';role='body';text='中文直接格式保真验证。'},
  @{kind='code';role='body';language='python';lines=@('# 语法高亮测试','for i in range(3):','    msg = "ok"')},
  @{kind='equation';role='formula';text='min(C_"max"), C_"max" ≥ S(u) + p(u)';number='(1)'},
  @{kind='table';role='tbl';style='three-line';rows=@(@('列一','列二'),@('甲','11'),@('乙','55'))}
 )
 required=@('封面文本','中文直接格式保真验证','range(3)','(1)','列一','55');forbidden=@('未填占位符')
}
$path=Join-Path $WorkDir 'plan.json';Write-WordJson -Value $plan -Path $path
$output=Join-Path $WorkDir 'result.docx'
& $engine -Mode build -Source $source -Plan $path -Out $output -Runtime $Runtime
$qa=Get-Content ($output+'.qa.json') -Raw -Encoding UTF8|ConvertFrom-Json
if($qa.errors.Count -or $qa.toc -ne 1 -or $qa.omaths -ne 1 -or $qa.tables -ne 2 -or $qa.code_boxes -ne 1 -or $qa.checked_text_blocks -ne 2){throw 'Build verification failed'}
# Verify code box (Table 1), three-line table (Table 2) & native OMML equation directly in the built DOCX
$app=$null;$doc=$null
try{
 $app=New-Object -ComObject Word.Application;$app.Visible=$false;$app.DisplayAlerts=0
 $doc=$app.Documents.Open($output,$false,$true,$false)
 if($doc.OMaths.Count -ne 1){throw 'Expected 1 native OMath equation'}
 $codeTb=$doc.Tables.Item(1)
 if($codeTb.Rows.Count -ne 1 -or $codeTb.Columns.Count -ne 1 -or $codeTb.Borders.Item(-1).LineStyle -ne 1 -or $codeTb.Cell(1,1).Shading.BackgroundPatternColor -ne (248+249*256+250*65536)){throw 'Code box table formatting mismatch'}
 $codeCell=$codeTb.Cell(1,1)
 if($codeCell.Range.Paragraphs.Item(1).Format.KeepWithNext -ne 0 -or $codeCell.Range.Paragraphs.Item(1).Format.KeepTogether -ne 0){throw 'Unexpected pagination flag on code box paragraph'}
 if($codeCell.Range.Paragraphs.Item(1).Range.Characters.Item(1).Font.Color -ne (0+128*256+0*65536)){throw 'Expected VS Code Light+ green comment color'}
 if($codeCell.Range.Paragraphs.Item(2).Range.Characters.Item(1).Font.Color -ne (175+0*256+219*65536)){throw 'Expected VS Code Light+ purple control keyword color'}
 $tb=$doc.Tables.Item(2)
 if($tb.Borders.Item(-2).LineStyle -ne 0 -or $tb.Borders.Item(-1).LineStyle -ne 1 -or $tb.Rows.Item(1).Borders.Item(-3).LineStyle -ne 1 -or $tb.Rows.Item(1).Range.Font.Bold -ne -1){throw 'Three-line table formatting mismatch'}
 if($tb.Rows.Item(1).Range.ParagraphFormat.KeepWithNext -ne 0){throw 'Unexpected KeepWithNext black-square flag on table header cell'}
}finally{if($doc){$doc.Close(0)};if($app){$app.Quit()}}
# Verify special-whitespace guard rejects U+3000 and U+2007 in generated blocks
$badSpacePlan=@{
 replace_from='目录';roles=@{body=@{sample=5;outline=10}};cover_cells=@()
 blocks=@(@{kind='text';role='body';text=('图1-1'+[char]0x3000+'全角空格测试')})
 required=@();forbidden=@()
}
Write-WordJson -Value $badSpacePlan -Path $path
$spaceRejected=$false
try{& $engine -Mode build -Source $source -Plan $path -Out (Join-Path $WorkDir 'bad_space.docx') -Runtime $Runtime}catch{$spaceRejected=$_.Exception.Message -match 'special whitespace'}
if(-not $spaceRejected -or (Test-Path (Join-Path $WorkDir 'bad_space.docx'))){throw 'Special-whitespace fail-closed check failed'}
$plan.roles.body.font=@{Size=9999999}
Write-WordJson -Value $plan -Path $path
$rejected=$false
try{& $engine -Mode build -Source $source -Plan $path -Out (Join-Path $WorkDir 'must_not_exist.docx') -Runtime $Runtime}catch{$rejected=$_.Exception.Message -match 'mixed font'}
if(-not $rejected -or (Test-Path (Join-Path $WorkDir 'must_not_exist.docx'))){throw 'Mixed-format fail-closed check failed'}
if((Get-FileHash $source).Hash -ne $hash){throw 'Source mutation'}
Write-WordJson -Value @{passed=9;runtime=$PSVersionTable.PSVersion.ToString();checks=@('effective direct formatting','SHA256 cache reuse','real TOC and role verification','VS Code Light+ syntax-highlighted 1x1 code box with zero pagination black-squares','native OMML equation with right-aligned number','academic three-line table formatting without cell KeepWithNext marks','special-whitespace rejection','mixed-value rejection','source hash unchanged')} -Path (Join-Path $WorkDir 'test_result.json')
Write-Output 'TEST PASS: 9 behavioral checks'
