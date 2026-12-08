param([Parameter(Mandatory=$true)][string]$DocumentPath,[string]$PdfPath='',
      [ValidateSet('Update','Render')][string]$Mode='Update',[string]$CachePath='')
$ErrorActionPreference='Stop'
$word=[Activator]::CreateInstance([type]::GetTypeFromProgID('Word.Application'))
$previousLinks=$word.Options.UpdateLinksAtOpen
try {
 $word.Visible=$false; $word.DisplayAlerts=0; $word.AutomationSecurity=3
 $word.Options.UpdateLinksAtOpen=$false
 $doc=$word.Documents.Open($DocumentPath,$false,($Mode -eq 'Render'),$false)
 try {
  $doc.Repaginate()
  foreach($toc in $doc.TablesOfContents){
   if($Mode -eq 'Update'){$toc.Update()}else{$toc.UpdatePageNumbers()}
  }
  foreach($section in $doc.Sections){
   foreach($footer in $section.Footers){
    foreach($field in $footer.Range.Fields){if($field.Type -eq 33 -or $field.Type -eq 26){$field.Update() | Out-Null}}
   }
  }
  $doc.Repaginate()
  if($Mode -eq 'Update'){$doc.Save()}
  if($CachePath){
   $doc.Bookmarks.ShowHidden=$true;$pages=[ordered]@{}
   foreach($bm in $doc.Bookmarks){
    if($bm.Name.StartsWith('_Toc')){$br=$bm.Range.Duplicate;$br.Collapse(1);$pages[$bm.Name]=$br.Information(3)}
   }
   [pscustomobject]@{pages=$doc.ComputeStatistics(2);bookmarks=$pages} |
    ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $CachePath -Encoding UTF8
  }
  if($PdfPath){$doc.ExportAsFixedFormat($PdfPath,17)}
 } finally {$doc.Close(0)}
} finally {$word.Options.UpdateLinksAtOpen=$previousLinks;$word.Quit()}
