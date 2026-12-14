$ErrorActionPreference = 'Stop'

$out = Join-Path $PSScriptRoot 'groundtruth.txt'
$tests = @(
  '(a)/(b)',
  '\frac{a}{b}',
  'sqrt(x)',
  '\sqrt{x}',
  'root(3)(x)',
  'x^2',
  'x_i',
  'x_i^2',
  'sum_(i=1)^n i',
  'int_0^inf f(x)dx',
  'lim_(x rarr 0) f(x)',
  '[(a+b)]',
  '{(x)}',
  'abs(x)',
  '[[a,b],[c,d]]',
  'cases(x,x>0;y,else)',
  'hat(x)',
  'bar(x)',
  'vec(x)',
  'dot(x)',
  'tilde(x)',
  'text(hello world)',
  '\alpha+\beta',
  'bbR',
  'overline(AB)',
  'underline(x)',
  'overbrace(AB)',
  'underbrace(AB)',
  '(n\atop k)',
  'a quad b',
  'f(x)=x^2+1',
  'x rarr y',
  'binom(n,k)'
)

$w = New-Object -ComObject Word.Application
$w.Visible = $false
$doc = $w.Documents.Add()
$sb = New-Object System.Text.StringBuilder

foreach ($t in $tests) {
  [void]$sb.AppendLine("===== $t =====")
  try {
    $p = $doc.Content.Paragraphs.Add()
    $r = $p.Range
    $r.Text = $t
    $om = $doc.OMaths.Add($r)
    $om.BuildUp() | Out-Null
    $xml = $om.Range.WordOpenXML
    [void]$sb.AppendLine($xml)
    [void]$sb.AppendLine("---- linearized ----")
    $om.Linearize() | Out-Null
    [void]$sb.AppendLine($om.Range.Text)
  } catch {
    [void]$sb.AppendLine("FAILED: " + $_.Exception.Message)
  }
}

[System.IO.File]::WriteAllText($out, $sb.ToString(), [System.Text.Encoding]::UTF8)
$doc.Close(0)
$w.Quit()
Write-Output "WROTE $out"
