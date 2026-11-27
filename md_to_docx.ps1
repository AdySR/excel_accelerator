# Converts README.md to a Word file, using a tiny Markdown->HTML step and Word itself.
# Usage: pwsh md_to_docx.ps1 README.md README.docx
param($md, $docx)
$ErrorActionPreference = 'Stop'
$md = (Resolve-Path $md).Path
$docx = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($docx)
$html = [IO.Path]::ChangeExtension($docx, '.tmp.html')
$py = @'
import html, re, sys
def inline(t):
    t = html.escape(t, quote=False)
    t = re.sub(r'`([^`]+)`', r'<code>\1</code>', t)
    t = re.sub(r'\*\*([^*]+)\*\*', r'<b>\1</b>', t)
    t = re.sub(r'\*([^*]+)\*', r'<i>\1</i>', t)
    return t
lines = open(sys.argv[1], encoding='utf-8').read().splitlines()
out, i = [], 0
while i < len(lines):
    l = lines[i]
    if l.startswith('```'):
        j = i + 1; buf = []
        while j < len(lines) and not lines[j].startswith('```'): buf.append(html.escape(lines[j])); j += 1
        out.append('<pre>' + '\n'.join(buf) + '</pre>'); i = j + 1; continue
    if l.startswith('|'):
        rows = []
        while i < len(lines) and lines[i].startswith('|'): rows.append(lines[i]); i += 1
        cells = [[c.strip() for c in r.strip().strip('|').split('|')] for r in rows if not re.match(r'^\|[\s:|-]+\|$', r)]
        t = '<table>' + ''.join('<tr>' + ''.join(('<th>%s</th>' if k == 0 else '<td>%s</td>') % inline(c) for c in row) + '</tr>' for k, row in enumerate(cells)) + '</table>'
        out.append(t); continue
    m = re.match(r'^(#{1,6}) (.*)', l)
    if m: out.append('<h%d>%s</h%d>' % (len(m.group(1)), inline(m.group(2)), len(m.group(1)))); i += 1; continue
    if re.match(r'^\s*([-*]|\d+\.) ', l):
        tag = 'ol' if re.match(r'^\s*\d+\.', l) else 'ul'; items = []
        while i < len(lines) and re.match(r'^\s*([-*]|\d+\.) ', lines[i]):
            items.append('<li>%s</li>' % inline(re.sub(r'^\s*([-*]|\d+\.) ', '', lines[i]))); i += 1
        out.append('<%s>%s</%s>' % (tag, ''.join(items), tag)); continue
    if l.startswith('>'): out.append('<blockquote>%s</blockquote>' % inline(l.lstrip('> '))); i += 1; continue
    if l.strip() == '---': out.append('<hr>'); i += 1; continue
    if l.strip(): out.append('<p>%s</p>' % inline(l))
    i += 1
css = ('body{font-family:Calibri;font-size:11pt} table{border-collapse:collapse;margin:6pt 0} '
       'td,th{border:1px solid #999;padding:3pt 5pt;vertical-align:top;font-size:10pt} th{background:#DCE6F1} '
       'code,pre{font-family:Consolas;font-size:9.5pt} pre{background:#F2F2F2;padding:6pt} '
       'blockquote{border-left:3px solid #C00000;padding-left:8pt;color:#333} h1{color:#1F3864} h2{color:#2E75B6}')
open(sys.argv[2], 'w', encoding='utf-8').write('<html><head><meta charset="utf-8"><style>%s</style></head><body>%s</body></html>' % (css, '\n'.join(out)))
'@
$tmpPy = [IO.Path]::ChangeExtension($docx, '.tmp.py')
Set-Content -LiteralPath $tmpPy -Value $py -Encoding utf8
python -I $tmpPy $md $html
$w = New-Object -ComObject Word.Application; $w.Visible = $false
try {
  $d = $w.Documents.Open($html, $false, $true)
  $d.SaveAs2($docx, 16)   # 16 = Word document (.docx)
  $d.Close($false)
} finally { $w.Quit(); Remove-Item -LiteralPath $html, $tmpPy }
"saved $docx"

