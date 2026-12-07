# Genera web/index.html a partir de ../matriz-sst.html (el mismo código del aplicativo en Claude).
# Uso:  powershell -ExecutionPolicy Bypass -File build.ps1
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$src  = Join-Path (Split-Path -Parent $here) 'matriz-sst.html'
$body = [IO.File]::ReadAllText($src, [Text.Encoding]::UTF8)
$head = @'
<!doctype html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<meta name="robots" content="noindex,nofollow">
<style>:root{color-scheme:light;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}body{margin:0;font:14px/1.45 system-ui,-apple-system,"Segoe UI",sans-serif}img{max-width:100%}[hidden]{display:none!important}</style>
<script src="config.js"></script>
</head>
<body>
'@
$out = $head + $body + "`n</body>`n</html>`n"
[IO.File]::WriteAllText((Join-Path $here 'index.html'), $out, (New-Object Text.UTF8Encoding $false))
# version.txt: las páginas abiertas lo consultan para recargarse cuando hay versión nueva
$build = [regex]::Match($body, 'const BUILD="([^"]+)"').Groups[1].Value
if ($build) { [IO.File]::WriteAllText((Join-Path $here 'version.txt'), $build, (New-Object Text.UTF8Encoding $false)) }
"index.html generado ($([math]::Round($out.Length/1024)) KB)"
