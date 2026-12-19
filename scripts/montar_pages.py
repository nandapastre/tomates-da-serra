"""
Gera a versão publicada no GitHub Pages (docs/index.html) a partir de app/index.html.

    python3 scripts/montar_pages.py

O endereço da planilha (o app da Web do Apps Script) NÃO fica no código:
cada aparelho recebe ele uma vez pelo link de configuração
https://nandapastre.github.io/tomates-da-serra/#api=ENDERECO
"""
import pathlib

raiz = pathlib.Path(__file__).resolve().parent.parent
html = (raiz / "app" / "index.html").read_text(encoding="utf-8")

cabeca = """<link rel="manifest" href="manifest.webmanifest">
<link rel="icon" href="img/icone-192.png">
<link rel="apple-touch-icon" href="img/icone-192.png">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-title" content="Tomates">"""
html = html.replace("<!--PAGES_HEAD-->", cabeca)
html = html.replace("<!--PAGES_FIM-->", """<script>
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(function(){});
</script>""")
assert "script.google.com/macros/s/AK" not in html, "O endereço da planilha não pode ir para o código público"

(raiz / "docs" / "index.html").write_text(html, encoding="utf-8")
print("docs/index.html gerado,", len(html), "caracteres")
