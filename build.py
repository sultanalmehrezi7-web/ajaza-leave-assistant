import pathlib
root = pathlib.Path(__file__).parent
html = (root/'Index.html').read_text()
logic = (root/'Logic.gs').read_text()
adapter = (root/'preview-env.js').read_text()
assert '</script' not in logic and '</script' not in adapter
inject = '<script>\n' + logic + '\n</script>\n<script>\n' + adapter + '\n</script>'
out = html.replace('<!--PREVIEW_INJECT-->', inject).replace('<title>Ajaza · Leave Management</title>', '<title>Ajaza · Leave Management (Local preview)</title>')
(root/'build'/'Ajaza_Preview.html').write_text(out)
print('built', len(out))
