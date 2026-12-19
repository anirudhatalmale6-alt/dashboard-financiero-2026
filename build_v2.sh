#!/bin/sh
# Genera nuevo.html (diseño 2, pestañas) a partir de index.html: mismo codigo y calculos,
# mas la capa de diseño v2.css + v2.js. Correr despues de cada cambio en index.html.
cd "$(dirname "$0")"
python3 - <<'PY'
s=open('index.html',encoding='utf8').read()
assert s.count('</head>')==1 and s.count('</body>')==1
s=s.replace('<title>Dashboard Financiero Martin 2026</title>','<title>Dashboard Financiero · Diseño 2</title>')
s=s.replace('</head>','<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap" rel="stylesheet">\n<link rel="stylesheet" href="v2.css?v=2">\n</head>')
s=s.replace('</body>','<script src="v2.js?v=2"></script>\n</body>')
open('nuevo.html','w',encoding='utf8').write(s)
print('nuevo.html ok')
PY
