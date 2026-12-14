import openpyxl, json, sys, html
from openpyxl.utils import get_column_letter as L, column_index_from_string as CI
wb = openpyxl.load_workbook('5d_JZ_Demo_26_27.xlsx')
wbv = openpyxl.load_workbook('5d_JZ_Demo_26_27.xlsx', data_only=True)
SHEETS = [s for s in wb.sheetnames if s != 'nf-Liste']
def render(sheet, rows, maxcol, sel, hl={}, dropdown=None, widths={}, wrap=set(), rowh={}, edit=None, out=''):
    ws = wb[sheet]; wv = wbv[sheet]
    cols = list(range(1, maxcol+1))
    def cw(c):
        l = L(c)
        if l in widths: return widths[l]
        d = ws.column_dimensions.get(l); w = d.width if d and d.width else 9
        return int(w*7+5)
    tw = 40 + sum(cw(c) for c in cols)
    h = [f'<table style="width:{tw}px"><tr><th class=corner></th>' + ''.join(f'<th class="ch{" on" if L(c)==sel.rstrip("0123456789") else ""}" style="width:{cw(c)}px">{L(c)}</th>' for c in cols) + '</tr>']
    for r in rows:
        rh = rowh.get(r, 21)
        h.append(f'<tr style="height:{rh}px"><th class="rh{" on" if str(r)==sel.lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ") else ""}">{r}</th>')
        skip = 0
        for c in cols:
            if skip: skip -= 1; continue
            ref = f'{L(c)}{r}'; cell = ws[ref]; v = wv[ref].value
            span = 1
            for mr in ws.merged_cells.ranges:
                if mr.min_row == r and mr.min_col == c and mr.max_row == r:
                    span = min(mr.max_col, maxcol) - c + 1
            skip = span - 1
            if edit and ref == edit[0]: v = edit[1]
            st = []
            if cell.fill and cell.fill.fill_type and cell.fill.fgColor.rgb and isinstance(cell.fill.fgColor.rgb, str) and cell.fill.fgColor.rgb not in ('00000000',):
                st.append('background:#' + cell.fill.fgColor.rgb[-6:])
            if cell.font.b: st.append('font-weight:700')
            if cell.font.sz and cell.font.sz != 11: st.append(f'font-size:{cell.font.sz*1.25:.0f}px')
            if cell.font.color is not None and isinstance(cell.font.color.rgb, str) and cell.font.color.rgb not in ('FF000000',): st.append('color:#' + cell.font.color.rgb[-6:])
            al = cell.alignment.horizontal
            if isinstance(v, (int, float)) and not al: al = 'right'
            if al in ('center', 'right'): st.append('text-align:' + al)
            if ref in hl: st.append(hl[ref])
            if ref == 'D1': st.append('overflow:visible;z-index:2')
            cls = 'sel' if ref == sel else ''
            if ref in wrap: cls += ' wrap'
            txt = '' if v is None else html.escape(str(v))
            if isinstance(v, str) and v.startswith('='): txt = ''
            extra = ''
            if dropdown and ref == dropdown[0]:
                extra = '<span class=ddb>▾</span><div class=dd>' + ''.join(f'<div class="{"hov" if i==dropdown[2] else ""}">{html.escape(x)}</div>' for i,x in enumerate(dropdown[1])) + '</div>'
            h.append(f'<td colspan={span} class="{cls}" style="{";".join(st)}">{txt}{extra}</td>')
        h.append('</tr>')
    h.append('</table>')
    fv = edit[1] if edit and edit[0]==sel else (wv[sel].value if wv[sel].value is not None else '')
    tabs = ''.join(f'<span class="tab{" act" if s==sheet else ""}">{html.escape(s)}</span>' for s in SHEETS)
    page = f'''<!DOCTYPE html><html><head><meta charset=utf-8><style>
body{{margin:0;font-family:"Segoe UI",Calibri,Inter,Arial,sans-serif;font-size:14px;background:#fff;width:1440px;height:900px;overflow:hidden;display:flex;flex-direction:column}}
.title{{background:#107c41;color:#fff;height:36px;display:flex;align-items:center;justify-content:center;font-size:14px;position:relative}}
.title b{{position:absolute;left:14px;font-weight:600}}
.rib{{background:#f3f3f3;border-bottom:1px solid #ddd;height:34px;display:flex;align-items:center;gap:22px;padding-left:16px;font-size:13.5px;color:#333}}
.rib span.a{{color:#107c41;border-bottom:3px solid #107c41;padding:7px 0 4px;font-weight:600}}
.share{{margin-left:auto;margin-right:16px;background:#107c41;color:#fff;border-radius:4px;padding:3px 12px;font-size:12.5px}}
.fx{{height:30px;border-bottom:1px solid #d4d4d4;display:flex;align-items:center;font-size:13.5px}}
.nb{{width:90px;border-right:1px solid #d4d4d4;padding:0 8px;height:100%;display:flex;align-items:center}}
.fxi{{padding:0 10px;color:#555;font-style:italic;border-right:1px solid #d4d4d4;height:100%;display:flex;align-items:center}}
.fv{{padding:0 10px;white-space:nowrap;overflow:hidden}}
.grid{{flex:1;overflow:hidden;background:#fff}}
table{{border-collapse:collapse;table-layout:fixed}}
th{{background:#f3f3f3;color:#444;font-weight:400;font-size:12.5px;border:1px solid #d9d9d9;text-align:center}}
th.corner{{width:40px}} th.rh{{width:40px}} th.on{{background:#d3f0e0;color:#107c41;font-weight:600;border-bottom:2px solid #107c41}}
td{{border:1px solid #e1e1e1;padding:0 5px;white-space:nowrap;overflow:hidden;text-overflow:clip;font-size:14px;position:relative;vertical-align:bottom}}
td.wrap{{white-space:normal;vertical-align:top;font-size:12.5px;line-height:1.25}}
td.sel{{outline:2.5px solid #107c41;outline-offset:-2px;overflow:visible;z-index:3}}
.ddb{{position:absolute;right:-22px;bottom:-1px;width:20px;height:20px;border:1px solid #999;background:#fff;font-size:12px;text-align:center;line-height:20px}}
.dd{{position:absolute;left:-1px;top:100%;background:#fff;border:1px solid #888;box-shadow:2px 3px 8px rgba(0,0,0,.25);z-index:9;min-width:90px;font-size:13.5px;white-space:nowrap}}
.dd div{{padding:2px 8px}} .dd .hov{{background:#cce8d8}}
.tabs{{height:30px;background:#f3f3f3;border-top:1px solid #d4d4d4;display:flex;align-items:stretch;font-size:12.5px;padding-left:60px;overflow:hidden;white-space:nowrap}}
.tab{{padding:6px 11px;color:#333;border-right:1px solid #e0e0e0}}
.tab.act{{background:#fff;color:#107c41;font-weight:700;border-bottom:3px solid #107c41}}
.status{{height:22px;background:#f3f3f3;border-top:1px solid #e0e0e0;font-size:12px;color:#555;padding-left:14px;display:flex;align-items:center}}
</style></head><body>
<div class=title><b>Excel</b>5d_JZ_Demo_26_27.xlsx · gespeichert (geteilte Datei)</div>
<div class=rib><span>Datei</span><span class=a>Start</span><span>Einfügen</span><span>Seitenlayout</span><span>Formeln</span><span>Daten</span><span>Überprüfen</span><span>Ansicht</span><span class=share>Freigeben</span></div>
<div class=fx><div class=nb>{sel}</div><div class=fxi>fx</div><div class=fv>{html.escape(str(fv)) if not str(fv).startswith('=') else ''}</div></div>
<div class=grid>{''.join(h)}</div>
<div class=tabs>{tabs}</div><div class=status>Bereit</div></body></html>'''
    open(out, 'w').write(page)

NF = ['0','1','2','3','4','5','6','7','8','ng','nf','nf 2','nf 3','nf 4']
R = list(range(1, 25))
render('Schülerliste', list(range(1, 25)), 12, 'C14', out='x/e1.html')
# Deutsch: Bewertung eintragen (Emre, Zeile 7 -> leer machen, Dropdown offen)
render('Deutsch', list(range(1, 18)), 12, 'E8', dropdown=('E8', NF, 5), edit=('E8', ''), widths={'C': 400, 'B': 170}, out='x/e2.html')
render('Deutsch', [1,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23], 12, 'H19', widths={'C': 330, 'B': 150, 'H': 260}, wrap={'H19'}, rowh={19: 70}, hl={'H6':'background:#fde68a','H8':'background:#fde68a','H10':'background:#fde68a','H12':'background:#fde68a','H14':'background:#fde68a','H16':'background:#fde68a'}, out='x/e3.html')
render('Mathematik', list(range(1, 25)), 14, 'L12', widths={'C': 360, 'B': 150}, hl={'D1':'color:#b45309','L3':'color:#b45309;font-weight:700', 'L13':'background:#fee2e2','L14':'background:#fee2e2','L15':'background:#fee2e2','L16':'background:#fee2e2'}, out='x/e4.html')
wk = wbv['Kontrolle']
hk = {}
for row in wk.iter_rows(min_row=5, max_row=20):
    for c in row:
        if isinstance(c.value, str):
            if 'offen' in c.value: hk[c.coordinate] = 'background:#ffedd5;color:#9a3412;font-weight:700;text-align:center'
            elif '⚠' in c.value: hk[c.coordinate] = 'background:#fee2e2;color:#b91c1c;font-weight:700'
            elif c.value == '✓': hk[c.coordinate] = 'color:#15803d;text-align:center'
            elif c.value == '–': hk[c.coordinate] = 'color:#999;text-align:center'
render('Kontrolle', list(range(1, 22)), 14, 'H13', hl=hk, widths={'C':120,'D':80,'E':70,'F':80,'G':80,'H':95,'I':120,'J':70,'K':70,'L':110,'M':110,'N':170}, out='x/e5.html')
hb = {'D1':'overflow:visible','J14':'background:#fee2e2;color:#b91c1c;font-weight:700'}
render('Bemerkungen', list(range(1, 22)), 10, 'I6', hl=hb, widths={'A':40,'B':40,'C':130,'D':150,'E':270,'F':140,'G':80,'H':80,'I':300,'J':190}, out='x/e6.html')
print('ok')
