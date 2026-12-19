import sys, html, random
sys.path.insert(0, '/home/user/bottegart-flipbook/copione/sorgenti')
from content import SCRIPT

IMG = '/home/user/bottegart-flipbook/copione/immagini/'
OUT = '/tmp/claude-0/s/906332992781/scratchpad/pdf/copione.html'
R, G, K, P = '#d8343a', '#2b8f4e', '#151515', '#f6f1e6'
random.seed(7)
e = html.escape

# Segni dei personaggi (forme semplici)
MARK = {
 'ADELE':   f'<svg viewBox="0 0 20 20"><circle cx="10" cy="10" r="9" fill="{R}"/></svg>',
 'MATILDE': f'<svg viewBox="0 0 20 20"><polygon points="10,1 19,19 1,19" fill="{G}"/></svg>',
 'GRETA':   f'<svg viewBox="0 0 20 20"><rect x="2" y="2" width="16" height="16" fill="{K}"/></svg>',
 'DARIO':   f'<svg viewBox="0 0 20 20"><circle cx="10" cy="10" r="8" fill="none" stroke="{K}" stroke-width="3"/></svg>',
 'PIETRO':  f'<svg viewBox="0 0 20 20"><path d="M10 1 L12 8 L19 10 L12 12 L10 19 L8 12 L1 10 L8 8Z" fill="{R}"/></svg>',
}
NAME = {'ADELE':'Adele','MATILDE':'Matilde','GRETA':'Greta','DARIO':'Dario','PIETRO':'Pietro'}

# Immagini dell'utente, legate alle scene
PIC = {
 'L’arrivo': ('munari_alberi.jpg', 'right'),
 'Gran Bazar Spaccatutto': ('munari_gran_bazar.webp', 'full'),
 'Niente soldi': ('munari_compro_tutto.jpg', 'left'),
}

def torn(w=100, h=14, seed=0):
    rnd = random.Random(seed)
    top = ' '.join(f'L{x} {rnd.uniform(0,2.2):.2f}' for x in range(0, w+1, 2))
    bot = ' '.join(f'L{x} {h-rnd.uniform(0,2.2):.2f}' for x in range(w, -1, -2))
    return f'<svg class="torn" viewBox="0 0 {w} {h}" preserveAspectRatio="none"><path d="M0 1 {top} {bot} Z" fill="{G}"/></svg>'

def scatter(seed):
    """Piccola costellazione geometrica originale per le scene senza illustrazione."""
    rnd = random.Random(seed); out = []
    for i in range(7):
        x, y = rnd.uniform(5, 175), rnd.uniform(5, 55); s = rnd.uniform(4, 11)
        kind = rnd.choice('ctd')
        col = rnd.choice([R, G, K, R, G])
        if kind == 'c': out.append(f'<circle cx="{x:.0f}" cy="{y:.0f}" r="{s:.1f}" fill="{col}"/>')
        elif kind == 't': out.append(f'<polygon points="{x:.0f},{y-s:.0f} {x+s:.0f},{y+s:.0f} {x-s:.0f},{y+s:.0f}" fill="{col}"/>')
        else: out.append(f'<circle cx="{x:.0f}" cy="{y:.0f}" r="{s/2.5:.1f}" fill="{K}"/>')
    return f'<svg class="scatter" viewBox="0 0 180 60">{"".join(out)}</svg>'

body = []; pending_close = False; n = 0; music_n = 0; scaletta = []
for it in SCRIPT:
    t = it[0]
    if t == 'S':
        n += 1; title = it[1]
        pic = PIC.get(title)
        cls = 'scene'
        body.append(f'<section class="{cls}"><header class="sh"><span class="num">{n}</span><h2>{e(title)}</h2></header>')
        if pic:
            f, mode = pic
            body.append(f'<figure class="pic {mode}"><img src="file://{IMG}{f}"/></figure>')
        else:
            body.append(scatter(n))
        pending_close = True
    elif t == 'L':
        who, role, txt = it[1], it[2], it[3]
        r = f'<span class="role">{e(role)}</span>' if role else ''
        tail = '</section>' if pending_close else ''; pending_close = False
        body.append(f'<div class="line {who.lower()}"><div class="who">{MARK[who]}<b>{NAME[who]}</b>{r}</div><p>{e(txt)}</p></div>{tail}')
    elif t == 'M':
        music_n += 1; scaletta.append((it[1], it[2], n))
        body.append(f'<div class="music">{torn(seed=music_n)}<div class="mtxt"><span class="mn">{music_n:02d}</span><span class="mt">{e(it[1])}</span><span class="mp">{e(it[2])}</span></div></div>')
    elif t == 'P':
        body.append(f'<div class="perc"><span class="dots">• • •</span> Pietro · {e(it[1])}</div>')
    elif t == 'C':
        rot = random.choice([-2.2, -1.2, 1.4, 2.0])
        body.append(f'<div class="sign" style="transform:rotate({rot}deg)">{e(it[1])}</div>')
    elif t == 'D':
        body.append(f'<div class="dir">({e(it[1])})</div>')

roles = ''.join(f'<li>{MARK[k]}<b>{NAME[k]}</b><span>{d}</span></li>' for k, d in [
 ('ADELE','Marco, il bambino della Terra'), ('MATILDE','Marcus, il bambino del Pianeta'),
 ('GRETA','narratrice'), ('DARIO','narratore'), ('PIETRO','battute brevi e percussioni: rullante, triangolo, legnetti, cembali')])

scal = ''.join(f'<li><span class="sn">{i:02d}</span><span class="st">{e(b)}</span><span class="sp">{e(p)}</span><span class="ss">scena {s}</span></li>'
               for i, (b, p, s) in enumerate(scaletta, 1))

CSS = f'''
@page {{ size: A4; margin: 18mm 17mm 20mm 17mm;
  @bottom-center {{ content: counter(page); font: 9pt 'Courier 10 Pitch', monospace; color: #555; }} }}
@page :first {{ margin: 0; @bottom-center {{ content: none; }} }}
@page cover {{ margin: 0; @bottom-center {{ content: none; }} }}
* {{ box-sizing: border-box; }}
html {{ background: {P}; }}
body {{ margin: 0; font: 11.3pt/1.5 'Bitstream Charter', 'Caladea', serif; color: {K}; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
img {{ mix-blend-mode: multiply; }}

/* copertina */
.cover {{ page: cover; width: 210mm; height: 297mm; position: relative; overflow: hidden; background: {P}; break-after: page; }}
.cover img {{ position: absolute; left: 22mm; bottom: 34mm; width: 178mm; }}
.cover .t {{ position: absolute; left: 16mm; top: 18mm; width: 180mm; }}
.cover .t .il {{ font: italic 20pt 'Caladea', serif; display:block; }}
.cover .t .big {{ font: 700 54pt/0.92 'Caladea', serif; letter-spacing: -1.5pt; display:block; margin-top: 2mm; }}
.cover .t .big em {{ font-style: normal; color: {R}; }}
.cover .t .big i {{ font-style: normal; color: {G}; }}
.cover .foot {{ position: absolute; right: 16mm; bottom: 14mm; width: 92mm; text-align: right; font: 10pt/1.45 'Courier 10 Pitch', monospace; }}
.cover .foot b {{ display:block; font: 700 13pt 'Caladea', serif; margin-bottom: 2mm; }}

/* ruoli */
.intro {{ break-after: page; padding-top: 8mm; }}
.intro h3 {{ font: 700 26pt 'Caladea', serif; margin: 0 0 6mm; }}
.intro ul {{ list-style: none; padding: 0; margin: 0 0 12mm; }}
.intro li {{ display: grid; grid-template-columns: 9mm 26mm 1fr; align-items: center; padding: 3.2mm 0; border-bottom: 0.4pt solid #bbb; }}
.intro li svg {{ width: 5mm; height: 5mm; }}
.intro li b {{ font: 700 13pt 'Caladea', serif; }}
.legend {{ font: 10pt/1.6 'Courier 10 Pitch', monospace; display: grid; gap: 4mm; }}
.legend .music {{ margin: 0; }}
.credit {{ margin-top: 14mm; font: italic 10.5pt/1.5 'Caladea', serif; color: #444; max-width: 120mm; }}

/* scene */
.scene {{ margin: 12mm 0 4mm; break-inside: avoid; position: relative; }}
.scene.newpage {{ break-before: page; margin-top: 0; }}
.sh {{ display: flex; align-items: baseline; gap: 4mm; border-top: 2.2pt solid {K}; padding-top: 2mm; }}
.num {{ font: 700 44pt/1 'Caladea', serif; color: {R}; }}
.scene:nth-of-type(3n+2) .num {{ color: {G}; }}
.scene:nth-of-type(3n) .num {{ color: {K}; }}
h2 {{ font: 700 21pt/1.1 'Caladea', serif; margin: 0; letter-spacing: -0.3pt; }}
.scatter {{ width: 62mm; height: 21mm; display: block; margin: 2mm 0 0 auto; }}
.pic {{ margin: 0; }}
.pic.right {{ float: right; width: 72mm; margin: 2mm -4mm 2mm 6mm; }}
.pic.left {{ float: left; width: 70mm; margin: 2mm 6mm 2mm -4mm; }}
.pic.full {{ width: 100mm; margin: 4mm auto 2mm; }}
.pic img {{ width: 100%; display: block; }}

/* battute */
.line {{ display: grid; grid-template-columns: 31mm 1fr; column-gap: 4mm; margin: 0 0 2.6mm; break-inside: avoid; }}
.who {{ display: flex; flex-wrap: wrap; align-items: center; gap: 1.6mm; padding-top: 0.6mm; }}
.who svg {{ width: 3.6mm; height: 3.6mm; flex: none; }}
.who b {{ font: 700 10pt 'Caladea', serif; letter-spacing: 1.2pt; text-transform: uppercase; }}
.role {{ width: 100%; padding-left: 5.2mm; font: italic 9.5pt 'Caladea', serif; color: #555; }}
.adele .role {{ color: {R}; }} .matilde .role {{ color: {G}; }}
.line p {{ margin: 0; hyphens: auto; }}

/* brani */
.music {{ position: relative; margin: 6mm -6mm 6mm 22mm; height: 15mm; break-inside: avoid; break-before: avoid; clear: both; }}
.music .torn {{ position: absolute; inset: 0; width: 100%; height: 100%; }}
.mtxt {{ position: relative; height: 100%; display: flex; align-items: center; gap: 4mm; padding: 0 6mm; color: {P}; }}
.mn {{ font: 9pt 'Courier 10 Pitch', monospace; opacity: .85; }}
.mt {{ font: 700 15pt 'Caladea', serif; }}
.mp {{ margin-left: auto; font: italic 10.5pt 'Caladea', serif; }}
.perc {{ margin: 3mm 0 3mm 35mm; font: 10pt 'Courier 10 Pitch', monospace; color: {R}; break-inside: avoid; break-before: avoid; }}
.perc .dots {{ letter-spacing: 1.5pt; }}
.sign {{ display: table; margin: 4mm auto 4.5mm; padding: 2.5mm 7mm; background: {K}; color: {P}; font: 700 13pt 'Courier 10 Pitch', monospace; letter-spacing: 1.5pt; text-transform: uppercase; break-inside: avoid; }}
.dir {{ margin: 0 0 2.6mm 35mm; font: italic 10.5pt 'Caladea', serif; color: #555; }}

/* scaletta */
.scal {{ margin-top: 16mm; border-top: 2.2pt solid {K}; padding-top: 4mm; }}
.scal h3 {{ font: 700 26pt 'Caladea', serif; margin: 0 0 2mm; }}
.scal .sub {{ font: 10pt 'Courier 10 Pitch', monospace; margin-bottom: 8mm; }}
.scal ol {{ list-style: none; padding: 0; margin: 0; }}
.scal li {{ display: grid; grid-template-columns: 12mm 1fr 52mm 16mm; align-items: baseline; padding: 2.6mm 0; border-bottom: .4pt solid #bbb; }}
.sn {{ font: 9pt 'Courier 10 Pitch', monospace; color: {R}; }}
.st {{ font: 700 13pt 'Caladea', serif; }}
.sp {{ font: italic 10.5pt 'Caladea', serif; }}
.ss {{ font: 9pt 'Courier 10 Pitch', monospace; text-align: right; color: #555; }}
.scal .end {{ margin-top: 16mm; display: flex; gap: 5mm; align-items: center; }}
.scal .end svg {{ width: 7mm; height: 7mm; }}
'''

doc = f'''<!DOCTYPE html><html lang="it"><head><meta charset="utf-8"><title>Il pianeta degli alberi di Natale</title><style>{CSS}</style></head><body>
<div class="cover">
  <img src="file://{IMG}munari_cavallo.jpg"/>
  <div class="t"><span class="il">Il</span><span class="big">pianeta degli<br><em>alberi</em> di <i>Natale</i></span></div>
  <div class="foot"><b>Piccola Orchestra di Chitarre Bottegart</b>riduzione per cinque voci,<br>chitarre e percussioni,<br>liberamente ispirata a Gianni Rodari</div>
</div>
<div class="intro">
  <h3>Chi parla</h3>
  <ul>{roles}</ul>
  <div class="legend">
    <div class="music" style="margin-left:0;margin-right:0">{torn(seed=99)}<div class="mtxt"><span class="mn">00</span><span class="mt">brano musicale</span><span class="mp">chi suona</span></div></div>
    <div class="perc" style="margin-left:0"><span class="dots">• • •</span> Pietro · intervento alle percussioni</div>
    <div><span class="sign" style="display:inline-block;margin:0;font-size:10pt">cartello</span> &nbsp;scritta che compare nella storia</div>
  </div>
  <p class="credit">Le illustrazioni sono di Bruno Munari, dall’edizione originale del libro di Gianni Rodari <i>Il pianeta degli alberi di Natale</i> (1962).</p>
</div>
{"".join(body)}
<div class="scal">
  <h3>Scaletta musicale</h3>
  <div class="sub">in ordine di esecuzione</div>
  <ol>{scal}</ol>
</div>
</body></html>'''
open(OUT, 'w').write(doc)
print('scene', n, 'brani', music_n)
