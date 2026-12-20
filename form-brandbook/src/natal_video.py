"""Reels de Natal FORM: o cabeçote imprime uma árvore de voxels, camada por camada.
Gera natal.html (cena animada via setT(t)), frames via Playwright e trilha sonora sintetizada."""
import os, sys, json, math, random, base64
import numpy as np, wave
sys.path.insert(0, os.path.dirname(__file__))
from logo import C, iso, pts, wordmark, lockup_horizontal, icon

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'videos'); os.makedirs(OUT, exist_ok=True)
W, H, FPS, DUR = 1080, 1920, 30, 16.0
S = 44; OX = 540; OY = 1085

# ---------------- árvore ----------------
RS=[1,1,4,3,2,1,3,2,1,2,1,0]
tiers=[(z,r,'trunk' if z<2 else 't') for z,r in enumerate(RS)]
ZT=len(RS)
cells = []
for z, r, kind in tiers:
    rows = []
    for x in range(4-r, 4+r+1):
        row = [(x, y, z) for y in range(4-r, 4+r+1)]
        rows.append(row if (x % 2 == 0) else row[::-1])   # trajeto serpentina
    for row in rows:
        for c in row: cells.append((c, kind, r))
FACES = {'t': ('#6F9BFF', C['blue'], '#1238B8'), 'trunk': ('#3A4A8A', '#1C2654', '#111A3E')}
ORN = [('#FFFFFF', '#DCE6FF', '#A9C8FF'), ('#BFE0FF', C['electric'], '#2A86F0')]
def is_orn(x, y, z, r):
    if r < 1 or z == 0: return None
    edge = max(abs(x-4), abs(y-4)) == r
    if edge and (x*3 + y*5 + z*7) % 6 == 0: return (x+y+z) % 2
    return None

def P(x, y, z):
    a, b = iso(x, y, z, S); return (OX + a, OY + b)

T0, T1 = 1.2, 8.4
N = len(cells); dt = (T1 - T0) / N
vox = []
for i, ((x, y, z), kind, r) in enumerate(cells):
    o = is_orn(x, y, z, r)
    f = ORN[o] if o is not None else FACES[kind]
    top = [P(x,y,z+1),P(x+1,y,z+1),P(x+1,y+1,z+1),P(x,y+1,z+1)]
    left = [P(x,y+1,z),P(x+1,y+1,z),P(x+1,y+1,z+1),P(x,y+1,z+1)]
    right = [P(x+1,y,z),P(x+1,y+1,z),P(x+1,y+1,z+1),P(x+1,y,z+1)]
    cx, cy = P(x+.5, y+.5, z+1)
    vox.append(dict(i=i, key=(x+y+z, z), t=T0+i*dt, hx=cx, hy=cy, orn=o is not None,
        svg=''.join(f'<polygon points="{pts(p)}" fill="{c}" stroke="{C["night"]}" stroke-width="2" stroke-linejoin="round"/>' for p, c in ((top,f[0]),(left,f[1]),(right,f[2])))))
draw = sorted(vox, key=lambda v: v['key'])
tree_svg = ''.join(f'<g id="v{v["i"]}" class="{"orn" if v["orn"] else ""}" style="opacity:0">{v["svg"]}</g>' for v in draw)
sched = [[round(v['t'],4), round(v['hx'],1), round(v['hy'],1)] for v in vox]

# estrela (voxel elétrico + brilho de 4 pontas)
def starvox():
    x, y, z = 4, 4, ZT+.6
    q = lambda a,b,c: P(a,b,c)
    top=[q(x,y,z+1),q(x+1,y,z+1),q(x+1,y+1,z+1),q(x,y+1,z+1)]
    left=[q(x,y+1,z),q(x+1,y+1,z),q(x+1,y+1,z+1),q(x,y+1,z+1)]
    right=[q(x+1,y,z),q(x+1,y+1,z),q(x+1,y+1,z+1),q(x+1,y,z+1)]
    return ''.join(f'<polygon points="{pts(p)}" fill="{c}" stroke="{C["night"]}" stroke-width="2"/>' for p,c in ((top,'#FFFFFF'),(left,'#BFE0FF'),(right,C['electric'])))
scx, scy = P(4.5, 4.5, ZT+1.1)
spark = f'<path d="M{scx} {scy-150} L{scx+14} {scy-14} L{scx+150} {scy} L{scx+14} {scy+14} L{scx} {scy+150} L{scx-14} {scy+14} L{scx-150} {scy} L{scx-14} {scy-14} Z" fill="#fff"/>'

# cabeçote (mesma geometria do símbolo, escala 2.4, bico em (0,0))
head = ('<g transform="scale(2.4) translate(-100 -64)">'
        '<path d="M80 4 h40 l6 6 v28 l-6 6 h-40 l-6 -6 v-28 z" fill="#18234F" stroke="#3DA5FF" stroke-opacity=".6" stroke-width="1.2"/>'
        '<path d="M93 14 l3 -3 h12 v4 h-10 v4 h8 v4 h-8 v8 h-5 z" fill="#3DA5FF"/>'
        '<path d="M91 44 h18 v6 l-4 6 h-10 l-4 -6 z" fill="#18234F" stroke="#3DA5FF" stroke-opacity=".6" stroke-width="1.2"/>'
        '<path d="M96 56 h8 l-4 8 z" fill="#3DA5FF"/></g>')

random.seed(7)
snow = [dict(x=random.uniform(0, W), y0=random.uniform(-1900, 0), sp=random.uniform(90, 220), sz=random.uniform(6, 16),
             dr=random.uniform(0, 6.28), a=random.uniform(.35, .9)) for _ in range(90)]

b64 = lambda p: base64.b64encode(open(p,'rb').read()).decode()
EXO = b64(os.path.join(ROOT,'fonts','Exo2.ttf')); MAN = b64(os.path.join(ROOT,'fonts','Manrope.ttf'))
html = f"""<!DOCTYPE html><html><head><meta charset="utf-8"><style>
@font-face{{font-family:'Exo 2';src:url(data:font/ttf;base64,{EXO});font-weight:100 900}}
@font-face{{font-family:'Manrope';src:url(data:font/ttf;base64,{MAN});font-weight:200 800}}
*{{margin:0;padding:0;box-sizing:border-box}}
body{{width:{W}px;height:{H}px;overflow:hidden;background:{C['night']}}}
#stage{{position:relative;width:{W}px;height:{H}px;overflow:hidden;
 background:radial-gradient(900px 900px at 50% 58%,#16297a 0%,#0c1844 45%,{C['night']} 75%)}}
#stage::before{{content:'';position:absolute;inset:0;background:repeating-linear-gradient(0deg,rgba(255,255,255,.03) 0 1px,transparent 1px 6px)}}
.abs{{position:absolute}} .t{{opacity:0;will-change:transform,opacity}}
.kick{{font:700 26px 'Exo 2';letter-spacing:.42em;color:{C['electric']};text-transform:uppercase;display:flex;align-items:center;gap:22px;justify-content:center}}
.kick::before,.kick::after{{content:'';width:54px;height:3px;background:currentColor}}
.big{{font:800 92px/1 'Exo 2';color:#fff;text-align:center;letter-spacing:-.01em}}
.sub{{font:500 34px/1.4 Manrope;color:#C9D3EA;text-align:center}}
.cta{{display:inline-block;background:{C['blue']};color:#fff;font:800 28px 'Exo 2';letter-spacing:.18em;padding:26px 44px;text-transform:uppercase}}
</style></head><body><div id="stage">
<svg class="abs" style="left:0;top:0" width="{W}" height="{H}" viewBox="0 0 {W} {H}">
 <defs><radialGradient id="glow"><stop offset="0" stop-color="#9FD2FF" stop-opacity=".9"/><stop offset=".35" stop-color="#3DA5FF" stop-opacity=".35"/><stop offset="1" stop-color="#3DA5FF" stop-opacity="0"/></radialGradient>
 <linearGradient id="beam" x1="0" x2="0" y1="0" y2="1"><stop offset="0" stop-color="#3DA5FF" stop-opacity=".9"/><stop offset="1" stop-color="#3DA5FF" stop-opacity="0"/></linearGradient></defs>
 <ellipse cx="540" cy="1405" rx="400" ry="60" fill="#000" opacity=".28"/>
 <g id="snowB"></g>
 <g id="tree">{tree_svg}</g>
 <circle id="sglow" cx="{scx}" cy="{scy}" r="260" fill="url(#glow)" opacity="0"/>
 <g id="star" style="opacity:0">{starvox()}</g>
 <g id="spark" style="opacity:0;transform-origin:{scx}px {scy}px">{spark}</g>
 <g id="rail" style="opacity:0"><rect x="0" y="-38" width="{W}" height="6" fill="#3DA5FF"/><rect x="0" y="-22" width="{W}" height="6" fill="#3DA5FF" opacity=".45"/></g>
 <rect id="beamr" x="-3" y="0" width="6" height="40" fill="url(#beam)" opacity="0"/>
 <g id="head" style="opacity:0">{head}</g>
 <g id="snowF"></g>
</svg>
<div class="abs t" id="logo" style="left:0;width:{W}px;top:130px;text-align:center">{wordmark(size=300)}</div>
<div class="abs t" id="kick" style="left:0;width:{W}px;top:330px"><div class="kick">Edição de Natal</div></div>
<div class="abs t" id="l1" style="left:0;width:{W}px;top:1565px"><div class="sub" style="font-size:40px;color:#fff">Neste Natal,</div></div>
<div class="abs t" id="l2" style="left:0;width:{W}px;top:1625px"><div class="big">sua ideia ganha <span style="color:{C['electric']}">FORM.</span></div></div>
<div class="abs t" id="l3" style="left:0;width:{W}px;top:1755px"><div class="sub">Presentes personalizados, impressos camada por camada.</div></div>
<div class="abs t" id="end" style="left:0;width:{W}px;top:0;height:{H}px;background:{C['night']}"></div>
<div class="abs t" id="e1" style="left:0;width:{W}px;top:560px;text-align:center">{icon('dark',size=300)}</div>
<div class="abs t" id="e2" style="left:0;width:{W}px;top:930px"><div class="big" style="font-size:110px">Boas Festas!</div></div>
<div class="abs t" id="e3" style="left:0;width:{W}px;top:1080px"><div class="sub">Que 2027 seja cheio de ideias<br>saindo do papel.</div></div>
<div class="abs t" id="e4" style="left:0;width:{W}px;top:1300px;text-align:center"><span class="cta">Encomende seu presente</span></div>
<div class="abs t" id="e5" style="left:0;width:{W}px;top:1600px;text-align:center">{lockup_horizontal('dark',size=520)}</div>
</div>
<script>
const SCH={json.dumps(sched)}, SNOW={json.dumps(snow)}, T0={T0}, T1={T1}, DUR={DUR};
const $=id=>document.getElementById(id);
const cl=(v,a=0,b=1)=>Math.max(a,Math.min(b,v));
const ease=x=>1-Math.pow(1-cl(x),3);
const io=x=>{{x=cl(x);return x<.5?4*x*x*x:1-Math.pow(-2*x+2,3)/2}};
function fadeUp(el,t,a,d=.6,dy=40){{const k=ease((t-a)/d);el.style.opacity=k;el.style.transform=`translateY(${{(1-k)*dy}}px)`}}
const NS='http://www.w3.org/2000/svg';
const flakes=SNOW.map((f,i)=>{{const r=document.createElementNS(NS,'rect');r.setAttribute('width',f.sz);r.setAttribute('height',f.sz);r.setAttribute('fill',i%3?'#ffffff':'#A9C8FF');(i%2?$('snowF'):$('snowB')).appendChild(r);return r}});
const V=SCH.map((_,i)=>$('v'+i));
function headPos(t){{
  if(t<=T0) return [SCH[0][1],SCH[0][2]];
  const k=(t-T0)/((T1-T0)/SCH.length); const i=Math.floor(k), f=k-i;
  if(i>=SCH.length-1) return [SCH[SCH.length-1][1],SCH[SCH.length-1][2]];
  const a=SCH[i],b=SCH[i+1]; const g=io(f); return [a[1]+(b[1]-a[1])*g, a[2]+(b[2]-a[2])*g];
}}
window.setT=function(t){{
  // cabeçalho
  fadeUp($('logo'),t,.2); fadeUp($('kick'),t,.5);
  // voxels
  for(let i=0;i<V.length;i++){{const k=cl((t-SCH[i][0])/.16);V[i].style.opacity=k;V[i].style.transform=`translateY(${{(1-ease(k))*-26}}px)`}}
  // cabeçote
  let [hx,hy]=headPos(t); hy-=70;
  let enter=ease((t-.4)/.8), exit=io((t-T1-.1)/.9);
  hy = hy - (1-enter)*700 - exit*900;
  const hv=cl(enter)*(1-cl(exit*1.3));
  $('head').style.opacity=hv; $('head').setAttribute('transform',`translate(${{hx}} ${{hy}})`);
  $('rail').style.opacity=hv; $('rail').setAttribute('transform',`translate(0 ${{hy-64*2.4+20*2.4+40}})`);
  const printing=t>T0&&t<T1+.05; const bm=$('beamr'); bm.style.opacity=printing?.85*(.7+.3*Math.sin(t*60)):0;
  bm.setAttribute('transform',`translate(${{hx}} ${{hy+2}})`);
  // estrela
  const ts=T1+.6; const ks=ease((t-ts)/.35);
  $('star').style.opacity=cl((t-ts)/.15); $('star').setAttribute('transform',`translate(0 ${{(1-ks)*-260}})`);
  const fl=cl((t-ts-.3)/.25)*(1-.55*cl((t-ts-.6)/1.2));
  $('sglow').style.opacity=fl*(0.85+.15*Math.sin(t*5));
  const sp=$('spark'); const kk=cl((t-ts-.3)/.3); sp.style.opacity=kk*(.75+.25*Math.sin(t*4));
  sp.style.transform=`scale(${{(.3+.7*ease(kk))*(1+.08*Math.sin(t*3))}}) rotate(${{t*12}}deg)`;
  // enfeites piscando
  if(t>ts+.4) document.querySelectorAll('#tree .orn').forEach((g,i)=>{{const b=.55+.45*Math.sin(t*4+i*1.7);g.style.filter=`brightness(${{.8+.6*b}})`}});
  // neve
  const ns=cl((t-ts+.2)/1.2);
  flakes.forEach((r,i)=>{{const f=SNOW[i];const y=((f.y0+(t*f.sp))%2000+2000)%2000-60;const x=f.x+Math.sin(t*1.3+f.dr)*24;
    r.setAttribute('x',x);r.setAttribute('y',y);r.setAttribute('opacity',ns*f.a);r.setAttribute('transform',`rotate(45 ${{x+f.sz/2}} ${{y+f.sz/2}})`)}});
  // textos
  fadeUp($('l1'),t,10.0); fadeUp($('l2'),t,10.3,.7,60); fadeUp($('l3'),t,11.2);
  // encerramento
  const te=12.9; $('end').style.opacity=io((t-te)/.5);
  fadeUp($('e1'),t,te+.4,.6,60); fadeUp($('e2'),t,te+.7); fadeUp($('e3'),t,te+1.0); fadeUp($('e4'),t,te+1.3); fadeUp($('e5'),t,te+1.6);
  if(t>te+.4) $('e1').style.transform+=` scale(${{1+.02*Math.sin(t*3)}})`;
}};
window.setT(0);
</script></body></html>"""
open(os.path.join(OUT, 'natal.html'), 'w').write(html)

# ---------------- trilha sonora (sintetizada, original) ----------------
SR = 44100; n = int(SR * DUR); tt = np.arange(n) / SR; mix = np.zeros(n)
def nf(m): return 440 * 2 ** ((m - 69) / 12)
def bell(t0, m, amp=.25, dec=1.6):
    i0 = int(t0 * SR); L = min(n - i0, int(SR * dec * 3)); x = np.arange(L) / SR
    f = nf(m); s = (np.sin(2*np.pi*f*x) + .45*np.sin(2*np.pi*f*2.76*x)*np.exp(-x*3) + .25*np.sin(2*np.pi*f*5.4*x)*np.exp(-x*6))
    env = np.exp(-x / dec * 2.2) * np.minimum(1, x / .004)
    mix[i0:i0+L] += amp * s * env
def pad(t0, t1, notes, amp=.05):
    i0, i1 = int(t0*SR), int(t1*SR); x = np.arange(i1 - i0) / SR; d = t1 - t0
    env = np.minimum(1, x/1.0) * np.minimum(1, (d - x)/1.2)
    s = sum(np.sin(2*np.pi*nf(m)*x) + .3*np.sin(2*np.pi*nf(m)*2*x) for m in notes)
    mix[i0:i1] += amp * env * s
# progressão C – Am – F – G – C
for k, ch in enumerate([[48,55,64],[45,52,60],[41,53,60],[43,50,59],[48,55,64]]):
    pad(k*3.2, min(DUR, k*3.2+3.8), ch)
# notas ascendentes por camada (pentatônica de Dó)
scale = [55,57,60,62,64,67,69,72,74,76,79,81,84]
for zi in range(len(tiers)):
    first = next(v for v in vox if cells[v['i']][0][2] == zi)
    bell(first['t'], scale[zi], .16, 1.1)
# cliques suaves da impressão
rng = np.random.default_rng(1)
for v in vox[::2]:
    i0 = int(v['t']*SR); L = 300; mix[i0:i0+L] += .05 * rng.standard_normal(L) * np.exp(-np.arange(L)/60)
ts = T1 + .9
for k, m in enumerate([84, 88, 91, 96]): bell(ts + k*.07, m, .14, 2.2)
for t0, m in [(10.3, 76), (10.55, 79), (10.8, 84), (13.3, 72), (13.6, 76), (13.9, 79), (14.3, 84)]: bell(t0, m, .18, 1.6)
# brilho (sininhos)
for k in range(40):
    bell(9.6 + k*0.16 + rng.uniform(0,.06), int(rng.choice([96,100,103,108])), .035, .5)
mix *= np.minimum(1, (DUR - tt) / 1.0)
mix = mix / np.max(np.abs(mix)) * .85
# reverb simples (eco difuso)
out = mix.copy()
for d, g in [(.045,.35),(.083,.28),(.127,.22),(.19,.16),(.27,.1)]:
    k = int(d*SR); out[k:] += g * mix[:-k]
out = out / np.max(np.abs(out)) * .9
st = np.stack([out, np.concatenate([np.zeros(int(.012*SR)), out[:-int(.012*SR)]])], 1)
with wave.open(os.path.join(OUT, 'natal_audio.wav'), 'wb') as w:
    w.setnchannels(2); w.setsampwidth(2); w.setframerate(SR); w.writeframes((st * 32767).astype(np.int16).tobytes())
print('ok', N, 'voxels')
