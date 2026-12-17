"""Gerador vetorial da identidade FORM (símbolo voxel + logotipo)."""
import math

C = {
 'blue':'#1A56FF','deep':'#0B2E8F','electric':'#3DA5FF','light':'#A9C8FF',
 'night':'#0A1230','black':'#05070F','white':'#FFFFFF','graphite':'#8A93A8','mist':'#EEF2F9',
 'top':'#5E8EFF',
}
COS = math.cos(math.radians(30)); SIN = 0.5

def iso(x,y,z,s):
    return ((x-y)*COS*s, (x+y)*SIN*s - z*s)

def pts(p):
    return ' '.join(f'{a:.2f},{b:.2f}' for a,b in p)

def voxels(cells, s, ox, oy, faces, gap, gapcol, extra=None):
    """cells: set of (x,y,z). faces: dict top/left/right -> color. Returns svg polygons."""
    out=[]
    occ=set(cells)
    for (x,y,z) in sorted(cells, key=lambda c:(c[0]+c[1]+c[2], c[2])):
        f = faces
        if extra and (x,y,z) in extra: f = extra[(x,y,z)]
        P=lambda a,b,c: (iso(a,b,c,s)[0]+ox, iso(a,b,c,s)[1]+oy)
        polys=[]
        if (x,y,z+1) not in occ:
            polys.append((f['top'], [P(x,y,z+1),P(x+1,y,z+1),P(x+1,y+1,z+1),P(x,y+1,z+1)]))
        if (x,y+1,z) not in occ:  # face voltada para a esquerda-frente
            polys.append((f['left'], [P(x,y+1,z),P(x+1,y+1,z),P(x+1,y+1,z+1),P(x,y+1,z+1)]))
        if (x+1,y,z) not in occ:  # face direita-frente
            polys.append((f['right'], [P(x+1,y,z),P(x+1,y+1,z),P(x+1,y+1,z+1),P(x+1,y,z+1)]))
        for col,p in polys:
            st = f' stroke="{gapcol}" stroke-width="{gap}" stroke-linejoin="round"' if gap else ''
            out.append(f'<polygon points="{pts(p)}" fill="{col}"{st}/>')
    return ''.join(out)

def faces_for(mode):
    if mode=='dark':  return {'top':'#6F9BFF','left':C['blue'],'right':'#1238B8'}
    if mode=='light': return {'top':'#6F9BFF','left':C['blue'],'right':C['deep']}
    if mode=='white': return {'top':'#FFFFFF','left':'#FFFFFF','right':'#FFFFFF'}
    if mode=='black': return {'top':C['black'],'left':C['black'],'right':C['black']}
    if mode=='blue':  return {'top':C['blue'],'left':C['blue'],'right':C['blue']}

def accent_for(mode):
    if mode in('dark','light'): return {'top':'#BFE0FF','left':C['electric'],'right':'#2A86F0'}
    return faces_for(mode)

def bg_for(mode):
    return {'dark':C['night'],'light':C['white'],'white':C['blue'],'black':C['white'],'blue':C['white']}[mode]

# --- corpo do cubo: 4x4x4, camada superior em construção
N=4
BODY = {(x,y,z) for x in range(N) for y in range(N) for z in range(3)}
TOP = {(x,y,3) for x in range(N) for y in range(N)} - {(1,1,3),(2,1,3),(1,2,3),(2,2,3),(3,3,3),(3,2,3)}
CUBE = BODY|TOP

def symbol(mode='dark', head=True, size=None, bg=None):
    """Símbolo completo: cabeçote + feixe + voxel em deposição + cubo. viewBox 0 0 200 262"""
    s=22; ox=100; oy=172
    gapc = bg or bg_for(mode)
    fc=faces_for(mode); ac=accent_for(mode)
    mono = mode in ('white','black','blue')
    ink = {'white':'#FFFFFF','black':C['black'],'blue':C['blue']}.get(mode)
    g=[]
    # cubo
    g.append(voxels(CUBE, s, ox, oy, fc, 2, gapc))
    # voxel em deposição, centralizado sobre o vazio
    vs=15
    P=iso(1.5,1.5,5.3,s)
    vx=ox+P[0]; vy=oy+P[1]-vs*0.0
    g.append(voxels({(0,0,0)}, vs, vx, vy-vs*0.5, ac, 1.4, gapc))
    pc = ink if mono else C['electric']
    g.append(f'<rect x="70" y="84" width="6" height="6" fill="{pc}" opacity="{1 if mono else .85}" transform="rotate(45 73 87)"/>')
    g.append(f'<rect x="126" y="76" width="5" height="5" fill="{pc}" opacity="{1 if mono else .6}" transform="rotate(45 128.5 78.5)"/>')
    if not mono:
        g.append(f'<path d="M98.8 64 h2.4 l1.6 18 h-5.6 z" fill="{C["electric"]}" opacity=".6"/>')
    if head:
        hb = ink if mono else (C['night'] if mode=='light' else '#18234F')
        hs = '' if mono else (f' stroke="{C["electric"]}" stroke-opacity=".6" stroke-width="1.2"' if mode=='dark' else '')
        rail = ink if mono else C['electric']
        g.append(f'<rect x="6" y="20" width="188" height="3" rx="1.5" fill="{rail}" opacity="{1 if mono else .95}"/>')
        g.append(f'<rect x="6" y="28" width="188" height="3" rx="1.5" fill="{rail}" opacity="{1 if mono else .45}"/>')
        g.append(f'<path d="M80 4 h40 l6 6 v28 l-6 6 h-40 l-6 -6 v-28 z" fill="{hb}"{hs}/>')
        fm = gapc if mono else C['electric']
        g.append(f'<path d="M93 14 l3 -3 h12 v4 h-10 v4 h8 v4 h-8 v8 h-5 z" fill="{fm}"/>')
        g.append(f'<path d="M91 44 h18 v6 l-4 6 h-10 l-4 -6 z" fill="{hb}"{hs}/>')
        g.append(f'<path d="M96 56 h8 l-4 8 z" fill="{ink if mono else C["electric"]}"/>')
    w = f' width="{size}"' if size else ''
    return f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 262"{w}>{"".join(g)}</svg>'

# ícone reduzido: cubo 3x3x3 com um voxel em deposição
ICUBE = {(x,y,z) for x in range(3) for y in range(3) for z in range(3)} - {(2,2,2)}
def icon(mode='dark', size=None, bg=None, tile=False, r=0):
    s=30; ox=100; oy=88
    gapc = bg or bg_for(mode)
    fc=faces_for(mode); ac=accent_for(mode)
    g=[]
    if tile:
        g.append(f'<rect width="200" height="200" rx="{r}" fill="{gapc}"/>')
    g.append(voxels(ICUBE, s, ox, oy, fc, 3, gapc))
    # voxel flutuando sobre a vaga
    P=iso(2,2,3.55,s)
    g.append(voxels({(0,0,0)}, s, ox+P[0], oy+P[1], ac, 3, gapc))
    w = f' width="{size}"' if size else ''
    return f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 200"{w}>{"".join(g)}</svg>'


# --- assinatura convertida em contornos (independe de fonte instalada)
import os as _os
from functools import lru_cache
@lru_cache(None)
def _font():
    from fontTools.ttLib import TTFont
    from fontTools.varLib import instancer
    f=TTFont(_os.path.join(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))),'fonts','Exo2.ttf'))
    return instancer.instantiateVariableFont(f,{'wght':600})
def text_path(txt, x, y, size, width, color):
    from fontTools.pens.svgPathPen import SVGPathPen
    from fontTools.pens.transformPen import TransformPen
    f=_font(); gs=f.getGlyphSet(); cmap=f.getBestCmap(); upm=f['head'].unitsPerEm; k=size/upm
    names=[cmap[ord(c)] for c in txt]
    adv=[gs[n].width*k for n in names]
    # largura sem o avanço final do último glifo -> distribui o espaçamento
    last_w = gs[names[-1]].width*k
    natural=sum(adv[:-1])+last_w
    track=(width-natural)/(len(txt)-1)
    out=[]; cx=x
    for n,a in zip(names,adv):
        pen=SVGPathPen(gs); tp=TransformPen(pen,(k,0,0,-k,cx,y)); gs[n].draw(tp)
        d=pen.getCommands()
        if d: out.append(d)
        cx+=a+track
    return f'<path d="{" ".join(out)}" fill="{color}"/>'

# --- Logotipo FORM: letras desenhadas em grade 100u, chanfros a 45°
LETTERS = {
 'F': (92, 'M0 14 L14 0 H92 V18 H18 V41 H74 V59 H18 V100 H0 Z'),
 'O': (112,'M22 0 H90 L112 22 V78 L90 100 H22 L0 78 V22 Z M30 18 L18 30 V70 L30 82 H82 L94 70 V30 L82 18 Z'),
 'R': (102,'M0 0 H86 L102 16 V46 L88 60 H70 L102 100 H79 L47 60 H18 V100 H0 Z M18 18 V42 H80 L84 38 V22 L80 18 Z'),
 'M': (122,'M0 100 V14 L14 0 H30 L61 42 L92 0 H108 L122 14 V100 H104 V28 L68 76 H54 L18 28 V100 Z'),
}
TRACK=18
def wordmark_paths(color, x0=0, y0=0, scale=1.0):
    x=0; out=[]
    for ch in 'FORM':
        w,d = LETTERS[ch]
        out.append(f'<path transform="translate({x0+x*scale:.2f} {y0}) scale({scale})" d="{d}" fill="{color}" fill-rule="evenodd"/>')
        x += w + TRACK
    return ''.join(out), (x-TRACK)*scale
WM_W = sum(LETTERS[c][0] for c in 'FORM') + TRACK*3   # 482

def wordmark(color=C['white'], tagline=True, tagcolor=None, size=None, rules=True):
    paths,_ = wordmark_paths(color)
    h = 100
    g=[paths]
    if tagline:
        tc = tagcolor or C['electric']
        g.append(text_path('3D PRINTING SOLUTIONS',64,150,23,WM_W-128,tc))
        if rules:
            g.append(f'<rect x="0" y="141" width="44" height="2" fill="{tc}"/><rect x="{WM_W-44}" y="141" width="44" height="2" fill="{tc}"/>')
        h = 160
    w = f' width="{size}"' if size else ''
    return f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {WM_W} {h}"{w}>{"".join(g)}</svg>'

def lockup_vertical(mode='dark', tagline=True, size=None):
    mono = mode in ('white','black','blue')
    wc = {'dark':C['white'],'light':C['night'],'white':'#FFFFFF','black':C['black'],'blue':C['blue']}[mode]
    tc = {'dark':C['electric'],'light':C['blue']}.get(mode, wc)
    sym = symbol(mode).split('>',1)[1].rsplit('</svg>',1)[0]
    paths,_ = wordmark_paths(wc, 0, 0, 1)
    W=560; sx=(W-200*1.35)/2
    g=[f'<g transform="translate({sx} 0) scale(1.35)">{sym}</g>']
    g.append(f'<g transform="translate({(W-WM_W*0.95)/2} 380) scale(0.95)">{paths}</g>')
    H=480
    if tagline:
        g.append(text_path('3D PRINTING SOLUTIONS',(W-WM_W*.95)/2+58,530,22,WM_W*.95-116,tc))
        g.append(f'<rect x="{(W-WM_W*.95)/2}" y="521" width="40" height="2" fill="{tc}"/><rect x="{(W+WM_W*.95)/2-40}" y="521" width="40" height="2" fill="{tc}"/>')
        H=545
    w = f' width="{size}"' if size else ''
    return f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {W} {H}"{w}>{"".join(g)}</svg>'

def lockup_horizontal(mode='dark', tagline=True, size=None):
    wc = {'dark':C['white'],'light':C['night'],'white':'#FFFFFF','black':C['black'],'blue':C['blue']}[mode]
    tc = {'dark':C['electric'],'light':C['blue']}.get(mode, wc)
    ic = icon(mode).split('>',1)[1].rsplit('</svg>',1)[0]
    paths,_ = wordmark_paths(wc, 0, 0, 1)
    g=[f'<g transform="translate(0 -6) scale(1)">{ic}</g>']
    g.append(f'<g transform="translate(232 {38 if tagline else 50})">{paths}</g>')
    W=232+WM_W
    if tagline:
        g.append(text_path('3D PRINTING SOLUTIONS',234,176,22.4,WM_W-2,tc))
    w = f' width="{size}"' if size else ''
    return f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {W} 194"{w}>{"".join(g)}</svg>'
