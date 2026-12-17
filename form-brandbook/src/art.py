"""Ilustrações vetoriais de apoio: renders de produtos, grafismos, ícones, padrões."""
import math
from logo import C, voxels, iso, pts

def gear(cx, cy, r=80, teeth=12, depth=16, hole=26, top='#1A56FF', side='#0B2E8F', bg='#0A1230', uid='g'):
    """Engrenagem com extrusão (render estilizado)."""
    def path(ox, oy):
        p=[]
        for i in range(teeth*4):
            a = 2*math.pi*i/(teeth*4)
            rr = r if (i%4) in (1,2) else r*0.82
            p.append((ox+rr*math.cos(a), oy+rr*0.62*math.sin(a)))
        d='M'+' L'.join(f'{x:.1f} {y:.1f}' for x,y in p)+' Z'
        # furo
        d+=f' M{ox+hole:.1f} {oy:.1f} A{hole} {hole*0.62:.1f} 0 1 0 {ox-hole:.1f} {oy:.1f} A{hole} {hole*0.62:.1f} 0 1 0 {ox+hole:.1f} {oy:.1f} Z'
        return d
    out=[]
    for k in range(depth,0,-2):
        out.append(f'<path d="{path(cx,cy+k)}" fill="{side}" fill-rule="evenodd"/>')
    out.append(f'<path d="{path(cx,cy)}" fill="url(#gt{uid})" fill-rule="evenodd"/>')
    # linhas de camada no topo (anéis)
    for rr in (r*0.70, r*0.58, r*0.46):
        out.append(f'<ellipse cx="{cx}" cy="{cy}" rx="{rr:.1f}" ry="{rr*0.62:.1f}" fill="none" stroke="#ffffff" stroke-opacity=".10" stroke-width="1"/>')
    defs=f'<defs><linearGradient id="gt{uid}" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#7FA6FF"/><stop offset=".55" stop-color="{top}"/><stop offset="1" stop-color="#1645D6"/></linearGradient></defs>'
    return defs+''.join(out)

def vase(cx, base_y, h=230, w=90, uid='v', c1='#3DA5FF', c2='#1A56FF', c3='#0B2E8F'):
    """Vaso com linhas de camada visíveis (assinatura da manufatura aditiva)."""
    prof=[]
    n=40
    for i in range(n+1):
        t=i/n
        rr = w*(0.55+0.45*math.sin(math.pi*(0.15+0.85*t))*1.0) * (1-0.25*t) + 6*math.sin(t*math.pi*6)
        prof.append((rr, base_y - h*t))
    left=[(cx-r_,y) for r_,y in prof]; right=[(cx+r_,y) for r_,y in prof][::-1]
    d='M'+' L'.join(f'{x:.1f} {y:.1f}' for x,y in left+right)+' Z'
    lines=''.join(f'<line x1="{cx-w*1.3}" x2="{cx+w*1.3}" y1="{base_y-k:.1f}" y2="{base_y-k:.1f}" stroke="#000" stroke-opacity=".22" stroke-width="1"/>' for k in range(0,h,4))
    top_r=prof[-1][0]
    return (f'<defs><linearGradient id="vs{uid}" x1="0" x2="1"><stop offset="0" stop-color="{c3}"/><stop offset=".35" stop-color="{c2}"/><stop offset=".62" stop-color="{c1}"/><stop offset="1" stop-color="{c3}"/></linearGradient>'
            f'<clipPath id="vc{uid}"><path d="{d}"/></clipPath></defs>'
            f'<ellipse cx="{cx}" cy="{base_y+4}" rx="{w*1.1}" ry="12" fill="#000" opacity=".35"/>'
            f'<path d="{d}" fill="url(#vs{uid})"/><g clip-path="url(#vc{uid})">{lines}</g>'
            f'<ellipse cx="{cx}" cy="{base_y-h}" rx="{top_r:.1f}" ry="{top_r*0.28:.1f}" fill="{c3}" stroke="{c1}" stroke-width="2"/>')

ROBOT = set()
for x in range(1,4):
    for y in range(1,3):
        for z in range(0,2): ROBOT.add((x,y,z))      # pernas/base
for x in range(0,5):
    for y in range(0,3):
        for z in range(2,5): ROBOT.add((x,y,z))      # tronco
for x in range(1,4):
    for y in range(0,3):
        for z in range(5,8): ROBOT.add((x,y,z))      # cabeça
ROBOT.add((2,1,8))
ROBOT -= {(2,0,3)}

def robot(ox, oy, s=16, bg='#0A1230'):
    oy = oy + 9*s  # (ox,oy) = topo da figura
    body={'top':'#F4F7FF','left':'#C9D3EA','right':'#97A3C2'}
    acc={'top':'#6F9BFF','left':'#1A56FF','right':'#0B2E8F'}
    eye={'top':'#BFE0FF','left':'#3DA5FF','right':'#2A86F0'}
    extra={}
    for c in ROBOT:
        if c[2] in (0,1) or c[2]==8: extra[c]=acc
    extra[(1,2,6)]=eye; extra[(3,2,6)]=eye
    for x in range(0,5): extra[(x,2,4)]=acc
    return voxels(ROBOT, s, ox, oy, body, 1.2, bg, extra)

def stand(ox, oy, s=10, bg='#0A1230'):
    """Suporte de celular (voxel L inclinado)."""
    cells=set()
    for x in range(0,10):
        for y in range(0,12):
            cells.add((x,y,0))
    for x in range(0,10):
        for k in range(0,9):
            cells.add((x,1+k//3, 1+k))
    for x in range(0,10): cells.add((x,10,1)); cells.add((x,11,1))
    f={'top':'#E8EEFF','left':'#B7C4E6','right':'#8796BD'}
    return voxels(cells, s, ox, oy, f, 0, bg)

def grip(cx, cy, w=70, h=210, uid='gr'):
    """Adaptador ergonômico para talher (solução PCD) — render estilizado."""
    out=[f'<defs><linearGradient id="gg{uid}" x1="0" x2="1"><stop offset="0" stop-color="#0B2E8F"/><stop offset=".4" stop-color="#1A56FF"/><stop offset=".7" stop-color="#5E8EFF"/><stop offset="1" stop-color="#0B2E8F"/></linearGradient>'
         f'<linearGradient id="gm{uid}" x1="0" x2="1"><stop offset="0" stop-color="#6B7488"/><stop offset=".5" stop-color="#E6EAF2"/><stop offset="1" stop-color="#6B7488"/></linearGradient></defs>']
    # talher metálico
    out.append(f'<rect x="{cx-7}" y="{cy-h/2-120}" width="14" height="150" rx="7" fill="url(#gm{uid})"/>')
    out.append(f'<ellipse cx="{cx}" cy="{cy-h/2-128}" rx="26" ry="38" fill="url(#gm{uid})"/>')
    # cabo impresso
    out.append(f'<rect x="{cx-w/2}" y="{cy-h/2}" width="{w}" height="{h}" rx="{w/2}" fill="url(#gg{uid})"/>')
    for k in range(6):
        y=cy-h/2+30+k*30
        out.append(f'<rect x="{cx-w/2-3}" y="{y}" width="{w+6}" height="10" rx="5" fill="#0B2E8F" opacity=".55"/>')
    for k in range(0,int(h),5):
        out.append(f'<line x1="{cx-w/2}" x2="{cx+w/2}" y1="{cy-h/2+k}" y2="{cy-h/2+k}" stroke="#000" stroke-opacity=".12"/>')
    return ''.join(out)

def keychain(cx, cy, txt='ANA', uid='k'):
    return (f'<rect x="{cx-110}" y="{cy-34}" width="220" height="68" rx="16" fill="#0B2E8F"/>'
            f'<rect x="{cx-110}" y="{cy-42}" width="220" height="68" rx="16" fill="#1A56FF"/>'
            f'<circle cx="{cx-84}" cy="{cy-8}" r="10" fill="#0A1230"/>'
            f'<text x="{cx+14}" y="{cy+6}" text-anchor="middle" font-family="Exo 2" font-weight="800" font-size="38" letter-spacing="4" fill="#fff">{txt}</text>'
            f'<circle cx="{cx-84}" cy="{cy-8}" r="26" fill="none" stroke="#C9D3EA" stroke-width="5" transform="translate(-34 -30)"/>')

# ---------- padrões ----------
def pattern_iso(w, h, col='#1A56FF', op=.18, s=28, uid='pi'):
    """Malha isométrica (estrutura técnica)."""
    dx=s*math.cos(math.radians(30))*2; dy=s
    return (f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}"><defs><pattern id="{uid}" width="{dx:.2f}" height="{dy*2:.2f}" patternUnits="userSpaceOnUse">'
            f'<path d="M0 {dy:.2f} L{dx/2:.2f} {dy/2:.2f} L{dx:.2f} {dy:.2f} L{dx/2:.2f} {dy*1.5:.2f} Z M{dx/2:.2f} {dy/2:.2f} V-{dy:.2f} M{dx/2:.2f} {dy*1.5:.2f} V{dy*3:.2f}" fill="none" stroke="{col}" stroke-opacity="{op}" stroke-width="1"/>'
            f'</pattern></defs><rect width="100%" height="100%" fill="url(#{uid})"/></svg>')

def pattern_voxel_field(w, h, bg, seed=3, cols=None, s=18):
    """Campo de voxels dispersos: padrão institucional 'construção'."""
    import random
    random.seed(seed)
    cells=set()
    for x in range(-2,40):
        for y in range(-2,40):
            if random.random()<0.10: cells.add((x,y,0))
            if random.random()<0.025: cells.add((x,y,1))
    f={'top':'#2B4A9E','left':'#17306F','right':'#0F2254'} if cols is None else cols
    g=voxels(cells, s, w/2, -h*0.45, f, 1, bg)
    return f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w} {h}" width="{w}" height="{h}" preserveAspectRatio="xMidYMid slice">{g}</svg>'

ICONS = {
 'Produtos':'M12 3 L20 7.5 V16.5 L12 21 L4 16.5 V7.5 Z M4 7.5 L12 12 L20 7.5 M12 12 V21',
 'Sob medida':'M5 19 L6 14.5 L16 4.5 L19.5 8 L9.5 18 Z M14 6.5 L17.5 10',
 'Acessíveis':'M12 20 C12 20 4.5 15.5 4.5 9.8 A3.8 3.8 0 0 1 12 8 A3.8 3.8 0 0 1 19.5 9.8 C19.5 15.5 12 20 12 20 Z',
 'Processo':'M12 4 L20.5 8.5 L12 13 L3.5 8.5 Z M3.5 12.5 L12 17 L20.5 12.5 M3.5 16.5 L12 21 L20.5 16.5',
 'Brindes':'M4.5 10.5 H19.5 V20 H4.5 Z M3.5 7 H20.5 V10.5 H3.5 Z M12 7 V20 M12 7 C10 3 6.5 4 8 7 M12 7 C14 3 17.5 4 16 7',
 'Contato':'M4 5 H20 V16 H9.5 L5 19.5 V16 H4 Z',
 'Jogos':'M7 9 H17 A4 4 0 0 1 17 17 H7 A4 4 0 0 1 7 9 Z M8 11.5 V14.5 M6.5 13 H9.5 M15.5 12 L15.6 12 M17 14 L17.1 14',
 'Casa':'M4 11 L12 4 L20 11 V20 H4 Z M10 20 V14 H14 V20',
}
def icon_svg(name, col='#fff', sw=1.6, size=60):
    return f'<svg viewBox="0 0 24 24" width="{size}" height="{size}"><path d="{ICONS[name]}" fill="none" stroke="{col}" stroke-width="{sw}" stroke-linejoin="round" stroke-linecap="round"/></svg>'
