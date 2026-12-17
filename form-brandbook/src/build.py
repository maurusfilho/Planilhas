"""Gera o Brand Book FORM (HTML 1920x1080 por página) -> PDF via Playwright."""
import base64, os, sys, math
sys.path.insert(0, os.path.dirname(__file__))
from logo import *
from art import *

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
def b64(p): return base64.b64encode(open(p,'rb').read()).decode()
EXO = b64(os.path.join(ROOT,'fonts','Exo2.ttf')); MAN = b64(os.path.join(ROOT,'fonts','Manrope.ttf'))

def inner(svg):  # conteúdo interno de um <svg>
    return svg.split('>',1)[1].rsplit('</svg>',1)[0]

def svgwrap(body, vb, w=None, h=None, style=''):
    a = (f' width="{w}"' if w else '') + (f' height="{h}"' if h else '')
    return f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="{vb}"{a} style="{style}">{body}</svg>'

def uri(svg):
    return 'data:image/svg+xml;base64,' + base64.b64encode(svg.encode()).decode()

CSS = f"""
@font-face{{font-family:'Exo 2';src:url(data:font/ttf;base64,{EXO}) format('truetype');font-weight:100 900}}
@font-face{{font-family:'Manrope';src:url(data:font/ttf;base64,{MAN}) format('truetype');font-weight:200 800}}
@page{{size:1920px 1080px;margin:0}}
*{{box-sizing:border-box;margin:0;padding:0}}
html,body{{background:#2a2f3d}}
.page{{width:1920px;height:1080px;position:relative;overflow:hidden;font-family:'Manrope';color:#0A1230;background:#fff;break-after:page;margin:0 auto}}
.dark{{background:#0A1230;color:#fff}}
.mist{{background:#EEF2F9}}
.blue{{background:#1A56FF;color:#fff}}
.layers::before{{content:'';position:absolute;inset:0;background:repeating-linear-gradient(0deg,rgba(255,255,255,.028) 0 1px,transparent 1px 6px);pointer-events:none}}
.light.layers::before,.mist.layers::before{{background:repeating-linear-gradient(0deg,rgba(10,18,48,.035) 0 1px,transparent 1px 6px)}}
.hd{{position:absolute;top:52px;left:96px;right:96px;display:flex;justify-content:space-between;align-items:center;font:600 14px 'Exo 2';letter-spacing:.32em;text-transform:uppercase;color:#8A93A8;z-index:5}}
.hd b{{color:#1A56FF;font-weight:700}} .dark .hd b{{color:#3DA5FF}}
.ft{{position:absolute;bottom:44px;left:96px;right:96px;display:flex;justify-content:space-between;font:600 13px 'Exo 2';letter-spacing:.28em;text-transform:uppercase;color:#8A93A8;z-index:5}}
.ft .pg{{color:#0A1230}} .dark .ft .pg,.blue .ft .pg{{color:#fff}}
.blue .hd,.blue .ft{{color:rgba(255,255,255,.75)}} .blue .hd b{{color:#fff}}
.kicker{{font:700 16px 'Exo 2';letter-spacing:.34em;text-transform:uppercase;color:#1A56FF;display:flex;align-items:center;gap:16px}}
.dark .kicker{{color:#3DA5FF}}
.kicker::before{{content:'';width:34px;height:3px;background:currentColor}}
.h1{{font:700 92px/.98 'Exo 2';letter-spacing:-.015em}}
.h2{{font:700 60px/1.02 'Exo 2';letter-spacing:-.01em}}
.h3{{font:700 30px/1.15 'Exo 2'}}
.h4{{font:700 15px 'Exo 2';letter-spacing:.24em;text-transform:uppercase;color:#1A56FF}}
.dark .h4{{color:#3DA5FF}}
.lead{{font:400 27px/1.5 'Manrope'}}
.p{{font:400 19px/1.62 'Manrope';color:#3A4363}}
.dark .p{{color:#B9C2D8}}
.muted{{color:#8A93A8}}
.abs{{position:absolute}}
.rec{{display:inline-flex;align-items:center;gap:8px;font:700 12px 'Exo 2';letter-spacing:.24em;text-transform:uppercase;padding:7px 12px 7px 10px;border:1.5px solid #3DA5FF;color:#3DA5FF;border-radius:2px}}
.light .rec,.mist .rec{{border-color:#1A56FF;color:#1A56FF}}
.rec::before{{content:'';width:7px;height:7px;background:currentColor;transform:rotate(45deg)}}
.chip{{display:inline-flex;align-items:center;gap:10px;padding:12px 20px;border:1.5px solid rgba(255,255,255,.18);font:600 18px 'Manrope';border-radius:2px}}
.light .chip,.mist .chip{{border-color:#D5DCEB}}
.card{{background:#fff;border:1px solid #DCE3F0;padding:34px}}
.dark .card{{background:rgba(255,255,255,.035);border-color:rgba(255,255,255,.10)}}
.cham{{clip-path:polygon(18px 0,100% 0,100% calc(100% - 18px),calc(100% - 18px) 100%,0 100%,0 18px)}}
.grid{{display:grid}}
.num{{font:800 15px 'Exo 2';color:#1A56FF;letter-spacing:.1em}}
.dark .num{{color:#3DA5FF}}
.tag{{font:700 13px 'Exo 2';letter-spacing:.22em;text-transform:uppercase}}
.ok,.no{{position:absolute;top:14px;left:14px;width:34px;height:34px;border-radius:50%;display:grid;place-items:center;font:800 18px 'Exo 2';color:#fff}}
.ok{{background:#1A9E5C}} .no{{background:#E5484D}}
.cap{{font:600 14px 'Manrope';color:#5B6582;margin-top:12px}}
.dark .cap{{color:#8A93A8}}
.phone{{width:380px;height:790px;border-radius:58px;background:#0b0d14;padding:13px;box-shadow:0 40px 80px rgba(0,0,0,.45),inset 0 0 0 2px #2b2f3d;position:relative}}
.phone .scr{{width:100%;height:100%;border-radius:46px;overflow:hidden;position:relative;background:#fff}}
.phone .notch{{position:absolute;top:22px;left:50%;transform:translateX(-50%);width:110px;height:30px;border-radius:20px;background:#000;z-index:9}}
.shadow{{box-shadow:0 30px 70px rgba(10,18,48,.28),0 6px 18px rgba(10,18,48,.12)}}
.dark .shadow{{box-shadow:0 40px 90px rgba(0,0,0,.55),0 8px 24px rgba(0,0,0,.35)}}
.ex{{font:800 128px/0.9 'Exo 2';letter-spacing:-.02em}}
.mono{{font:600 14px 'Exo 2';letter-spacing:.14em;text-transform:uppercase}}
"""

PAGES=[]
def page(body, theme='light', sec='', layers=True, foot=True):
    n=len(PAGES)+1
    cls=f"page {theme}"+(' layers' if layers else '')
    hd = f'<div class="hd"><span><b>{sec.split("—")[0].strip()}</b>&nbsp;&nbsp;{sec.split("—")[1].strip() if "—" in sec else ""}</span><span>FORM · Brand Book</span></div>' if sec else ''
    ft = f'<div class="ft"><span>Guia de Identidade Visual · v1.0 · 2026</span><span class="pg">{n:02d}</span></div>' if foot else ''
    PAGES.append(f'<section class="{cls}">{hd}{body}{ft}</section>')

def A(x,y,html,w=None,h=None,extra=''):
    st=f'left:{x}px;top:{y}px;'+(f'width:{w}px;' if w else '')+(f'height:{h}px;' if h else '')+extra
    return f'<div class="abs" style="{st}">{html}</div>'

def bg_svg(svg, op=1, extra=''):
    return f'<div class="abs" style="inset:0;opacity:{op};background:url({uri(svg)}) center/cover no-repeat;{extra}"></div>'

ISO_DARK = pattern_iso(1920,1080,'#3DA5FF',.07,34,'isoD')
ISO_LIGHT = pattern_iso(1920,1080,'#1A56FF',.08,34,'isoL')
FIELD = pattern_voxel_field(1920,1080,C['night'],5)

# ======================================================= 01 CAPA
page(
  bg_svg(FIELD,.55) +
  '<div class="abs" style="inset:0;background:radial-gradient(900px 700px at 72% 52%,rgba(26,86,255,.28),transparent 70%)"></div>' +
  A(1060,90, symbol('dark',size=640)) +
  A(96,96, wordmark(size=330)) +
  A(96,430, '<div class="kicker">Guia de Identidade Visual</div>') +
  A(96,480, '<div style="font:800 150px/.9 \'Exo 2\';letter-spacing:-.02em">Brand<br>Book</div>') +
  A(96,800, '<div class="lead" style="color:#B9C2D8;max-width:640px">Princípios, sistema visual e aplicações da marca FORM 3D Printing Solutions.</div>') +
  A(96,960, '<div class="mono" style="color:#8A93A8">Versão 1.0 &nbsp;·&nbsp; Dezembro 2026 &nbsp;·&nbsp; Uso interno e parceiros</div>'),
  'dark', layers=True, foot=False)

# ======================================================= 02 SUMÁRIO
toc = [('Marca',['Apresentação da FORM','História e essência','Propósito, missão, visão e valores','Posicionamento','Personalidade','Conceito criativo']),
       ('Logomarca',['Logomarca principal','Construção do símbolo','Construção do logotipo','Variações da logomarca','Área de proteção','Redução mínima','Usos corretos e incorretos']),
       ('Sistema visual',['Paleta cromática','Proporção e combinações','Sistema tipográfico','Tipografia em uso','Elementos gráficos','Padrões e texturas','Direção fotográfica','Direção de renderização 3D']),
       ('Voz e aplicações',['Tom de voz','Tom de voz na prática','Redes sociais: perfil e feed','Redes sociais: stories e destaques','Catálogo e apresentação de produtos','Proposta comercial e apresentação','Papelaria institucional','Embalagens e etiquetas','Encerramento'])]
cols=''; k=3
for grp,items in toc:
    lis=''
    for it in items:
        lis+=f'<div style="display:flex;gap:18px;padding:11px 0;border-bottom:1px solid #E2E7F1;font:500 19px Manrope"><span class="num" style="width:32px">{k:02d}</span>{it}</div>'; k+=1
    cols+=f'<div><div class="h4" style="margin-bottom:18px">{grp}</div>{lis}</div>'
page(A(96,150,'<div class="kicker">Sumário</div><div class="h1" style="margin-top:26px">Conteúdo</div>') +
     A(96,380,f'<div class="grid" style="grid-template-columns:repeat(4,1fr);gap:56px;width:1728px">{cols}</div>'),
     'light', '02 — Sumário')

# ======================================================= 03 APRESENTAÇÃO
cats=[('Jogos','Brinquedos e jogos'),('Produtos','Peças funcionais e utilitárias'),('Acessíveis','Soluções acessíveis (PCD)'),('Casa','Objetos para casa'),
      ('Brindes','Brindes personalizados'),('Brindes','Presentes e itens criativos'),('Sob medida','Peças sob encomenda'),('Processo','Produtos personalizados')]
chips=''.join(f'<div class="chip" style="gap:14px">{icon_svg(i,"#3DA5FF",1.7,26)}{t}</div>' for i,t in cats)
page(bg_svg(ISO_DARK,1)+
  A(96,170,'<div class="kicker">03 · Apresentação</div>') +
  A(96,230,'<div class="h1" style="font-size:118px">Olá, nós<br>somos a <span style="color:#3DA5FF">FORM.</span></div>') +
  A(96,510,'<div class="lead" style="color:#C9D3EA;max-width:820px">Um estúdio de impressão 3D que cria e produz objetos sob medida — de brinquedos e presentes a peças funcionais e soluções acessíveis. A gente pega uma ideia, um rabisco ou uma necessidade e entrega algo que dá para segurar na mão.</div>') +
  A(96,760,f'<div style="display:flex;flex-wrap:wrap;gap:12px;width:960px">{chips}</div>') +
  A(1120,170, f'<div class="card cham" style="width:704px;height:770px;padding:0;position:relative;overflow:hidden;background:linear-gradient(160deg,#122056,#0A1230)">'
     + A(0,0, svgwrap(robot(380,90,26,'#13215a'),'0 0 704 770',704,770))
     + A(30,330, svgwrap(vase(130,330,250,70,'ap1'),'0 0 260 360',260,360))
     + A(380,430, svgwrap(gear(150,120,110,12,22,34,uid='ap'),'0 0 300 260',300,260))
     + A(44,690,'<div class="mono" style="color:#8A93A8">Exemplos de objetos · render ilustrativo</div>')
     + '</div>'),
  'dark','03 — Apresentação')

# ======================================================= 04 HISTÓRIA
page(
  A(96,170,'<div class="kicker">04 · História e essência</div>') +
  A(96,230,'<div class="h1" style="font-size:76px">Tudo começou<br>com uma pergunta:<br><span style="color:#1A56FF">“e se eu imprimir isso?”</span></div>') +
  A(96,600,'<div class="p" style="font-size:21px;max-width:780px">A FORM nasceu da iniciativa de uma criança de 12 anos apaixonada por impressão 3D, criatividade e pela possibilidade de transformar ideias em objetos reais. A curiosidade virou teste; o teste virou peça; a peça virou negócio.<br><br>Essa origem é o nosso combustível — mas a marca foi construída para conversar com adultos, famílias, empresas e parceiros comerciais com a mesma credibilidade. A energia é jovem. O acabamento é profissional.</div>') +
  A(1060,170,'<div class="card cham" style="width:764px;height:770px;background:#0A1230;color:#fff;border:0;padding:64px;position:relative">'
     '<div class="h4" style="color:#3DA5FF">Essência da marca</div>'
     '<div style="font:800 64px/1.02 \'Exo 2\';margin-top:28px">Curiosidade<br>que vira<br>objeto.</div>'
     '<div style="display:grid;grid-template-columns:1fr 1fr;gap:28px 40px;margin-top:70px">'
     '<div><div class="ex" style="font-size:110px;color:#3DA5FF">12</div><div class="p" style="color:#B9C2D8">anos tinha quem fundou a FORM.</div></div>'
     '<div><div class="ex" style="font-size:110px;color:#3DA5FF">∞</div><div class="p" style="color:#B9C2D8">ideias possíveis de virar objeto.</div></div></div>'
     '<div class="p" style="color:#8A93A8;margin-top:44px;font-size:16px">Jovem na origem · sério no resultado · criativo no processo</div>'
     '</div>'),
  'light','04 — História e essência')

# ======================================================= 05 PROPÓSITO
pmv=[('Propósito','Provar que boas ideias merecem existir de verdade — fora da tela e dentro da vida das pessoas.'),
     ('Missão','Transformar ideias em objetos reais, úteis e surpreendentes, unindo criatividade, cuidado no acabamento e tecnologia de impressão 3D.'),
     ('Visão','Ser reconhecida como a marca de impressão 3D que faz o “uau” acontecer — criativa, confiável e acessível para pessoas e empresas.')]
vals=[('Curiosidade','Perguntar “e se?” antes de dizer “não dá”.'),('Criatividade útil','Ideia boa é ideia que funciona na mão de alguém.'),
      ('Cuidado em cada camada','Detalhe, acabamento e prazo tratados com seriedade.'),('Acessibilidade','Tecnologia a serviço de todos, inclusive de quem mais precisa.'),
      ('Transparência','Explicar o que é possível, com honestidade e sem jargão.'),('Aprender fazendo','Testar, errar rápido, melhorar sempre.')]
page(
  A(96,150,'<div class="kicker">05 · Plataforma de marca</div><div class="h2" style="margin-top:22px">Propósito, missão, visão e valores</div>') +
  A(1540,170,'<span class="rec">Recomendação</span>') +
  A(96,350,'<div class="grid" style="grid-template-columns:repeat(3,1fr);gap:28px;width:1728px">'+''.join(
     f'<div class="card cham" style="height:260px"><div class="h4">{t}</div><div style="font:600 25px/1.4 Manrope;margin-top:20px">{d}</div></div>' for t,d in pmv)+'</div>') +
  A(96,650,'<div class="h4" style="margin-bottom:22px">Valores</div><div class="grid" style="grid-template-columns:repeat(6,1fr);gap:20px;width:1728px">'+''.join(
     f'<div style="border-top:3px solid #3DA5FF;padding-top:20px"><div class="num">{i+1:02d}</div><div class="h3" style="font-size:23px;margin:12px 0 10px">{t}</div><div class="p" style="font-size:16px">{d}</div></div>' for i,(t,d) in enumerate(vals))+'</div>'),
  'dark','05 — Plataforma de marca')

# ======================================================= 06 POSICIONAMENTO
mapsvg = ('<rect x="0" y="0" width="640" height="640" fill="#F6F8FC"/>'
  '<line x1="320" y1="20" x2="320" y2="620" stroke="#C9D3EA" stroke-width="2"/><line x1="20" y1="320" x2="620" y2="320" stroke="#C9D3EA" stroke-width="2"/>'
  '<text x="320" y="14" text-anchor="middle" font-family="Exo 2" font-weight="700" font-size="14" letter-spacing="3" fill="#8A93A8">AUTORAL / CRIATIVO</text>'
  '<text x="320" y="636" text-anchor="middle" font-family="Exo 2" font-weight="700" font-size="14" letter-spacing="3" fill="#8A93A8">GENÉRICO / COMMODITY</text>'
  '<text x="26" y="312" font-family="Exo 2" font-weight="700" font-size="14" letter-spacing="3" fill="#8A93A8">LÚDICO</text>'
  '<text x="614" y="312" text-anchor="end" font-family="Exo 2" font-weight="700" font-size="14" letter-spacing="3" fill="#8A93A8">INDUSTRIAL</text>'
  '<circle cx="140" cy="470" r="34" fill="#DCE3F0"/><text x="140" y="530" text-anchor="middle" font-family="Manrope" font-size="15" fill="#8A93A8">Loja de brinquedos</text>'
  '<circle cx="520" cy="480" r="34" fill="#DCE3F0"/><text x="520" y="540" text-anchor="middle" font-family="Manrope" font-size="15" fill="#8A93A8">Bureau industrial</text>'
  '<circle cx="500" cy="150" r="34" fill="#DCE3F0"/><text x="500" y="210" text-anchor="middle" font-family="Manrope" font-size="15" fill="#8A93A8">Engenharia sob projeto</text>'
  '<circle cx="290" cy="170" r="62" fill="#1A56FF" opacity=".14"/><circle cx="290" cy="170" r="40" fill="#1A56FF"/>'
  '<text x="290" y="177" text-anchor="middle" font-family="Exo 2" font-weight="800" font-size="20" fill="#fff">FORM</text>')
page(
  A(96,150,'<div class="kicker">06 · Posicionamento</div><div class="h2" style="margin-top:22px;max-width:980px">Entre a brincadeira e a indústria, existe um lugar: o da ideia bem-feita.</div>') +
  A(96,430,'<div class="card cham" style="width:980px;background:#0A1230;color:#fff;border:0;padding:44px 48px"><div class="h4" style="color:#3DA5FF">Declaração de posicionamento</div>'
     '<div style="font:500 27px/1.5 Manrope;margin-top:18px">Para pessoas e empresas que querem algo que não existe pronto, a <b>FORM</b> é o estúdio de impressão 3D que transforma ideias em objetos personalizados — com criatividade, acabamento cuidadoso e atendimento próximo — porque cada peça é pensada para quem vai usar.</div></div>') +
  A(96,800,'<div class="grid" style="grid-template-columns:repeat(4,1fr);gap:24px;width:980px">'+''.join(
     f'<div style="border-left:3px solid #1A56FF;padding-left:18px"><div class="h3" style="font-size:22px">{t}</div><div class="p" style="font-size:15px;margin-top:6px">{d}</div></div>' for t,d in
     [('Criatividade','Soluções que surpreendem.'),('Personalização','Cada peça, um pedido.'),('Valor percebido','Preço intermediário, qualidade visível.'),('Acessibilidade','Fácil de entender e de pedir.')])+'</div>') +
  A(1184,300, svgwrap(mapsvg,'0 0 640 640',640,640)) +
  A(1184,960,'<div class="cap" style="margin:0">Mapa perceptivo ilustrativo — <b>recomendação</b> de território, não pesquisa de mercado.</div>'),
  'light','06 — Posicionamento')

# ======================================================= 07 PERSONALIDADE
traits=[('Inovadora','Sci-fi exagerada',.30),('Descontraída','Infantil',.38),('Jovial','Imatura',.34),('Criativa','Caótica',.30),
        ('Tecnológica','Fria e corporativa',.36),('Acessível','Barata / genérica',.32),('Funcional','Industrial pesada',.40)]
rows=''.join(
  f'<div style="display:grid;grid-template-columns:260px 1fr 260px;align-items:center;gap:30px;padding:17px 0;border-bottom:1px solid rgba(255,255,255,.08)">'
  f'<div class="h3" style="font-size:28px">{a}</div>'
  f'<div style="position:relative;height:4px;background:linear-gradient(90deg,#3DA5FF,#1A56FF 50%,rgba(255,255,255,.12) 50%)"><div style="position:absolute;left:{p*100}%;top:-9px;width:22px;height:22px;background:#3DA5FF;transform:rotate(45deg);box-shadow:0 0 0 6px rgba(61,165,255,.18)"></div></div>'
  f'<div style="font:600 20px Manrope;color:#8A93A8;text-decoration:line-through;text-decoration-color:#E5484D">{b}</div></div>' for a,b,p in traits)
page(
  A(96,150,'<div class="kicker">07 · Personalidade</div><div class="h2" style="margin-top:22px">Quem a FORM é — e até onde vai.</div>') +
  A(96,300,'<div style="display:grid;grid-template-columns:260px 1fr 260px;gap:30px;width:1728px" class="mono"><span style="color:#3DA5FF">A FORM é</span><span style="color:#8A93A8;text-align:center">intensidade ideal</span><span style="color:#8A93A8">A FORM não é</span></div>') +
  A(96,340,f'<div style="width:1728px">{rows}</div>') +
  A(96,890,'<div class="p" style="max-width:1300px">Se a FORM fosse uma pessoa, seria aquela amiga ou amigo que entende de tecnologia, explica sem complicar, tem ideias boas o tempo todo — e entrega o que promete.</div>'),
  'dark','07 — Personalidade')

# ======================================================= 08 CONCEITO
def step_svg(kind):
    if kind==0:
        return '<circle cx="100" cy="100" r="16" fill="#3DA5FF"/><circle cx="100" cy="100" r="40" fill="none" stroke="#3DA5FF" stroke-opacity=".5" stroke-width="2" stroke-dasharray="4 6"/><circle cx="100" cy="100" r="66" fill="none" stroke="#3DA5FF" stroke-opacity=".25" stroke-width="2" stroke-dasharray="2 8"/>'
    if kind==1:
        P=lambda x,y,z:(100+iso(x,y,z,34)[0],112+iso(x,y,z,34)[1])
        e=[((0,0,0),(2,0,0)),((0,0,0),(0,2,0)),((2,0,0),(2,2,0)),((0,2,0),(2,2,0)),((0,0,2),(2,0,2)),((0,0,2),(0,2,2)),((2,0,2),(2,2,2)),((0,2,2),(2,2,2)),((0,0,0),(0,0,2)),((2,0,0),(2,0,2)),((0,2,0),(0,2,2)),((2,2,0),(2,2,2))]
        s=''.join(f'<line x1="{P(*a)[0]:.1f}" y1="{P(*a)[1]:.1f}" x2="{P(*b)[0]:.1f}" y2="{P(*b)[1]:.1f}" stroke="#3DA5FF" stroke-width="2"/>' for a,b in e)
        return s+''.join(f'<circle cx="{P(*a)[0]:.1f}" cy="{P(*a)[1]:.1f}" r="4" fill="#fff"/>' for a,_ in e[:8])
    if kind==2:
        cells={(x,y,z) for x in range(3) for y in range(3) for z in range(1)}|{(x,y,1) for x in range(3) for y in range(3) if x+y<3}
        return voxels(cells,30,100,80,faces_for('dark'),2,C['night'])
    return voxels({(x,y,z) for x in range(3) for y in range(3) for z in range(3)},30,100,62,faces_for('dark'),2,C['night'])
steps=['Ideia','Modelo','Camadas','Objeto']; descs=['Um rabisco, uma necessidade, um “e se?”.','A ideia ganha medidas e geometria.','A impressora constrói, camada por camada.','Algo real, útil e surpreendente.']
st=''.join(f'<div style="text-align:center"><div style="height:210px">{svgwrap(step_svg(i),"0 0 200 210",210,210)}</div><div class="num" style="margin-top:8px">0{i+1}</div><div class="h3" style="margin:8px 0">{s}</div><div class="p" style="font-size:17px">{descs[i]}</div></div>' + ('<div style="align-self:center;margin-top:-90px;height:2px;background:repeating-linear-gradient(90deg,#3DA5FF 0 10px,transparent 10px 18px)"></div>' if i<3 else '') for i,s in enumerate(steps))
page(bg_svg(ISO_DARK,.8)+
  A(96,150,'<div class="kicker">08 · Conceito criativo</div>') +
  A(96,210,'<div style="font:800 128px/.92 \'Exo 2\';letter-spacing:-.02em">Ideias ganham<br><span style="color:#3DA5FF">FORM.</span></div>') +
  A(1080,220,'<div class="lead" style="color:#C9D3EA;max-width:740px">O conceito parte do gesto mais simbólico da impressão 3D: construir camada por camada. Toda comunicação da FORM mostra esse caminho — da ideia invisível ao objeto que dá para tocar.</div>'
              '<div style="margin-top:34px;display:flex;gap:12px;align-items:center"><span class="rec">Recomendação</span><span class="p" style="font-size:16px">Assinatura proposta, evoluída de “Você imagina. A FORM transforma em realidade.”</span></div>') +
  A(96,560,f'<div class="grid" style="grid-template-columns:1fr 90px 1fr 90px 1fr 90px 1fr;gap:10px;width:1728px">{st}</div>'),
  'dark','08 — Conceito criativo')

# ======================================================= 09 LOGO PRINCIPAL
page(
  '<div class="abs" style="inset:0;background:radial-gradient(700px 600px at 50% 46%,rgba(26,86,255,.22),transparent 70%)"></div>'+
  A(660,230, lockup_vertical('dark',size=600)) +
  A(96,170,'<div class="kicker">09 · Logomarca principal</div>') +
  A(96,240,'<div class="h3" style="max-width:420px;font-size:34px">A assinatura completa da FORM.</div><div class="p" style="max-width:420px;margin-top:22px">Use sempre que houver espaço: capas, embalagens, fachada, apresentações. Composta por <b style="color:#fff">símbolo</b>, <b style="color:#fff">logotipo</b> e <b style="color:#fff">assinatura descritiva</b>.</div>') +
  A(1440,240,'<div style="width:380px">'+''.join(f'<div style="display:flex;gap:16px;padding:16px 0;border-bottom:1px solid rgba(255,255,255,.1)"><span class="num">{a}</span><span style="font:500 18px Manrope;color:#C9D3EA">{b}</span></div>' for a,b in
     [('A','Símbolo — cabeçote + voxel em deposição + cubo em construção'),('B','Logotipo FORM — letras desenhadas com chanfros a 45°'),('C','Assinatura 3D PRINTING SOLUTIONS')])+'</div>'),
  'dark','09 — Logomarca principal')

# ======================================================= 10 CONSTRUÇÃO DO SÍMBOLO
ann = lambda x,y,x2,y2,t,anchor='start': (f'<line x1="{x}" y1="{y}" x2="{x2}" y2="{y2}" stroke="#1A56FF" stroke-width="1.5"/><circle cx="{x}" cy="{y}" r="5" fill="#1A56FF"/>'
      f'<text x="{x2+(10 if anchor=="start" else -10)}" y="{y2+6}" text-anchor="{anchor}" font-family="Exo 2" font-weight="700" font-size="15" letter-spacing="1.5" fill="#0A1230">{t}</text>')
symb = inner(symbol('light'))
cons = (f'<rect width="1000" height="820" fill="#F6F8FC"/>' + inner(pattern_iso(1000,820,'#1A56FF',.18,22*2.4,'isoC')) +
        f'<g transform="translate(300 70) scale(2.4)">{symb}</g>' +
        ann(590,110,810,90,'CABEÇOTE + F') + ann(545,225,810,215,'FEIXE') + ann(520,282,290,300,'VOXEL EM DEPOSIÇÃO','end') +
        ann(590,420,810,400,'CAMADA ATUAL') + ann(403,540,290,580,'GRADE 4×4×4','end') + ann(677,540,810,600,'3 TONS DE FACE'))
refs=[('Sem brilho, neon ou metálico','Cores chapadas garantem reprodução fiel em impressão, bordado, gravação a laser e telas pequenas.'),
      ('Grade 4 × 4 × 4','Menos módulos que o original: o cubo continua legível em tamanhos reduzidos.'),
      ('Isometria a 30°','Toda a construção segue uma grade isométrica — a mesma usada nos grafismos.'),
      ('Três tons por face','Luz vinda do alto à esquerda: topo claro, face esquerda Azul FORM, face direita Azul Profundo.'),
      ('Cabeçote simplificado','Silhueta chanfrada que conversa com as letras; o monograma F foi preservado.'),
      ('Conceito intacto','A impressora segue “construindo” o cubo — a ideia original foi mantida.')]
page(
  A(96,150,'<div class="kicker">10 · Construção do símbolo</div><div class="h2" style="margin-top:22px;font-size:52px;max-width:760px">Refinar sem perder o reconhecimento.</div>') +
  A(96,370,'<div class="grid" style="grid-template-columns:1fr 1fr;gap:28px 36px;width:680px">'+''.join(
     f'<div><div style="display:flex;gap:12px;align-items:baseline"><span class="num">{i+1:02d}</span><span class="h3" style="font-size:21px">{t}</span></div><div class="p" style="font-size:15.5px;margin-top:8px">{d}</div></div>' for i,(t,d) in enumerate(refs))+'</div>') +
  A(824,150, svgwrap(cons,'0 0 1000 820',1000,820)),
  'light','10 — Construção do símbolo')

# ======================================================= 11 CONSTRUÇÃO DO LOGOTIPO
wmp,_ = wordmark_paths('#FFFFFF')
gridlines=''.join(f'<line x1="-40" x2="{WM_W+40}" y1="{y}" y2="{y}" stroke="#3DA5FF" stroke-opacity=".35" stroke-dasharray="4 5"/>' for y in (0,18,41,50,59,82,100))
xs=[0]; acc=0
for ch in 'FORM':
    acc+=LETTERS[ch][0]; xs.append(acc); acc+=TRACK; xs.append(acc)
vlines=''.join(f'<line y1="-30" y2="130" x1="{x}" x2="{x}" stroke="#3DA5FF" stroke-opacity=".35" stroke-dasharray="4 5"/>' for x in xs[:-1])
lw = (f'<g transform="translate(60 60)">{gridlines}{vlines}{wmp}'
      f'<rect x="92" y="0" width="18" height="100" fill="#E5484D" opacity=".35"/><text x="101" y="124" text-anchor="middle" font-family="Exo 2" font-weight="700" font-size="12" fill="#E5484D">18u</text>'
      f'<path d="M0 14 L14 0" stroke="#E5484D" stroke-width="3"/><path d="M22 0 L0 22" transform="translate(110 0)" stroke="#E5484D" stroke-width="3"/>'
      f'<text x="{WM_W+56}" y="6" font-family="Exo 2" font-size="12" fill="#8A93A8">0</text><text x="{WM_W+56}" y="54" font-family="Exo 2" font-size="12" fill="#8A93A8">50</text><text x="{WM_W+56}" y="104" font-family="Exo 2" font-size="12" fill="#8A93A8">100u</text></g>')
page(
  A(96,150,'<div class="kicker">11 · Construção do logotipo</div><div class="h2" style="margin-top:22px;font-size:52px">Letras desenhadas, não digitadas.</div>') +
  A(96,330, svgwrap(lw,f'0 0 {WM_W+160} 220',1180,None)) +
  A(1360,330,'<div style="width:460px">'+''.join(f'<div style="padding:18px 0;border-bottom:1px solid rgba(255,255,255,.1)"><div class="h4">{a}</div><div style="font:500 18px/1.5 Manrope;color:#C9D3EA;margin-top:6px">{b}</div></div>' for a,b in
     [('Altura','100 unidades (u) — base de toda a grade.'),('Traço','18u em todas as hastes. Equilíbrio entre peso e abertura.'),('Chanfro','Cortes a 45° (14–22u) ecoam o cabeçote e as arestas do cubo.'),('Espaçamento','18u entre letras, igual ao traço. Nunca alterar.'),('Assinatura','Exo 2 SemiBold, caixa alta, justificada à largura do logotipo.')])+'</div>') +
  A(96,860,'<div class="p" style="max-width:1150px">O logotipo é um desenho exclusivo inspirado nas formas do original — largo, geométrico e com cantos cortados. Por ser vetorial e próprio, não depende de nenhuma fonte instalada e nunca deve ser redigitado.</div>'),
  'dark','11 — Construção do logotipo')

# ======================================================= 12 VARIAÇÕES
def tile(content, bg, label, w=410, h=300, pad=40):
    return (f'<div><div style="width:{w}px;height:{h}px;background:{bg};display:grid;place-items:center;padding:{pad}px;border:1px solid #E2E7F1">{content}</div>'
            f'<div class="cap">{label}</div></div>')
var = [
 tile(lockup_vertical('dark',size=200),C['night'],'01 · Principal vertical — fundo escuro'),
 tile(lockup_vertical('light',size=200),'#fff','02 · Principal vertical — fundo claro'),
 tile(lockup_horizontal('dark',size=330),C['night'],'03 · Horizontal com assinatura'),
 tile(lockup_horizontal('light',tagline=False,size=330),'#fff','04 · Horizontal sem assinatura'),
 tile(lockup_vertical('dark',tagline=False,size=210),'#0B2E8F','05 · Vertical sem assinatura'),
 tile(lockup_horizontal('dark',tagline=False,size=250),C['night'],'06 · Reduzida (ícone + logotipo)'),
 tile(symbol('light',size=170),'#EEF2F9','07 · Símbolo isolado'),
 tile(icon('dark',size=150,tile=True,r=34),'#fff','08 · Ícone (perfil, app, favicon)'),
 tile(lockup_horizontal('white',size=330),C['blue'],'09 · Monocromática negativa'),
 tile(lockup_horizontal('black',size=330),'#fff','10 · Monocromática positiva (preto)'),
 tile(lockup_horizontal('blue',tagline=False,size=330),'#fff','11 · Monocromática Azul FORM'),
 tile(wordmark(C['night'],True,C['blue'],size=310),'#fff','12 · Logotipo isolado com assinatura'),
]
page(
  A(96,140,'<div class="kicker">12 · Variações da logomarca</div>') +
  A(96,200,f'<div class="grid" style="grid-template-columns:repeat(4,410px);gap:26px 29px">{"".join(var[:8])}</div>'),
  'light','12 — Variações', layers=False)
page(
  A(96,140,'<div class="kicker">12 · Variações da logomarca — monocromáticas e logotipo</div>') +
  A(96,200,f'<div class="grid" style="grid-template-columns:repeat(4,410px);gap:26px 29px">{"".join(var[8:])}</div>') +
  A(96,600,'<div class="grid" style="grid-template-columns:repeat(3,1fr);gap:40px;width:1728px">'+''.join(
     f'<div style="border-top:3px solid #1A56FF;padding-top:18px"><div class="h3" style="font-size:22px">{a}</div><div class="p" style="font-size:16px;margin-top:8px">{b}</div></div>' for a,b in
     [('Quando usar a vertical','Formatos quadrados ou verticais: capas, embalagens, perfis, cartazes. É a versão preferencial.'),
      ('Quando usar a horizontal','Espaços largos e baixos: cabeçalhos de site, rodapés, assinaturas de e-mail, etiquetas.'),
      ('Quando usar o ícone','Abaixo dos tamanhos mínimos, perfis de redes sociais, favicon, carimbos, brindes pequenos e gravações.'),
      ('Monocromáticas','Gravação a laser, serigrafia de 1 cor, carimbos, documentos P&B e aplicações sobre peças impressas.'),
      ('Com ou sem assinatura','Com assinatura em materiais de apresentação. Sem, quando o contexto já explica o que a FORM faz.'),
      ('Fundo escuro x claro','Fundo Azul Noturno é a aplicação de maior impacto. Fundo branco para documentos e embalagens claras.')])+'</div>'),
  'light','12 — Variações', layers=False)

# ======================================================= 13 ÁREA DE PROTEÇÃO
hz = inner(lockup_horizontal('light'))
W_H = 232+WM_W
prot = (f'<rect x="-100" y="-100" width="{W_H+200}" height="394" fill="#E8EEFF"/>'
        f'<rect x="-100" y="-100" width="{W_H+200}" height="394" fill="none" stroke="#1A56FF" stroke-dasharray="6 6" stroke-width="2"/>'
        f'<rect x="0" y="0" width="{W_H}" height="194" fill="#fff"/>{hz}'
        + ''.join(f'<rect x="{x}" y="{y}" width="100" height="100" fill="none" stroke="#1A56FF" stroke-width="1.5"/><text x="{x+50}" y="{y+58}" text-anchor="middle" font-family="Exo 2" font-weight="800" font-size="30" fill="#1A56FF">X</text>' for x,y in [(-100,-100),(W_H,-100),(-100,194),(W_H,194)])
        + f'<line x1="{W_H+40}" y1="38" x2="{W_H+40}" y2="138" stroke="#E5484D" stroke-width="2"/><text x="{W_H+52}" y="94" font-family="Exo 2" font-weight="800" font-size="22" fill="#E5484D">X</text>')
vt = inner(lockup_vertical('dark'))
prot2 = (f'<rect x="-120" y="-120" width="800" height="785" fill="none" stroke="#3DA5FF" stroke-dasharray="6 6" stroke-width="2"/>{vt}')
page(
  A(96,150,'<div class="kicker">13 · Área de proteção</div><div class="h2" style="margin-top:22px;font-size:52px">Espaço para respirar.</div>') +
  A(96,330,'<div class="p" style="max-width:560px">A área de proteção é igual a <b>X = altura do logotipo FORM</b> (a altura das letras). Nenhum texto, imagem, borda ou elemento gráfico pode invadir esse espaço.<br><br>Em aplicações muito pequenas, use no mínimo <b>X/2</b>, desde que a peça não pareça “apertada”.</div>') +
  A(760,260, svgwrap(prot,f'-110 -110 {W_H+220} 414',1060,None)) +
  A(96,700,'<div class="card cham" style="width:560px;background:#0A1230;color:#fff;border:0;display:flex;gap:30px;align-items:center;padding:30px">'
           + svgwrap(prot2,'-130 -130 820 805',190,None) + '<div><div class="h4" style="color:#3DA5FF">Versão vertical</div><div class="p" style="color:#B9C2D8;font-size:16px;margin-top:8px">A mesma regra vale para a vertical e para o ícone isolado.</div></div></div>'),
  'light','13 — Área de proteção')

# ======================================================= 14 REDUÇÃO MÍNIMA
mins=[('Principal vertical',lockup_vertical('dark',size=None),'30 mm','160 px',[110,84,64]),
      ('Horizontal',lockup_horizontal('dark'),'35 mm','140 px',[260,190,140]),
      ('Logotipo FORM',wordmark(tagline=False),'18 mm','72 px',[200,120,72]),
      ('Ícone',icon('dark'),'7 mm','24 px',[96,48,24])]
rows=''
for nm,sv,mm,px,sizes in mins:
    ims=''.join(f'<div style="display:flex;flex-direction:column;align-items:center;justify-content:flex-end;gap:10px"><div style="width:{s}px">{sv.replace("<svg ", f"<svg width=\"{s}\" ",1)}</div><span class="mono" style="color:#5B6582;font-size:11px">{s}px</span></div>' for s in sizes)
    rows+=(f'<div style="display:grid;grid-template-columns:300px 1fr 180px 180px;align-items:end;gap:30px;padding:18px 0;border-bottom:1px solid rgba(255,255,255,.1)">'
           f'<div class="h3" style="font-size:24px">{nm}</div><div style="display:flex;gap:50px;align-items:flex-end">{ims}</div>'
           f'<div><div class="h4">Impresso</div><div class="h3" style="font-size:34px;margin-top:6px">{mm}</div></div><div><div class="h4">Digital</div><div class="h3" style="font-size:34px;margin-top:6px">{px}</div></div></div>')
page(
  A(96,150,'<div class="kicker">14 · Redução mínima</div><div class="h2" style="margin-top:22px;font-size:52px">Pequeno, mas sempre legível.</div>') +
  A(96,290,f'<div style="width:1728px">{rows}</div>') +
  A(96,975,'<div class="p" style="font-size:14px">Medidas = largura total da marca. Abaixo do mínimo, troque para a versão seguinte da lista — até chegar ao ícone. Para gravação em peças impressas, teste antes: o mínimo físico depende do bico e da altura de camada.</div>'),
  'dark','14 — Redução mínima')

# ======================================================= 15 USOS CORRETOS E INCORRETOS
H = lockup_horizontal('light',size=300); HD=lockup_horizontal('dark',size=300)
def u(content,bg,ok,txt):
    return (f'<div><div style="position:relative;width:410px;height:220px;background:{bg};display:grid;place-items:center;overflow:hidden;border:1px solid #E2E7F1">{content}<div class="{"ok" if ok else "no"}">{"✓" if ok else "✕"}</div></div><div class="cap">{txt}</div></div>')
photo_bg = f'linear-gradient(135deg,#d7dde8,#9aa6bd 40%,#e8c9a0 70%,#7c8aa6)'
use=[u(HD,C['night'],True,'Azul Noturno: aplicação preferencial'),
     u(H,'#fff',True,'Fundo branco ou Cinza Névoa'),
     u(lockup_horizontal('white',size=300),C['blue'],True,'Negativa sobre Azul FORM'),
     u(f'<div style="position:absolute;inset:0;background:url({uri(FIELD)}) center/cover"></div><div style="position:relative">{HD}</div>',C['night'],True,'Sobre padrão institucional escurecido'),
     u(f'<div style="transform:scaleX(1.45)">{H}</div>','#fff',False,'Não distorcer ou achatar'),
     u(f'<div style="transform:rotate(-14deg)">{H}</div>','#fff',False,'Não rotacionar'),
     u(lockup_horizontal('light',size=300).replace('#1A56FF','#E5484D').replace('#0B2E8F','#8b1c1f').replace('#6F9BFF','#ff9a9c'),'#fff',False,'Não alterar as cores'),
     u(f'<div style="filter:drop-shadow(0 0 14px #3DA5FF) drop-shadow(0 0 28px #3DA5FF)">{HD}</div>',C['night'],False,'Não aplicar brilhos, neon ou sombras'),
     u(f'<div style="position:absolute;inset:0;background:{photo_bg}"></div><div style="position:relative">{H}</div>','#fff',False,'Não usar sobre fundos sem contraste'),
     u('<div style="font:400 64px Georgia;letter-spacing:.1em;color:#0A1230">FORM</div>','#fff',False,'Não redigitar o logotipo com outra fonte'),
     u(f'<div style="display:flex;flex-direction:row-reverse;align-items:center;gap:20px">{icon("light",size=90)}{wordmark(C["night"],False,size=180)}</div>','#fff',False,'Não reorganizar os elementos'),
     u(f'<div style="padding:18px;border:4px solid #1A56FF;border-radius:999px">{lockup_horizontal("light",tagline=False,size=240)}</div>','#fff',False,'Não adicionar contornos ou molduras')]
page(
  A(96,140,'<div class="kicker">15 · Usos corretos e incorretos</div>') +
  A(96,200,f'<div class="grid" style="grid-template-columns:repeat(4,410px);gap:22px 29px">{"".join(use)}</div>'),
  'light','15 — Usos corretos e incorretos', layers=False)

# ======================================================= 16 PALETA
pal=[('Azul FORM','#1A56FF','26 · 86 · 255','88 · 64 · 0 · 0','Principal','Cor-assinatura. Símbolo, destaques, botões, fundos de impacto.'),
     ('Azul Profundo','#0B2E8F','11 · 46 · 143','100 · 80 · 0 · 30','Secundário','Sombras do símbolo, blocos de apoio, gradientes sutis.'),
     ('Azul Elétrico','#3DA5FF','61 · 165 · 255','70 · 30 · 0 · 0','Destaque','Detalhes, ícones, linhas técnicas, acentos sobre fundo escuro. Usar pouco.'),
     ('Azul Claro','#A9C8FF','169 · 200 · 255','33 · 18 · 0 · 0','Apoio claro','Fundos suaves, gráficos, estados de interface.'),
     ('Azul Noturno','#0A1230','10 · 18 · 48','95 · 85 · 40 · 60','Escuro','Fundo institucional. Substitui o preto puro na maior parte das peças.'),
     ('Preto Institucional','#05070F','5 · 7 · 15','60 · 50 · 40 · 100','Preto','Textos em impressão, versão monocromática, gravações.'),
     ('Branco','#FFFFFF','255 · 255 · 255','0 · 0 · 0 · 0','Base','Respiro, fundos de documentos, textos sobre escuro.'),
     ('Cinza Grafite','#8A93A8','138 · 147 · 168','45 · 35 · 20 · 5','Cinza de apoio','Legendas, informações técnicas, linhas divisórias.'),
     ('Cinza Névoa','#EEF2F9','238 · 242 · 249','6 · 3 · 0 · 0','Fundo neutro','Fundos claros alternativos, cartões, tabelas.')]
def sw(n,h,rgb,cmyk,role,use,big=False):
    tc = '#0A1230' if h in ('#FFFFFF','#EEF2F9','#A9C8FF','#3DA5FF') else '#fff'
    bd = 'border:1px solid #2A3566;' if h in ('#0A1230','#05070F') else ''
    return (f'<div style="display:flex;flex-direction:column;height:100%"><div style="background:{h};{bd}color:{tc};height:{330 if big else 190}px;padding:22px;display:flex;flex-direction:column;justify-content:space-between">'
            f'<span class="tag" style="opacity:.8">{role}</span><span class="h3" style="font-size:{30 if big else 22}px">{n}</span></div>'
            f'<div style="padding-top:14px;font:600 13.5px/1.75 \'Exo 2\';letter-spacing:.06em;color:#C9D3EA">HEX {h}<br>RGB {rgb}<br>CMYK {cmyk}</div>'
            f'<div class="p" style="font-size:13.5px;line-height:1.5;margin-top:8px">{use}</div></div>')
page(
  A(96,140,'<div class="kicker">16 · Paleta cromática</div>') +
  A(96,196,'<div class="h2" style="font-size:52px">O azul é a nossa assinatura.</div>') +
  A(96,300,'<div class="grid" style="grid-template-columns:repeat(3,1fr);gap:22px;width:860px">'+''.join(sw(*p,big=True) for p in pal[:3])+'</div>') +
  A(990,300,'<div class="grid" style="grid-template-columns:repeat(3,1fr);gap:22px;width:834px;row-gap:26px">'+''.join(sw(*p) for p in pal[3:])+'</div>') +
  A(96,830,'<div class="p" style="font-size:14px;max-width:820px">CMYK: valores de referência para impressão em papel couché. Azuis vibrantes como o Azul FORM ficam fora do gamut CMYK — sempre solicite prova de cor à gráfica. Para máxima fidelidade, considere cor especial Pantone® equivalente (a definir com o fornecedor).</div>'),
  'dark','16 — Paleta cromática')

# ======================================================= 17 PROPORÇÃO E COMBINAÇÕES
bar=[('#0A1230',46,'Azul Noturno 45%'),('#FFFFFF',24,'Branco 25%'),('#1A56FF',18,'Azul FORM 18%'),('#0B2E8F',6,'Profundo 6%'),('#3DA5FF',3,'Elétrico 3%'),('#8A93A8',3,'Cinzas 3%')]
barh=''.join(f'<div style="flex:{p};background:{c};border:1px solid #E2E7F1;position:relative"></div>' for c,p,_ in bar)
barl=''.join(f'<div style="flex:{p};font:600 13px Manrope;color:#5B6582;padding-top:10px;white-space:nowrap;overflow:visible">{l if p>4 else ""}</div>' for c,p,l in bar)
combos=[('#0A1230','#FFFFFF','Branco / Noturno','17,8:1','AAA'),('#0A1230','#3DA5FF','Elétrico / Noturno','7,4:1','AAA'),('#1A56FF','#FFFFFF','Branco / Azul FORM','5,3:1','AA'),
        ('#FFFFFF','#0A1230','Noturno / Branco','17,8:1','AAA'),('#FFFFFF','#1A56FF','Azul FORM / Branco','5,3:1','AA'),('#EEF2F9','#0B2E8F','Profundo / Névoa','9,4:1','AAA'),
        ('#3DA5FF','#0A1230','Noturno / Elétrico','7,4:1','AAA'),('#1A56FF','#0A1230','Noturno / Azul FORM','3,4:1','Só títulos')]
cmb=''.join(f'<div style="background:{b};color:{f};padding:22px;height:170px;display:flex;flex-direction:column;justify-content:space-between;border:1px solid #E2E7F1"><span style="font:800 40px \'Exo 2\'">Aa</span><div><div style="font:700 14px Manrope">{n}</div><div style="font:600 12px \'Exo 2\';letter-spacing:.12em;opacity:.8">{r} · {lv}</div></div></div>' for b,f,n,r,lv in combos)
page(
  A(96,140,'<div class="kicker">17 · Proporção e combinações</div><div class="h2" style="margin-top:22px;font-size:52px">Muito escuro, bastante respiro, azul na medida.</div>') +
  A(96,350,f'<div style="width:1728px"><div style="display:flex;height:110px">{barh}</div><div style="display:flex">{barl}</div></div>') +
  A(96,540,'<div class="h4" style="margin-bottom:18px">Combinações de texto e fundo (contraste WCAG)</div>'+f'<div class="grid" style="grid-template-columns:repeat(8,1fr);gap:14px;width:1728px">{cmb}</div>') +
  A(96,830,'<div class="p" style="font-size:16px;max-width:1500px">Proporção recomendada para peças de comunicação. Materiais de documento (propostas, catálogos impressos) podem inverter a lógica: Branco como dominante e Azul Noturno nos blocos de destaque. O Azul Elétrico funciona como “luz”: pequenas doses, nunca em grandes áreas.</div>'),
  'light','17 — Proporção e combinações')

# ======================================================= 18 TIPOGRAFIA
weights=''.join(f'<div style="font:{w} 30px \'Exo 2\';padding:8px 0;border-bottom:1px solid rgba(255,255,255,.08);display:flex;justify-content:space-between"><span>{n}</span><span style="color:#8A93A8;font:600 14px \'Exo 2\';letter-spacing:.1em">{w}</span></div>' for n,w in [('Medium',500),('SemiBold',600),('Bold',700),('ExtraBold',800)])
mweights=''.join(f'<div style="font:{w} 26px Manrope;padding:8px 0;border-bottom:1px solid rgba(255,255,255,.08);display:flex;justify-content:space-between"><span>{n}</span><span style="color:#8A93A8;font:600 14px \'Exo 2\';letter-spacing:.1em">{w}</span></div>' for n,w in [('Regular',400),('Medium',500),('SemiBold',600),('Bold',700)])
page(
  A(96,140,'<div class="kicker">18 · Sistema tipográfico</div>') +
  A(96,210,'<div class="h4">Principal · Títulos e destaques</div><div style="font:800 300px/0.9 \'Exo 2\';margin-top:10px;letter-spacing:-.02em">Aa</div><div class="h2" style="font-size:64px;margin-top:6px">Exo 2</div>'
           '<div class="p" style="max-width:520px;margin-top:14px">Geométrica e futurista, com terminais retos que dialogam com os chanfros do logotipo — sem cair no visual de videogame.</div>') +
  A(640,420,f'<div style="width:280px">{weights}</div>') +
  A(1010,210,'<div class="h4">Secundária · Textos e comunicação comercial</div><div style="font:700 300px/0.9 Manrope;margin-top:10px;letter-spacing:-.03em">Aa</div><div style="font:700 64px Manrope;margin-top:6px">Manrope</div>'
           '<div class="p" style="max-width:480px;margin-top:14px">Moderna, aberta e muito legível em textos longos, propostas, catálogos e telas pequenas.</div>') +
  A(1540,420,f'<div style="width:284px">{mweights}</div>') +
  A(96,860,'<div style="width:1728px;display:flex;justify-content:space-between;align-items:center;border-top:1px solid rgba(255,255,255,.12);padding-top:26px">'
           '<div style="font:600 30px \'Exo 2\';letter-spacing:.04em">ABCDEFGHIJKLMNOPQRSTUVWXYZ 0123456789</div><div style="font:500 26px Manrope;color:#C9D3EA">áéíóú ãõ ç — R$ 1.234,56 · 0,2 mm</div></div>'
           '<div class="mono" style="color:#8A93A8;margin-top:16px;font-size:12px">Ambas gratuitas no Google Fonts (licença OFL) · Alternativas de sistema: Arial Black (títulos) e Arial (textos)</div>'),
  'dark','18 — Sistema tipográfico')

# ======================================================= 19 TIPOGRAFIA EM USO
spec=lambda t: f'<div class="mono" style="color:#8A93A8;font-size:11.5px;margin-bottom:10px">{t}</div>'
page(
  A(96,140,'<div class="kicker">19 · Tipografia em uso</div>') +
  A(96,200,'<div style="width:1000px">'
     + spec('Título · Exo 2 ExtraBold · 72/76 · -1%') + '<div style="font:800 72px/1.05 \'Exo 2\';letter-spacing:-.01em">Sua ideia merece<br>existir de verdade.</div>'
     + '<div style="height:36px"></div>' + spec('Subtítulo · Exo 2 SemiBold · 30/38') + '<div style="font:600 30px/1.25 \'Exo 2\';color:#1A56FF">Impressão 3D sob medida, do primeiro rabisco à peça pronta.</div>'
     + '<div style="height:36px"></div>' + spec('Texto corrido · Manrope Regular · 19/30') + '<div class="p" style="max-width:860px;color:#3A4363">Cada peça é modelada a partir da sua necessidade e impressa camada por camada. Você acompanha o processo, aprova o modelo e recebe um objeto feito para durar — e para chamar atenção.</div>'
     + '<div style="height:36px"></div>' + spec('Informação técnica · Exo 2 SemiBold · caixa alta · +14%') +
     '<div style="display:flex;gap:40px" class="mono"><span>Material: PLA</span><span>Altura de camada: 0,2 mm</span><span>Dimensões: 80 × 80 × 120 mm</span></div>'
     '<div class="cap" style="font-size:12px">Valores ilustrativos — preencher com os dados reais de cada produto.</div></div>') +
  A(1180,200,'<div class="card cham" style="width:644px;background:#0A1230;color:#fff;border:0;padding:44px">'
     + spec('Preço · Exo 2 ExtraBold + Manrope') +
     '<div style="font:600 18px Manrope;color:#B9C2D8">a partir de</div><div style="display:flex;align-items:flex-start;gap:8px"><span style="font:700 34px \'Exo 2\';margin-top:14px">R$</span><span style="font:800 120px/1 \'Exo 2\';letter-spacing:-.02em">49</span><span style="font:800 48px \'Exo 2\';margin-top:12px">,90</span></div>'
     '<div class="cap" style="margin-top:4px">Valor ilustrativo</div></div>'
     '<div style="height:28px"></div>'
     '<div class="cham" style="width:644px;background:#1A56FF;color:#fff;padding:44px">' + spec('Chamada promocional · Exo 2 ExtraBold · caixa alta').replace('#8A93A8','#C9D9FF') +
     '<div style="font:800 54px/1 \'Exo 2\';text-transform:uppercase">Seu nome.<br>Sua cor.<br>Sua FORM.</div>'
     '<div style="display:inline-block;margin-top:24px;background:#fff;color:#1A56FF;font:800 16px \'Exo 2\';letter-spacing:.2em;padding:14px 22px">PEÇA O SEU</div></div>'),
  'light','19 — Tipografia em uso')

# ======================================================= 20 ELEMENTOS GRÁFICOS
def el_box(svg, title, desc):
    return (f'<div class="card cham" style="padding:0;overflow:hidden"><div style="height:250px;background:#0D1840;display:grid;place-items:center">{svg}</div>'
            f'<div style="padding:24px 28px"><div class="h3" style="font-size:22px">{title}</div><div class="p" style="font-size:15px;margin-top:8px">{desc}</div></div></div>')
e1 = svgwrap(voxels({(0,0,0)},60,150,40,faces_for('dark'),2,'#0D1840')+voxels({(0,0,0)},30,250,110,accent_for('dark'),2,'#0D1840')+voxels({(0,0,0)},16,60,160,faces_for('dark'),1,'#0D1840'),'0 0 300 230',300,230)
e2 = svgwrap(''.join(f'<rect x="20" y="{30+i*14}" width="{260-abs(i-7)*14}" height="8" fill="{"#3DA5FF" if i==0 else "#1A56FF"}" opacity="{1-i*0.05:.2f}"/>' for i in range(14)),'0 0 300 230',300,230)
tp='M20 190 H90 V150 H40 V110 H150 V70 H70 V40 H270'
e3 = svgwrap(f'<path d="{tp}" fill="none" stroke="#3DA5FF" stroke-width="2.5" stroke-dasharray="8 7"/><circle cx="270" cy="40" r="8" fill="#3DA5FF"/><circle cx="270" cy="40" r="18" fill="none" stroke="#3DA5FF" stroke-opacity=".4" stroke-width="2"/><circle cx="20" cy="190" r="5" fill="#fff"/>','0 0 300 230',300,230)
e4 = svgwrap(inner(pattern_iso(300,230,'#3DA5FF',.5,24,'ie4')),'0 0 300 230',300,230)
e5 = svgwrap('<path d="M40 30 H260 L280 50 V200 H60 L40 180 Z" fill="none" stroke="#3DA5FF" stroke-width="2"/>'
             '<path d="M20 30 H32 M40 10 V22 M268 200 H280 M260 208 V220" stroke="#fff" stroke-width="1.5"/>'
             '<text x="70" y="70" font-family="Exo 2" font-weight="700" font-size="13" letter-spacing="3" fill="#8A93A8">REF. 001</text>'
             '<rect x="70" y="140" width="120" height="6" fill="#3DA5FF"/><rect x="70" y="156" width="80" height="6" fill="#1A56FF"/>','0 0 300 230',300,230)
e6 = svgwrap('<line x1="150" y1="120" x2="150" y2="30" stroke="#3DA5FF" stroke-width="2"/><line x1="150" y1="120" x2="240" y2="170" stroke="#fff" stroke-width="2"/><line x1="150" y1="120" x2="60" y2="170" stroke="#A9C8FF" stroke-width="2"/>'
             '<text x="158" y="40" font-family="Exo 2" font-weight="800" font-size="20" fill="#3DA5FF">Z</text><text x="244" y="186" font-family="Exo 2" font-weight="800" font-size="20" fill="#fff">X</text><text x="40" y="186" font-family="Exo 2" font-weight="800" font-size="20" fill="#A9C8FF">Y</text>'
             '<circle cx="150" cy="120" r="6" fill="#fff"/><text x="168" y="118" font-family="Exo 2" font-weight="600" font-size="12" letter-spacing="2" fill="#8A93A8">X 120 · Y 080 · Z 045</text>','0 0 300 230',300,230)
els=[(e1,'Voxel','O módulo do símbolo. Usado isolado, em sequência ou como marcador de lista.'),(e2,'Linhas de camada','Faixas horizontais que lembram o fatiamento. Fundos, divisórias, barras de progresso.'),
     (e3,'Trajeto do cabeçote','Linha tracejada com bico. Conecta etapas, indica percurso, “desenha” caminhos.'),(e4,'Malha isométrica','A grade técnica da marca. Fundos discretos, sempre com baixa opacidade.'),
     (e5,'Moldura técnica','Cantos chanfrados e marcas de corte. Enquadra produtos, preços e destaques.'),(e6,'Coordenadas XYZ','Eixos e coordenadas como detalhe editorial: legendas, fichas técnicas.')]
page(
  A(96,140,'<div class="kicker">20 · Elementos gráficos</div><div class="h2" style="margin-top:22px;font-size:48px">Um vocabulário visual feito de camadas e cubos.</div>') +
  A(96,330,'<div class="grid" style="grid-template-columns:repeat(6,1fr);gap:20px;width:1728px">'+''.join(el_box(s.replace('width="300" height="230"','width="260" height="200"'),t,d) for s,t,d in els)+'</div>') +
  A(96,850,'<div class="p" style="max-width:1500px;font-size:17px">Regra de ouro: no máximo <b style="color:#fff">dois elementos gráficos por peça</b>. Eles apoiam a mensagem e nunca competem com a logomarca ou com o produto.</div>'),
  'dark','20 — Elementos gráficos')

# ======================================================= 21 PADRÕES
def pat_layers(w,h):
    return f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}"><rect width="100%" height="100%" fill="#1A56FF"/>'+''.join(f'<rect x="0" y="{y}" width="{w}" height="3" fill="#fff" opacity="{0.06+0.18*(y/h):.2f}"/>' for y in range(0,h,9))+'</svg>'
def pat_toolpath(w,h):
    d='M0 20 '+''.join(f'L{w} {20+i*28} L{w} {34+i*28} L0 {34+i*28} L0 {48+i*28} ' for i in range(int(h/28)+1))
    return f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}"><rect width="100%" height="100%" fill="#EEF2F9"/><path d="{d}" fill="none" stroke="#1A56FF" stroke-opacity=".35" stroke-width="2"/></svg>'
pats=[(pattern_voxel_field(840,320,C['night'],9),'Campo de voxels','Fundo institucional para capas, embalagens e redes.'),
      (pat_layers(840,320),'Camadas','Faixas horizontais em degradê de opacidade.'),
      (f'<svg xmlns="http://www.w3.org/2000/svg" width="840" height="320"><rect width="100%" height="100%" fill="#fff"/>{inner(pattern_iso(840,320,"#1A56FF",.22,26,"ip2"))}</svg>','Malha isométrica','Para documentos, propostas e papelaria.'),
      (pat_toolpath(840,320),'Trajetória (preenchimento)','Inspirado no preenchimento interno da peça.')]
page(
  A(96,140,'<div class="kicker">21 · Padrões e texturas</div>') +
  A(96,200,'<div class="grid" style="grid-template-columns:1fr 1fr;gap:28px 48px;width:1728px">'+''.join(
      f'<div><div style="height:320px;background:url({uri(s)}) center/cover;border:1px solid #E2E7F1"></div><div style="display:flex;justify-content:space-between;margin-top:14px"><span class="h3" style="font-size:22px">{t}</span><span class="p" style="font-size:15px">{d}</span></div></div>' for s,t,d in pats)+'</div>') +
  A(96,950,'<div class="p" style="font-size:15px">Os padrões são fundos: sempre abaixo de 30% de contraste visual em relação ao conteúdo principal. Nunca aplicar a logomarca diretamente sobre áreas densas do padrão.</div>'),
  'light','21 — Padrões e texturas', layers=False)

# ======================================================= 22 DIREÇÃO FOTOGRÁFICA
def frame(content, w, h, label, bg='linear-gradient(160deg,#1b2440,#0b1022)'):
    return (f'<div><div style="width:{w}px;height:{h}px;background:{bg};position:relative;overflow:hidden">{content}'
            f'<div class="abs" style="left:16px;bottom:14px" ><span class="mono" style="font-size:11px;color:#fff;background:rgba(10,18,48,.6);padding:6px 10px">{label}</span></div></div></div>')
macro = svgwrap(''.join(f'<path d="M0 {y} Q 300 {y-40} 600 {y+10}" stroke="#{"3DA5FF" if (y//12)%2 else "1A56FF"}" stroke-width="10" fill="none" opacity=".9"/>' for y in range(0,520,12)),'0 0 600 420',None,None,'width:100%;height:100%')
proc = svgwrap(f'<rect x="0" y="0" width="600" height="420" fill="#141b33"/><rect x="40" y="40" width="20" height="340" fill="#2b3456"/><rect x="540" y="40" width="20" height="340" fill="#2b3456"/><rect x="40" y="90" width="520" height="12" fill="#3a4466"/>'
               f'<g transform="translate(200 20) scale(1)">{inner(symbol("dark"))}</g><rect x="40" y="370" width="520" height="14" fill="#3a4466"/>','0 0 600 420',None,None,'width:100%;height:100%')
use_ = svgwrap(f'<rect width="600" height="420" fill="#d9dfeb"/><rect y="300" width="600" height="120" fill="#c1c9d9"/>{grip(300,240,uid="ph")}','0 0 600 420',None,None,'width:100%;height:100%')
amb = svgwrap(f'<rect width="600" height="420" fill="#e9edf4"/><rect y="290" width="600" height="130" fill="#cdd5e3"/>{vase(180,300,180,60,"pa")}<g transform="translate(330 0)">{stand(90,170,9,"#e9edf4")}</g>','0 0 600 420',None,None,'width:100%;height:100%')
det = svgwrap(f'<rect width="600" height="420" fill="#0f1530"/>{gear(300,200,170,14,30,60,uid="pd")}','0 0 600 420',None,None,'width:100%;height:100%')
page(
  A(96,140,'<div class="kicker">22 · Direção fotográfica</div><div class="h2" style="margin-top:22px;font-size:48px">Fotografia real: mostrar que é de verdade.</div>') +
  A(96,320, '<div style="display:grid;grid-template-columns:560px 340px 340px;grid-template-rows:250px 250px;gap:18px">'
     + f'<div style="grid-row:span 2">{frame(macro,560,518,"Macro de camadas")}</div>'
     + frame(proc,340,250,'Processo / bastidores') + frame(use_,340,250,'Produto em uso')
     + frame(amb,340,250,'Ambiente / lifestyle') + frame(det,340,250,'Detalhe de acabamento') + '</div>') +
  A(1400,320,'<div style="width:424px">'
     '<div class="h4">Faça</div><ul class="p" style="font-size:16px;margin:10px 0 26px 20px;line-height:1.7"><li>Luz suave lateral que revele as linhas de camada</li><li>Fundos neutros (branco, cinza, azul-noturno)</li><li>Mãos reais usando o produto — escala e propósito</li><li>Bastidores: impressora, bico, primeira camada</li><li>Um objeto azul como ponto focal quando possível</li></ul>'
     '<div class="h4" style="color:#E5484D">Evite</div><ul class="p" style="font-size:16px;margin:10px 0 0 20px;line-height:1.7"><li>Fotos de banco de imagem sem relação com 3D</li><li>Filtros saturados e luz neon colorida</li><li>Fundos bagunçados e luz amarelada</li><li>Produto cortado ou fora de foco</li></ul></div>') +
  A(96,870,'<div class="cap" style="font-size:13px">Quadros acima são referências de composição e enquadramento — substitua por fotografias reais dos produtos FORM.</div>'),
  'dark','22 — Direção fotográfica', layers=False)

# ======================================================= 23 DIREÇÃO DE RENDER 3D
hero = svgwrap(
   '<defs><radialGradient id="spot" cx=".5" cy=".35" r=".7"><stop offset="0" stop-color="#1d3a9e"/><stop offset=".6" stop-color="#0d1740"/><stop offset="1" stop-color="#070c22"/></radialGradient></defs>'
   '<rect width="1100" height="700" fill="url(#spot)"/>'
   + inner(pattern_iso(1100,700,'#3DA5FF',.06,30,'ihero')) +
   '<ellipse cx="550" cy="560" rx="420" ry="90" fill="#0b1336"/><ellipse cx="550" cy="540" rx="420" ry="90" fill="#16245c"/><ellipse cx="550" cy="540" rx="420" ry="90" fill="none" stroke="#3DA5FF" stroke-opacity=".5" stroke-width="2"/>'
   + f'<g transform="translate(0 0)">{robot(530,234,22,"#16245c")}</g>'
   + f'<g>{vase(280,560,230,62,"hv")}</g><g>{gear(820,500,100,12,22,32,uid="hg")}</g>'
   + '<circle cx="550" cy="60" r="300" fill="#3DA5FF" opacity=".04"/>','0 0 1100 700',1100,700)
specs=[('Iluminação','Luz principal suave do alto à esquerda (como no símbolo) + contraluz azul fino.'),('Fundo','Azul Noturno com degradê radial discreto, ou estúdio branco infinito.'),
       ('Materiais','Fiéis ao real: PLA fosco, PETG translúcido. Linhas de camada visíveis.'),('Câmera','3/4 isométrico ou frontal a 15°. Lente 50–85 mm, sem distorção.'),
       ('Composição','Produto herói central, base/pódio, no máximo 3 objetos.')]
page(
  A(96,140,'<div class="kicker">23 · Direção de renderização 3D</div><div class="h2" style="margin-top:22px;font-size:48px">Render: mostrar o que ainda vai existir.</div>') +
  A(96,320, f'<div class="shadow" style="width:1100px;height:600px;overflow:hidden">{hero.replace("width=\"1100\" height=\"700\"","width=\"1100\" height=\"700\" style=\"margin-top:-50px\"")}</div>') +
  A(1260,320,'<div style="width:564px">'+''.join(f'<div style="padding:14px 0;border-bottom:1px solid rgba(255,255,255,.1)"><div class="h4">{a}</div><div class="p" style="font-size:16px;margin-top:4px">{b}</div></div>' for a,b in specs)+
     '<div class="p" style="font-size:15px;margin-top:20px"><b style="color:#fff">Use para:</b> lançamentos, conceitos, visualização de pedidos personalizados antes de imprimir. Sempre identifique como “imagem ilustrativa” quando o produto ainda não existir fisicamente.</div></div>') +
  A(96,935,'<div class="cap" style="margin:0">Composição de referência — render ilustrativo produzido em vetor para este guia.</div>'),
  'dark','23 — Direção de renderização 3D', layers=False)

# ======================================================= 24 TOM DE VOZ
princ=[('Simples, não simplório','Explicamos tecnologia como quem conversa. Uma ideia por frase.'),('Criativo com propósito','Brincamos com as palavras quando isso ajuda a entender — nunca só para enfeitar.'),
       ('Técnico quando precisa','Dados técnicos aparecem em fichas e propostas. No resto, falamos de benefício.'),('Animado, sem exagero','Entusiasmo de quem ama o que faz. Sem gírias forçadas, sem excesso de emoji.')]
words=['criar','imaginar','camada por camada','sob medida','do seu jeito','tirar do papel','ganhar forma','uau','personalizado','feito para você','testar','detalhe','real','possível']
use_tbl=[('Vamos tirar sua ideia do papel?','Solicite um orçamento conforme suas necessidades.'),('Feito sob medida para você.','Produto customizável mediante especificação.'),
         ('Cada camada com cuidado.','Utilizamos tecnologia de ponta de última geração.'),('Isso dá pra fazer — e a gente mostra como.','Soluções inovadoras e disruptivas em manufatura aditiva.'),
         ('Ficou pronto! Olha só que demais.','OMG!!! 😱🔥🔥 Ficou INSANO, mlk!!!')]
page(
  A(96,140,'<div class="kicker">24 · Tom de voz</div><div class="h2" style="margin-top:22px;font-size:52px">A FORM fala como quem constrói junto.</div>') +
  A(96,330,'<div class="grid" style="grid-template-columns:repeat(4,1fr);gap:24px;width:1728px">'+''.join(
     f'<div class="card cham" style="height:200px"><div class="num">0{i+1}</div><div class="h3" style="font-size:23px;margin:10px 0">{a}</div><div class="p" style="font-size:15.5px">{b}</div></div>' for i,(a,b) in enumerate(princ))+'</div>') +
  A(96,580,'<div class="h4" style="margin-bottom:16px">Palavras da marca</div><div style="display:flex;flex-wrap:wrap;gap:10px;width:640px">'+''.join(f'<span class="chip" style="font-size:16px;padding:9px 16px">{w}</span>' for w in words)+'</div>') +
  A(820,580,'<div style="width:1004px"><div style="display:grid;grid-template-columns:1fr 1fr;gap:0"><div class="h4" style="padding-bottom:12px">Prefira</div><div class="h4" style="color:#E5484D;padding-bottom:12px">Evite</div>'+''.join(
     f'<div style="padding:12px 20px 12px 0;border-top:1px solid #E2E7F1;font:600 17px Manrope">“{a}”</div><div style="padding:12px 0;border-top:1px solid #E2E7F1;font:500 17px Manrope;color:#8A93A8">“{b}”</div>' for a,b in use_tbl)+'</div></div>'),
  'light','24 — Tom de voz')

# ======================================================= 25 TOM DE VOZ NA PRÁTICA
exs=[('Apresentação institucional','A FORM é um estúdio de impressão 3D que transforma ideias em objetos reais. Criamos brinquedos, peças funcionais, presentes, brindes e soluções acessíveis — tudo sob medida, camada por camada.'),
     ('Bio do Instagram','Ideias ganham FORM. ✦ Impressão 3D sob medida · Brinquedos, presentes, peças e soluções acessíveis · Peça a sua ↓'),
     ('Slogans','Ideias ganham FORM.  ·  Você imagina. A FORM transforma em realidade.  ·  Isso dá pra fazer.'),
     ('Chamadas publicitárias','“Se dá pra imaginar, dá pra imprimir.”  ·  “Presente que ninguém mais tem.”  ·  “O brinde que fica na mesa — não na gaveta.”'),
     ('Apresentação de produto','Suporte articulado para celular. Impresso em camadas de 0,2 mm, com encaixe firme e ângulo ajustável. Escolha a cor, a gente faz o resto.'),
     ('Comunicação comercial','Olá! Recebemos sua ideia e já estamos pensando no melhor jeito de produzi-la. Em seguida enviamos o modelo para sua aprovação, o prazo e o valor. Qualquer dúvida, é só chamar.')]
page(
  A(96,140,'<div class="kicker">25 · Tom de voz na prática</div>') +
  A(96,200,'<div class="grid" style="grid-template-columns:repeat(3,1fr);gap:24px;width:1728px">'+''.join(
     f'<div class="card cham" style="height:330px;display:flex;flex-direction:column;gap:18px"><div class="h4">{a}</div><div style="font:500 {22 if len(b)<140 else 19}px/1.55 Manrope;color:#E6EBF7">{b}</div></div>' for a,b in exs)+'</div>') +
  A(96,920,'<div class="cap" style="margin:0">Exemplos de linguagem. Medidas e características citadas são ilustrativas e devem refletir o produto real.</div>'),
  'dark','25 — Tom de voz na prática')

# ======================================================= POSTS (componentes)
def scaled(inner_html, base_w, base_h, w):
    k=w/base_w
    return f'<div style="width:{w}px;height:{base_h*k}px;overflow:hidden;position:relative"><div style="width:{base_w}px;height:{base_h}px;transform:scale({k});transform-origin:0 0;position:absolute;left:0;top:0">{inner_html}</div></div>'

def post(kind):
    S=540
    mini = lambda col: wordmark(col,False,size=70)
    if kind=='launch':
        return (f'<div style="width:{S}px;height:{S}px;background:radial-gradient(circle at 60% 40%,#1a2f7a,#0A1230 70%);color:#fff;position:relative;font-family:Manrope">'
                + A(260,40, svgwrap(vase(130,440,360,84,'p1'),'0 0 260 460',260,460))
                + A(36,40,'<span style="background:#3DA5FF;color:#0A1230;font:800 13px \'Exo 2\';letter-spacing:.2em;padding:7px 12px">NOVO</span>')
                + A(36,330,'<div style="font:800 44px/1 \'Exo 2\'">Vaso<br>Ondas</div><div style="font:500 17px Manrope;color:#B9C2D8;margin-top:12px">Camadas que viram design.</div>')
                + A(36,488, mini('#fff')) + '</div>')
    if kind=='know':
        return (f'<div style="width:{S}px;height:{S}px;background:#1A56FF;color:#fff;position:relative;overflow:hidden">'
                + f'<div class="abs" style="inset:0;background:url({uri(pat_layers(540,540))})"></div>'
                + A(40,44,'<div style="font:700 14px \'Exo 2\';letter-spacing:.3em">VOCÊ SABIA?</div>')
                + A(40,120,'<div style="font:800 44px/1.05 \'Exo 2\'">Uma peça 3D é construída em centenas de camadas.</div>')
                + A(40,360,'<div style="font:500 18px/1.5 Manrope;color:#DCE6FF;max-width:420px">Cada uma mais fina que um fio de cabelo grosso. É por isso que dá para criar formas impossíveis em outros processos.</div>')
                + A(40,480, mini('#fff')) + '</div>')
    if kind=='custom':
        return (f'<div style="width:{S}px;height:{S}px;background:#fff;position:relative;overflow:hidden">'
                + f'<div class="abs" style="inset:0;background:url({uri(pattern_iso(540,540,"#1A56FF",.14,24,"pc"))})"></div>'
                + A(40,40,'<div style="font:800 46px/1 \'Exo 2\';color:#0A1230;text-transform:uppercase">Seu nome.<br>Sua cor.<br><span style="color:#1A56FF">Sua FORM.</span></div>')
                + A(40,260, svgwrap(keychain(230,90,'LUCA','k1'),'0 0 460 170',460,170))
                + A(40,470,'<span style="background:#0A1230;color:#fff;font:800 13px \'Exo 2\';letter-spacing:.2em;padding:12px 18px">CHAVEIROS PERSONALIZADOS</span>') + '</div>')
    if kind=='pcd':
        return (f'<div style="width:{S}px;height:{S}px;background:#EEF2F9;position:relative;overflow:hidden">'
                + A(300,10, svgwrap(grip(120,330,80,230,'p4'),'0 0 240 520',240,520))
                + A(40,48,'<div style="font:700 13px \'Exo 2\';letter-spacing:.3em;color:#1A56FF">SOLUÇÕES ACESSÍVEIS</div>')
                + A(40,100,'<div style="font:800 40px/1.05 \'Exo 2\';color:#0A1230;width:290px">Tecnologia que facilita o dia a dia.</div>')
                + A(40,330,'<div style="font:500 17px/1.5 Manrope;color:#3A4363;width:270px">Adaptadores feitos sob medida para a mão de quem vai usar.</div>')
                + A(40,480, mini('#0A1230')) + '</div>')
    if kind=='process':
        return (f'<div style="width:{S}px;height:{S}px;background:#0A1230;color:#fff;position:relative;overflow:hidden">'
                + f'<div class="abs" style="inset:0;background:url({uri(pattern_iso(540,540,"#3DA5FF",.10,24,"pp"))})"></div>'
                + A(40,44,'<div style="font:700 13px \'Exo 2\';letter-spacing:.3em;color:#3DA5FF">DO ARQUIVO À PEÇA</div>')
                + A(40,90,'<div style="font:800 42px/1.05 \'Exo 2\'">4 etapas para<br>sua ideia existir</div>')
                + A(40,250,''.join(f'<div style="display:flex;gap:16px;align-items:center;margin-bottom:16px"><span style="width:38px;height:38px;background:#1A56FF;display:grid;place-items:center;font:800 16px \'Exo 2\'">{i+1}</span><span style="font:600 20px Manrope">{t}</span></div>' for i,t in enumerate(['Você conta a ideia','A gente modela','Você aprova','Imprimimos e entregamos'])))
                + '</div>')
    if kind=='price':
        return (f'<div style="width:{S}px;height:{S}px;background:linear-gradient(150deg,#1A56FF,#0B2E8F);color:#fff;position:relative;overflow:hidden">'
                + A(250,60, svgwrap(robot(150,90,17,'#1546d0'),'0 0 300 420',300,420))
                + A(40,44,'<div style="font:700 13px \'Exo 2\';letter-spacing:.3em">COLECIONÁVEIS</div><div style="font:800 40px/1.05 \'Exo 2\';margin-top:14px">Robô<br>Voxel</div>')
                + A(40,330,'<div style="font:600 16px Manrope;color:#C9D9FF">a partir de</div><div style="font:800 76px/1 \'Exo 2\'">R$ 49<span style="font-size:34px">,90</span></div>')
                + A(40,480, mini('#fff')) + '</div>')
    if kind=='quote':
        return (f'<div style="width:{S}px;height:{S}px;background:#0A1230;color:#fff;position:relative;overflow:hidden">'
                + A(330,300, icon('dark',size=260))
                + A(40,60,'<div style="font:800 54px/1.02 \'Exo 2\'">Você<br>imagina.</div><div style="font:800 54px/1.02 \'Exo 2\';color:#3DA5FF;margin-top:16px">A FORM<br>transforma<br>em realidade.</div>') + '</div>')
    if kind=='gear':
        return (f'<div style="width:{S}px;height:{S}px;background:#fff;position:relative;overflow:hidden">'
                + A(60,180, svgwrap(gear(210,140,170,14,30,52,uid="pg"),'0 0 420 320',420,320))
                + A(40,44,'<div style="font:700 13px \'Exo 2\';letter-spacing:.3em;color:#1A56FF">PEÇAS FUNCIONAIS</div><div style="font:800 40px/1.05 \'Exo 2\';color:#0A1230;margin-top:12px">Quebrou? A gente<br>imprime outra.</div>') + '</div>')
    if kind=='logo':
        return f'<div style="width:{S}px;height:{S}px;background:#0A1230;display:grid;place-items:center">{lockup_vertical("dark",size=300)}</div>'

def ig_profile():
    feed=['launch','know','custom','pcd','process','price','quote','gear','logo']
    grid=''.join(scaled(post(k),540,540,117) for k in feed)
    hl=''.join(f'<div style="text-align:center;width:58px"><div style="width:58px;height:58px;border-radius:50%;background:#0A1230;display:grid;place-items:center;box-shadow:0 0 0 2px #fff,0 0 0 3.5px #D5DCEB">{icon_svg(n,"#3DA5FF",1.7,26)}</div><div style="font:500 10px Manrope;margin-top:5px;color:#222">{n}</div></div>' for n in ['Produtos','Sob medida','Acessíveis','Processo','Contato'])
    return (f'<div class="phone"><div class="notch"></div><div class="scr" style="font-family:Manrope;color:#111">'
            '<div style="padding:62px 16px 10px;display:flex;justify-content:space-between;align-items:center"><b style="font-size:18px">form3d</b><span style="font-size:20px;letter-spacing:2px">≡</span></div>'
            f'<div style="display:flex;align-items:center;gap:22px;padding:4px 16px"><div style="width:84px;height:84px;border-radius:50%;overflow:hidden;flex:none">{icon("dark",size=84,tile=True)}</div>'
            '<div style="display:flex;gap:18px;text-align:center;font-size:12px"><div><b style="font-size:16px">48</b><br>posts</div><div><b style="font-size:16px">1.250</b><br>seguidores</div><div><b style="font-size:16px">180</b><br>seguindo</div></div></div>'
            '<div style="padding:10px 16px 0;font-size:12.5px;line-height:1.45"><b>FORM · 3D Printing Solutions</b><br>Ideias ganham FORM. ✦<br>Impressão 3D sob medida · brinquedos, presentes, peças e soluções acessíveis<br><span style="color:#1A56FF">Peça a sua ↓</span></div>'
            '<div style="display:flex;gap:6px;padding:10px 16px"><div style="flex:1;background:#1A56FF;color:#fff;border-radius:8px;text-align:center;padding:7px;font:700 12px Manrope">Orçamento</div><div style="flex:1;background:#EFEFEF;border-radius:8px;text-align:center;padding:7px;font:700 12px Manrope">Mensagem</div></div>'
            f'<div style="display:flex;gap:12px;padding:6px 16px 12px">{hl}</div>'
            f'<div style="display:grid;grid-template-columns:repeat(3,117px);gap:1.5px">{grid}</div>'
            '</div></div>')

page(
  A(96,140,'<div class="kicker">26 · Redes sociais — perfil e feed</div><div class="h2" style="margin-top:22px;font-size:46px;max-width:620px">Um feed que parece vitrine — e não mural.</div>') +
  A(96,360,'<div class="p" style="max-width:560px">Alterne três ritmos: <b>produto</b> (fundo escuro, produto em destaque), <b>conteúdo</b> (fundo Azul FORM ou branco, informação útil) e <b>marca</b> (frases e assinatura). Ícone da marca como foto de perfil.</div>'
           '<div style="display:flex;gap:14px;margin-top:28px"><span class="rec">Recomendação</span><span class="p" style="font-size:15px">@form3d — sugestão de usuário</span></div>'
           '<div class="cap" style="margin-top:14px">Números do perfil são ilustrativos.</div>') +
  A(96,640,f'<div style="display:flex;gap:18px">{scaled(post("launch"),540,540,250)}{scaled(post("know"),540,540,250)}</div><div class="cap">Templates: lançamento · conteúdo educativo</div>') +
  A(720,145, ig_profile()) +
  A(1170,190,f'<div class="shadow">{scaled(post("pcd"),540,540,320)}</div><div class="cap">Template: soluções acessíveis</div>') +
  A(1510,190,f'<div class="shadow">{scaled(post("price"),540,540,320)}</div><div class="cap">Template: produto com preço</div>') +
  A(1170,600,f'<div class="shadow">{scaled(post("process"),540,540,320)}</div><div class="cap">Template: processo / carrossel</div>') +
  A(1510,600,f'<div class="shadow">{scaled(post("custom"),540,540,320)}</div><div class="cap">Template: personalizados</div>'),
  'light','26 — Redes sociais', layers=False)

# ======================================================= 27 STORIES E DESTAQUES
def story(kind):
    W,Hh=360,776
    if kind=='behind':
        return (f'<div style="width:{W}px;height:{Hh}px;background:#0A1230;color:#fff;position:relative;overflow:hidden;font-family:Manrope">'
                + A(30,120, symbol('dark',size=300))
                + A(24,46,'<div style="display:flex;gap:4px;width:312px"><div style="flex:1;height:3px;background:#fff"></div><div style="flex:1;height:3px;background:rgba(255,255,255,.3)"></div><div style="flex:1;height:3px;background:rgba(255,255,255,.3)"></div></div>')
                + A(28,540,'<div style="font:700 12px \'Exo 2\';letter-spacing:.3em;color:#3DA5FF">BASTIDORES</div><div style="font:800 34px/1.05 \'Exo 2\';margin-top:8px">Imprimindo agora…</div>'
                   '<div style="margin-top:18px;width:300px;height:12px;background:rgba(255,255,255,.12)"><div style="width:68%;height:100%;background:repeating-linear-gradient(90deg,#3DA5FF 0 8px,#1A56FF 8px 10px)"></div></div><div style="font:700 13px \'Exo 2\';letter-spacing:.1em;margin-top:8px;color:#B9C2D8">CAMADA 214 DE 315 · 68%</div>')
                + '</div>')
    if kind=='poll':
        return (f'<div style="width:{W}px;height:{Hh}px;background:#1A56FF;color:#fff;position:relative;overflow:hidden">'
                + f'<div class="abs" style="inset:0;background:url({uri(pat_layers(360,776))})"></div>'
                + A(28,100,'<div style="font:700 12px \'Exo 2\';letter-spacing:.3em">VOCÊ DECIDE</div><div style="font:800 38px/1.05 \'Exo 2\';margin-top:10px">Qual cor no<br>próximo lote?</div>')
                + A(40,260, svgwrap(robot(140,20,17,'#1a56ff'),'0 0 280 360',280,360))
                + A(28,650,'<div style="background:#fff;color:#0A1230;border-radius:14px;padding:6px;display:flex;gap:6px;width:304px;font:800 16px \'Exo 2\'"><div style="flex:1;text-align:center;padding:12px;background:#0A1230;color:#fff;border-radius:10px">AZUL</div><div style="flex:1;text-align:center;padding:12px">BRANCO</div></div>')
                + '</div>')
    if kind=='cta':
        return (f'<div style="width:{W}px;height:{Hh}px;background:#fff;position:relative;overflow:hidden">'
                + f'<div class="abs" style="inset:0;background:url({uri(pattern_iso(360,776,"#1A56FF",.12,22,"sc"))})"></div>'
                + A(60,130, icon('light',size=240))
                + A(28,450,'<div style="font:800 40px/1.02 \'Exo 2\';color:#0A1230">Tem uma ideia?<br><span style="color:#1A56FF">A gente imprime.</span></div><div style="font:500 16px/1.5 Manrope;color:#3A4363;margin-top:12px;width:290px">Conte o que você imagina e receba um orçamento sem compromisso.</div>')
                + A(28,680,'<div style="background:#0A1230;color:#fff;font:800 14px \'Exo 2\';letter-spacing:.2em;padding:16px;width:304px;text-align:center">ENVIAR MENSAGEM ↗</div>')
                + '</div>')
def phone_story(kind):
    return f'<div class="phone" style="width:330px;height:686px;padding:11px;border-radius:50px"><div class="scr" style="border-radius:40px">{scaled(story(kind),360,776,308)}</div></div>'
hls=''.join(f'<div style="text-align:center"><div style="width:132px;height:132px;border-radius:50%;background:#0A1230;display:grid;place-items:center;box-shadow:0 0 0 5px #0A1230,0 0 0 7px #3DA5FF">{icon_svg(n,"#3DA5FF",1.6,60)}</div><div style="font:600 16px Manrope;margin-top:16px">{n}</div></div>' for n in ['Produtos','Sob medida','Acessíveis','Processo','Brindes','Contato'])
page(
  A(96,140,'<div class="kicker">27 · Stories e destaques</div>') +
  A(96,210,f'<div style="display:flex;gap:40px">{phone_story("behind")}{phone_story("poll")}{phone_story("cta")}</div>') +
  A(1250,210,'<div class="h3" style="font-size:28px;width:560px">Capas de destaques</div><div class="p" style="font-size:16px;margin-top:10px;width:540px">Ícones lineares em Azul Elétrico sobre Azul Noturno, traço único e cantos arredondados. Mesma família de ícones em todos os pontos de contato.</div>') +
  A(1250,420,f'<div class="grid" style="grid-template-columns:repeat(3,160px);gap:44px 30px">{hls}</div>') +
  A(96,935,'<div class="cap" style="margin:0">Templates de stories: bastidores com barra de progresso em camadas · enquete · chamada para orçamento.</div>'),
  'dark','27 — Stories e destaques', layers=False)

# ======================================================= 28 CATÁLOGO
def cat_card(svg, name, cat, price):
    return (f'<div style="background:#fff;border:1px solid #E2E7F1"><div style="height:200px;background:#EEF2F9;display:grid;place-items:center;overflow:hidden">{svg}</div>'
            f'<div style="padding:14px 16px"><div style="font:700 10px \'Exo 2\';letter-spacing:.2em;color:#1A56FF">{cat}</div><div style="font:700 17px \'Exo 2\';margin-top:4px;color:#0A1230">{name}</div>'
            f'<div style="display:flex;justify-content:space-between;align-items:center;margin-top:10px"><span style="font:800 18px \'Exo 2\';color:#0A1230">{price}</span><span style="font:600 10px \'Exo 2\';letter-spacing:.14em;color:#8A93A8">REF. 00{len(name)%9+1}</span></div></div></div>')
spread_left = (f'<div style="width:620px;height:820px;background:#0A1230;color:#fff;position:relative;overflow:hidden">'
   + f'<div class="abs" style="inset:0;background:url({uri(pattern_voxel_field(620,820,C["night"],11))}) center/cover;opacity:.6"></div>'
   + A(50,60, wordmark(size=170)) + A(50,180,'<div style="font:700 13px \'Exo 2\';letter-spacing:.3em;color:#3DA5FF">CATÁLOGO 2027</div><div style="font:800 76px/.95 \'Exo 2\';margin-top:14px">Coleção<br>Camadas</div>')
   + A(170,380, svgwrap(robot(160,80,24,'#0A1230'),'0 0 400 460',400,460)) + '</div>')
spread_right = (f'<div style="width:620px;height:820px;background:#fff;padding:50px;position:relative">'
   '<div style="display:flex;justify-content:space-between;align-items:baseline"><div style="font:800 36px \'Exo 2\';color:#0A1230">Para a casa</div><div class="mono" style="color:#8A93A8;font-size:12px">03 / 12</div></div>'
   '<div style="height:3px;width:60px;background:#1A56FF;margin:16px 0 26px"></div>'
   '<div class="grid" style="grid-template-columns:1fr 1fr;gap:18px">'
   + cat_card(svgwrap(vase(100,190,160,44,'c1'),'0 0 200 200',200,200),'Vaso Ondas','DECORAÇÃO','R$ 00,00')
   + cat_card(svgwrap(stand(100,40,8,'#EEF2F9'),'0 0 220 200',220,200),'Suporte de celular','UTILITÁRIOS','R$ 00,00')
   + cat_card(svgwrap(gear(110,100,80,12,16,24,uid='c3'),'0 0 220 200',220,200),'Engrenagem de reposição','PEÇAS FUNCIONAIS','Sob consulta')
   + cat_card(svgwrap(grip(110,140,42,130,'c4'),'0 -40 220 260',220,200),'Adaptador de talher','ACESSÍVEIS','Sob consulta')
   + '</div></div>')
sheet = ('<div style="width:520px;background:#fff;padding:40px;position:relative">'
   '<div style="display:flex;justify-content:space-between;align-items:center">'+wordmark(C['night'],False,size=110)+'<span class="mono" style="color:#8A93A8;font-size:11px">FICHA DE PRODUTO</span></div>'
   f'<div style="height:300px;background:radial-gradient(circle at 50% 40%,#1a2f7a,#0A1230);margin:26px 0;display:grid;place-items:center">{svgwrap(robot(160,40,16,"#122061"),"0 0 300 300",280,280)}</div>'
   '<div style="font:700 12px \'Exo 2\';letter-spacing:.24em;color:#1A56FF">COLECIONÁVEIS</div><div style="font:800 34px \'Exo 2\';color:#0A1230;margin:6px 0 10px">Robô Voxel</div>'
   '<div class="p" style="font-size:14.5px">Figura articulada inspirada no símbolo da FORM. Disponível em diversas cores, com nome gravado na base.</div>'
   '<div style="display:grid;grid-template-columns:1fr 1fr;gap:0;margin-top:18px;border-top:1px solid #E2E7F1">'
   + ''.join(f'<div style="padding:10px 0;border-bottom:1px solid #E2E7F1"><div class="mono" style="font-size:10px;color:#8A93A8">{a}</div><div style="font:700 14px Manrope;color:#0A1230">{b}</div></div>' for a,b in [('Material','PLA'),('Dimensões','A definir'),('Cores','Azul · Branco · Preto'),('Prazo','A definir')])
   + '</div></div>')
page(
  A(96,140,'<div class="kicker">28 · Catálogo e apresentação de produtos</div>') +
  A(96,205, f'<div class="shadow" style="display:flex;transform:scale(.86) perspective(2400px) rotateY(8deg) rotateX(2deg);transform-origin:left top">{spread_left}<div style="width:2px;background:linear-gradient(90deg,rgba(0,0,0,.25),transparent)"></div>{spread_right}</div>') +
  A(1300,190, f'<div class="shadow">{sheet}</div>') +
  A(96,1035-60,'<div class="cap" style="margin:0">Catálogo digital (PDF/tela) e ficha individual de produto. Preços, medidas e prazos são campos a preencher — valores ilustrativos.</div>'),
  'mist','28 — Catálogo e produtos', layers=False)

# ======================================================= 29 PROPOSTA + APRESENTAÇÃO
proposal = ('<div style="width:560px;height:792px;background:#fff;position:relative;overflow:hidden;font-family:Manrope;color:#0A1230">'
   '<div style="height:210px;background:#0A1230;position:relative;overflow:hidden">'
   f'<div class="abs" style="inset:0;background:url({uri(pattern_iso(560,210,"#3DA5FF",.12,20,"pr"))})"></div>'
   + A(40,36, wordmark(size=150)) + A(40,120,'<div style="font:700 11px \'Exo 2\';letter-spacing:.3em;color:#3DA5FF">PROPOSTA COMERCIAL Nº 000/2027</div><div style="font:800 30px \'Exo 2\';color:#fff;margin-top:8px">Brindes personalizados</div>') + '</div>'
   '<div style="padding:30px 40px">'
   '<div style="display:grid;grid-template-columns:1fr 1fr;gap:16px;font-size:12px"><div><div class="mono" style="font-size:10px;color:#8A93A8">Cliente</div><b>Nome da empresa</b></div><div><div class="mono" style="font-size:10px;color:#8A93A8">Validade</div><b>15 dias</b></div></div>'
   '<div style="font:800 18px \'Exo 2\';margin:24px 0 8px">Sua ideia</div><div class="p" style="font-size:12.5px;line-height:1.6">Chaveiros com a marca do cliente, impressos em duas cores, para distribuição em evento.</div>'
   '<div style="font:800 18px \'Exo 2\';margin:22px 0 10px">Investimento</div>'
   '<div style="font-size:12px">'
   + ''.join(f'<div style="display:grid;grid-template-columns:1fr 60px 90px;padding:9px 0;border-bottom:1px solid #E2E7F1"><span>{a}</span><span>{b}</span><b style="text-align:right">{c}</b></div>' for a,b,c in [('Modelagem 3D','1','R$ 000,00'),('Chaveiro bicolor','100','R$ 000,00'),('Embalagem individual','100','R$ 000,00')])
   + '<div style="display:flex;justify-content:space-between;background:#1A56FF;color:#fff;padding:12px 14px;margin-top:12px"><b style="font-family:\'Exo 2\';letter-spacing:.14em;font-size:12px">TOTAL</b><b style="font:800 18px \'Exo 2\'">R$ 0.000,00</b></div></div>'
   '<div style="font:800 18px \'Exo 2\';margin:22px 0 10px">Etapas</div><div style="display:flex;gap:8px">'
   + ''.join(f'<div style="flex:1;border-top:3px solid {"#1A56FF" if i<2 else "#D5DCEB"};padding-top:8px;font-size:11px"><b>0{i+1}</b><br>{t}</div>' for i,t in enumerate(['Briefing','Modelo','Aprovação','Produção','Entrega']))
   + '</div></div><div style="position:absolute;bottom:0;left:0;right:0;height:8px;background:repeating-linear-gradient(90deg,#1A56FF 0 40px,#3DA5FF 40px 60px,#0A1230 60px 100px)"></div></div>')
pres = ('<div style="width:1000px;height:562px;background:#0A1230;position:relative;overflow:hidden;color:#fff">'
   f'<div class="abs" style="inset:0;background:url({uri(pattern_voxel_field(1000,562,C["night"],21))}) center/cover;opacity:.55"></div>'
   '<div class="abs" style="inset:0;background:radial-gradient(500px 400px at 75% 50%,rgba(26,86,255,.3),transparent 70%)"></div>'
   + A(600,40, symbol('dark',size=360)) + A(60,60, wordmark(size=190))
   + A(60,230,'<div style="font:700 13px \'Exo 2\';letter-spacing:.3em;color:#3DA5FF">APRESENTAÇÃO INSTITUCIONAL</div><div style="font:800 64px/.95 \'Exo 2\';margin-top:14px">Ideias<br>ganham FORM.</div>')
   + A(60,500,'<div class="mono" style="font-size:12px;color:#8A93A8">2027 · Impressão 3D sob medida</div>') + '</div>')
laptop = (f'<div style="position:relative"><div style="background:#151821;padding:18px 18px 26px;border-radius:22px 22px 0 0;box-shadow:inset 0 0 0 2px #2b2f3d">{pres}</div>'
          '<div style="width:1180px;height:26px;margin-left:-72px;background:linear-gradient(#c8ccd6,#8d93a3);border-radius:0 0 30px 30px;position:relative"><div style="position:absolute;left:50%;top:0;transform:translateX(-50%);width:160px;height:9px;background:#6f7586;border-radius:0 0 10px 10px"></div></div></div>')
page(
  A(96,140,'<div class="kicker">29 · Proposta comercial e apresentação institucional</div>') +
  A(110,200, f'<div class="shadow" style="transform:rotate(-2deg) scale(.96);transform-origin:top left">{proposal}</div>') +
  A(760,250, laptop) +
  A(760,890,'<div class="p" style="font-size:15px;max-width:1000px">Proposta em A4: cabeçalho escuro, corpo branco, total em Azul FORM e etapas como barra de camadas. Apresentação em 16:9 com a mesma linguagem da capa deste guia.</div>'),
  'dark','29 — Proposta e apresentação', layers=False)

# ======================================================= 30 PAPELARIA
card_front = (f'<div style="width:510px;height:300px;background:#0A1230;position:relative;overflow:hidden">'
   f'<div class="abs" style="inset:0;background:url({uri(pattern_iso(510,300,"#3DA5FF",.10,18,"bc"))})"></div>'
   + A(150,40, lockup_vertical('dark',size=210)) + '</div>')
card_back = ('<div style="width:510px;height:300px;background:#fff;position:relative;overflow:hidden;font-family:Manrope;color:#0A1230">'
   + A(36,40,'<div style="font:800 26px \'Exo 2\'">Nome do Fundador</div><div style="font:700 11px \'Exo 2\';letter-spacing:.24em;color:#1A56FF;margin-top:6px">FUNDADOR & MAKER</div>')
   + A(36,160,'<div style="font-size:13px;line-height:1.85">(00) 00000-0000<br>contato@seudominio.com.br<br>@form3d</div>')
   + A(360,150, icon('light',size=120))
   + '<div class="abs" style="left:0;right:0;bottom:0;height:10px;background:#1A56FF"></div></div>')
letter = ('<div style="width:470px;height:665px;background:#fff;position:relative;overflow:hidden;font-family:Manrope">'
   + A(40,40, lockup_horizontal('light',size=170)) + A(330,52,'<div style="font:600 9px/1.7 Manrope;color:#8A93A8;text-align:right">(00) 00000-0000<br>contato@seudominio.com.br<br>@form3d</div>')
   + A(40,150,'<div style="font:700 11px Manrope;color:#0A1230">Cidade, 00 de mês de 2027</div>'+''.join(f'<div style="height:5px;background:#E2E7F1;margin-top:{14 if i else 30}px;width:{[390,370,390,300,390,360,390,240,390,380,200][i]}px"></div>' for i in range(11)))
   + '<div class="abs" style="left:0;bottom:0;width:100%;height:46px;background:#0A1230"></div><div class="abs" style="left:40px;bottom:18px;font:700 9px \'Exo 2\';letter-spacing:.3em;color:#3DA5FF">IDEIAS GANHAM FORM.</div>'
   + '<div class="abs" style="right:0;bottom:46px;width:120px;height:6px;background:#1A56FF"></div></div>')
envelope = ('<div style="width:620px;height:300px;background:#fff;position:relative;overflow:hidden">'
   + A(30,28, lockup_horizontal('light',tagline=False,size=150))
   + A(330,170,'<div style="font:600 12px/1.8 Manrope;color:#0A1230">Destinatário<br>Endereço completo<br>CEP 00000-000</div>')
   + f'<div class="abs" style="left:0;top:0;bottom:0;width:14px;background:repeating-linear-gradient(0deg,#1A56FF 0 10px,#3DA5FF 10px 14px)"></div></div>')
page(
  A(96,140,'<div class="kicker">30 · Papelaria institucional</div>') +
  A(140,250, f'<div class="shadow" style="transform:rotate(-8deg)">{card_front}</div>') +
  A(300,560, f'<div class="shadow" style="transform:rotate(4deg)">{card_back}</div>') +
  A(930,220, f'<div class="shadow" style="transform:rotate(-3deg)">{letter}</div>') +
  A(1240,600, f'<div class="shadow" style="transform:rotate(6deg)">{envelope}</div>') +
  A(1480,200,'<div style="width:350px"><div class="h3" style="font-size:26px">Cartão, papel timbrado e envelope</div><div class="p" style="font-size:16px;margin-top:10px">Cartão 90 × 50 mm: frente Azul Noturno com malha isométrica, verso branco. Papel timbrado A4 com rodapé de assinatura. Dados de contato são campos a preencher.</div></div>') ,
  'mist','30 — Papelaria', layers=False)

# ======================================================= 31 EMBALAGENS
def box3d(w=480,h=340,d=340):
    front=(f'<div style="position:absolute;width:{w}px;height:{h}px;background:#0A1230;transform:translateZ({d/2}px);overflow:hidden">'
           f'<div class="abs" style="inset:0;background:url({uri(pattern_voxel_field(w,h,C["night"],4))}) center/cover;opacity:.7"></div>'
           + A(w/2-160,h/2-60, lockup_horizontal('dark',size=320)) + '</div>')
    side=(f'<div style="position:absolute;width:{d}px;height:{h}px;background:#1A56FF;transform:rotateY(90deg) translateZ({w-d/2}px);overflow:hidden">'
          f'<div class="abs" style="inset:0;background:url({uri(pat_layers(int(d),int(h)))})"></div>'
          + A(30,30,'<div style="font:800 26px/1 \'Exo 2\';color:#fff">Ideias<br>ganham<br>FORM.</div>') + A(30,h-60,'<div style="font:700 10px \'Exo 2\';letter-spacing:.24em;color:#fff">FEITO CAMADA POR CAMADA</div>') + '</div>')
    top=(f'<div style="position:absolute;top:{-d/2}px;width:{w}px;height:{d}px;background:#101a45;transform:rotateX(90deg);display:grid;place-items:center">'
         + icon('dark',size=200,bg='#101a45') + '</div>')
    return (f'<div style="width:{w}px;height:{h}px;position:relative;transform-style:preserve-3d;transform:rotateX(-24deg) rotateY(-34deg)">{front}{side}{top}</div>')
tag = ('<div style="width:200px;height:340px;background:#fff;position:relative;clip-path:polygon(30px 0,100% 0,100% 100%,0 100%,0 30px);font-family:Manrope">'
       '<div style="position:absolute;left:84px;top:22px;width:28px;height:28px;border-radius:50%;background:#EEF2F9;box-shadow:inset 0 0 0 3px #C9D3EA"></div>'
       + A(30,70, icon('light',size=140)) + A(20,220,'<div style="font:800 18px \'Exo 2\';color:#0A1230">Robô Voxel</div><div class="mono" style="font-size:9.5px;color:#8A93A8;line-height:1.8;margin-top:6px">MATERIAL · PLA<br>COR · AZUL FORM<br>LOTE · 000</div>')
       + '<div class="abs" style="left:0;right:0;bottom:0;height:10px;background:#1A56FF"></div></div>')
label = ('<div style="width:360px;height:150px;background:#fff;display:flex;font-family:Manrope;border-radius:6px;overflow:hidden">'
         f'<div style="width:120px;background:#0A1230;display:grid;place-items:center">{icon("dark",size=80)}</div>'
         '<div style="padding:16px 18px;flex:1"><div style="font:700 9px \'Exo 2\';letter-spacing:.24em;color:#1A56FF">ETIQUETA DE PRODUTO</div><div style="font:800 20px \'Exo 2\';color:#0A1230;margin:4px 0 8px">Vaso Ondas</div>'
         '<div class="mono" style="font-size:9.5px;color:#8A93A8;line-height:1.8">REF. 001 · PLA · 0,2 MM<br>FEITO POR FORM 3D</div></div></div>')
stickers = (f'<div style="width:170px;height:170px;border-radius:50%;background:#1A56FF;display:grid;place-items:center;box-shadow:0 0 0 6px #fff,0 14px 30px rgba(0,0,0,.4)">{icon("white",size=110,bg="#1A56FF")}</div>'
            f'<div style="width:190px;height:110px;border-radius:18px;background:#0A1230;display:grid;place-items:center;box-shadow:0 0 0 6px #fff,0 14px 30px rgba(0,0,0,.4);transform:rotate(-8deg)">{wordmark(size=150)}</div>'
            '<div style="width:200px;height:70px;border-radius:40px;background:#fff;display:grid;place-items:center;box-shadow:0 14px 30px rgba(0,0,0,.4);transform:rotate(6deg);font:800 16px \'Exo 2\';color:#1A56FF;letter-spacing:.06em">FEITO EM 3D ✦</div>')
bag = svgwrap('<path d="M80 40 C80 -10 200 -10 200 40" fill="none" stroke="#C9D3EA" stroke-width="10"/><path d="M30 60 H250 L240 380 H40 Z" fill="#F4F6FB"/><path d="M30 60 H250 L248 90 H32 Z" fill="#E3E8F2"/>'
              f'<g transform="translate(55 150) scale(.3)">{inner(lockup_vertical("light"))}</g>','0 -20 280 410',240,350)
page(
  A(96,140,'<div class="kicker">31 · Embalagens, etiquetas e adesivos</div>') +
  A(250,360, box3d()) +
  A(120,900,'<div class="cap" style="width:640px">Caixa de entrega: Azul Noturno + lateral Azul FORM com linhas de camada. Ícone na tampa.</div>') +
  A(960,200, f'<div style="display:flex;gap:30px;align-items:flex-start"><div class="shadow">{tag}</div><div style="display:flex;flex-direction:column;gap:30px"><div class="shadow" style="width:360px">{label}</div><div style="display:flex;gap:26px;align-items:center;flex-wrap:wrap;width:600px">{stickers}</div></div></div>') +
  A(980,600, f'<div style="display:flex;gap:40px;align-items:flex-end"><div style="filter:drop-shadow(0 30px 40px rgba(0,0,0,.45))">{bag}</div><div style="width:360px"><div class="h3" style="font-size:24px">Sistema de embalagem</div><div class="p" style="font-size:15px;margin-top:10px">Tag pendurada com ficha técnica, etiqueta adesiva para saquinhos e caixas, adesivos de brinde para acompanhar cada pedido e sacola branca com a marca vertical.</div></div></div>'),
  'dark','31 — Embalagens', layers=False)

# ======================================================= 32 ENCERRAMENTO
page(
  bg_svg(FIELD,.5)+
  '<div class="abs" style="inset:0;background:radial-gradient(800px 600px at 50% 45%,rgba(26,86,255,.30),transparent 70%)"></div>'+
  A(760,150, symbol('dark',size=400)) +
  A(0,690,'<div style="width:1920px;text-align:center;font:800 96px/1 \'Exo 2\';letter-spacing:-.01em">Ideias ganham <span style="color:#3DA5FF">FORM.</span></div>') +
  A(0,820,'<div style="width:1920px;text-align:center" class="lead"><span style="color:#B9C2D8">Este guia é vivo: evolui junto com a marca. Em caso de dúvida, consulte a equipe FORM antes de aplicar.</span></div>') +
  A(0,930,'<div style="width:1920px;text-align:center" class="mono"><span style="color:#8A93A8">FORM 3D Printing Solutions · Brand Book v1.0 · 2026</span></div>'),
  'dark', layers=True, foot=False)

html = f'<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8"><title>FORM — Brand Book</title><style>{CSS}</style></head><body>{"".join(PAGES)}</body></html>'
out = os.path.join(ROOT,'FORM_Brand_Book.html')
open(out,'w').write(html)
print(out, len(PAGES), 'páginas', len(html)//1024, 'KB')

# ---------- kit de logotipos (SVG) ----------
kit=os.path.join(ROOT,'logo-kit'); os.makedirs(kit,exist_ok=True)
def save(name, svg, bg=None):
    if bg: svg=svg.replace('>',f'><rect width="100%" height="100%" fill="{bg}"/>',1)
    open(os.path.join(kit,name+'.svg'),'w').write(svg)
for m in ('dark','light','white','black','blue'):
    save(f'form-vertical-{m}', lockup_vertical(m)); save(f'form-vertical-sem-assinatura-{m}', lockup_vertical(m,tagline=False))
    save(f'form-horizontal-{m}', lockup_horizontal(m)); save(f'form-horizontal-sem-assinatura-{m}', lockup_horizontal(m,tagline=False))
    save(f'form-simbolo-{m}', symbol(m)); save(f'form-icone-{m}', icon(m))
save('form-icone-perfil', icon('dark',tile=True))
save('form-logotipo-branco', wordmark(C['white'],False)); save('form-logotipo-noturno', wordmark(C['night'],False))
print('kit ok')
