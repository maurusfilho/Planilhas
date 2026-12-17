# FORM 3D Printing Solutions — Brand Book v1.0

| Arquivo | Conteúdo |
|---|---|
| `FORM_Brand_Book.pdf` | Guia de Identidade Visual completo, 33 páginas, 16:9 (1920×1080) |
| `FORM_Brand_Book.html` | Versão editável (abre em qualquer navegador; fontes embutidas) |
| `logo-kit/*.svg` | Logomarcas vetoriais (vertical, horizontal, com/sem assinatura, símbolo, ícone, logotipo) nas versões `dark`, `light`, `white`, `black`, `blue` |
| `logo-kit/png/*.png` | Mesmas versões em PNG transparente (1600 px de largura) |
| `src/` | Código-fonte gerador (Python): `logo.py` (marca), `art.py` (ilustrações), `build.py` (páginas) |
| `fonts/` | Exo 2 e Manrope (Google Fonts, licença OFL) |

## Regerar
```bash
pip install fonttools
python3 src/build.py          # gera o HTML e o logo-kit SVG
# PDF: imprimir o HTML em 1920×1080 com fundos (Chrome/Playwright)
```

Itens marcados como **Recomendação** no guia (plataforma de marca, assinatura “Ideias ganham FORM.”, @form3d, mapa de posicionamento) são propostas a validar. Preços, medidas, contatos e números de perfil são ilustrativos.
