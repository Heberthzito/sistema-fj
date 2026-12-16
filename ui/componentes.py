"""Peças visuais reaproveitadas: ícones de linha do menu e cartões de resumo."""
import customtkinter as ctk
from PIL import Image, ImageDraw

from ui.tema import *  # noqa: F401,F403

_ESCALA = 4  # desenha grande e reduz, para ficar suave


def _desenhar(nome, cor, tam=18):
    s = tam * _ESCALA
    img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    w = max(2, int(1.8 * _ESCALA))
    u = s / 24.0

    def p(*pts):
        return [(x * u, y * u) for x, y in pts]

    if nome == "inicio":
        d.line(p((3, 11), (12, 4), (21, 11)), fill=cor, width=w, joint="curve")
        d.line(p((5, 10), (5, 20), (19, 20), (19, 10)), fill=cor, width=w, joint="curve")
        d.line(p((10, 20), (10, 14), (14, 14), (14, 20)), fill=cor, width=w, joint="curve")
    elif nome == "sst":
        d.line(p((12, 3), (20, 6), (20, 12)), fill=cor, width=w, joint="curve")
        d.line(p((12, 3), (4, 6), (4, 12)), fill=cor, width=w, joint="curve")
        d.arc([4 * u, 4 * u, 20 * u, 21 * u], 0, 180, fill=cor, width=w)
        d.line(p((9, 12), (11, 14), (15, 10)), fill=cor, width=w, joint="curve")
    elif nome == "epi":
        d.arc([4 * u, 6 * u, 20 * u, 22 * u], 180, 360, fill=cor, width=w)
        d.line(p((2, 16), (22, 16)), fill=cor, width=w)
        d.line(p((12, 6), (12, 10)), fill=cor, width=w)
    elif nome == "dp":
        d.ellipse([9 * u, 4 * u, 15 * u, 10 * u], outline=cor, width=w)
        d.arc([6 * u, 13 * u, 18 * u, 25 * u], 180, 360, fill=cor, width=w)
        d.ellipse([16 * u, 6 * u, 20 * u, 10 * u], outline=cor, width=max(2, w - _ESCALA))
        d.ellipse([4 * u, 6 * u, 8 * u, 10 * u], outline=cor, width=max(2, w - _ESCALA))
    elif nome == "holerites":
        d.line(p((6, 3), (15, 3), (19, 7), (19, 21), (6, 21), (6, 3)), fill=cor, width=w, joint="curve")
        d.line(p((9, 12), (16, 12)), fill=cor, width=w)
        d.line(p((9, 16), (16, 16)), fill=cor, width=w)
    elif nome == "recibos":
        # recibo com borda serrilhada embaixo
        d.line(p((5, 3), (19, 3), (19, 20), (16.5, 18), (14, 20), (11.5, 18), (9, 20), (7, 18), (5, 20), (5, 3)),
               fill=cor, width=w, joint="curve")
        d.line(p((8.5, 8), (15.5, 8)), fill=cor, width=w)
        d.line(p((8.5, 12), (15.5, 12)), fill=cor, width=w)
    elif nome in ("pgr", "pgr_beta"):
        # prancheta com marcas de lista
        d.line(p((6, 4), (18, 4), (18, 21), (6, 21), (6, 4)), fill=cor, width=w, joint="curve")
        d.line(p((9.5, 2.5), (14.5, 2.5), (14.5, 5.5), (9.5, 5.5), (9.5, 2.5)), fill=cor, width=w, joint="curve")
        d.line(p((9, 11), (10.5, 12.5), (13, 9.5)), fill=cor, width=w, joint="curve")
        d.line(p((9, 16.5), (15, 16.5)), fill=cor, width=w)
    elif nome in ("pcmso", "pcmso_beta"):
        # cruz médica dentro de um círculo
        d.ellipse([3 * u, 3 * u, 21 * u, 21 * u], outline=cor, width=w)
        d.line(p((12, 7.5), (12, 16.5)), fill=cor, width=w)
        d.line(p((7.5, 12), (16.5, 12)), fill=cor, width=w)
    elif nome == "config":
        # engrenagem: anel + 8 dentes
        import math
        d.ellipse([7 * u, 7 * u, 17 * u, 17 * u], outline=cor, width=w)
        d.ellipse([10.2 * u, 10.2 * u, 13.8 * u, 13.8 * u], outline=cor, width=max(2, w - _ESCALA))
        for k in range(8):
            a = k * math.pi / 4
            d.line([(12 * u + 5 * u * math.cos(a), 12 * u + 5 * u * math.sin(a)),
                    (12 * u + 8.5 * u * math.cos(a), 12 * u + 8.5 * u * math.sin(a))], fill=cor, width=w + _ESCALA)
    return img.resize((tam, tam), Image.LANCZOS)


def icone_menu(nome, tam=18):
    """Ícone CTkImage (mesmo desenho nos dois modos; o menu é escuro sempre)."""
    claro = _desenhar(nome, (203, 213, 225, 255), tam)
    return ctk.CTkImage(light_image=claro, dark_image=claro, size=(tam, tam))


def icone_menu_ativo(nome, tam=18):
    branco = _desenhar(nome, (255, 255, 255, 255), tam)
    return ctk.CTkImage(light_image=branco, dark_image=branco, size=(tam, tam))


def icone_tema(nome, tam=18):
    """Ícone para fundo claro/escuro (telas e janelas, fora do menu lateral)."""
    return ctk.CTkImage(light_image=_desenhar(nome, (71, 85, 105, 255), tam),
                        dark_image=_desenhar(nome, (212, 212, 216, 255), tam), size=(tam, tam))


def cartao_resumo(parent, rotulo, valor="0"):
    """Cartão pequeno 'rótulo + número'. Devolve (frame, label_do_valor)."""
    card = ctk.CTkFrame(parent, fg_color=COR_CARD, border_width=1, border_color=COR_BORDA, corner_radius=12)
    ctk.CTkLabel(card, text=rotulo, font=(FONTE_PADRAO, 12), text_color=COR_TEXTO_SUAVE, anchor="w").pack(
        fill="x", padx=16, pady=(12, 0)
    )
    lbl = ctk.CTkLabel(card, text=valor, font=(FONTE_PADRAO, 24, "bold"), text_color=COR_TEXTO_PRINCIPAL, anchor="w")
    lbl.pack(fill="x", padx=16, pady=(0, 12))
    return card, lbl


def linha_cartoes(parent, rotulos):
    """Grade de cartões lado a lado. Devolve (frame, {rotulo: label})."""
    frame = ctk.CTkFrame(parent, fg_color="transparent")
    valores = {}
    for i, r in enumerate(rotulos):
        frame.grid_columnconfigure(i, weight=1, uniform="cartoes")
        card, lbl = cartao_resumo(frame, r)
        card.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 6, 0 if i == len(rotulos) - 1 else 6))
        valores[r] = lbl
    return frame, valores
