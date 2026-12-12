# -*- coding: utf-8 -*-
"""Génère le logo de l'outil (barres + tendance) en PNG, SVG et ICO.

Le logo symbolise l'analyse des données : quatre barres croissantes
surmontées d'une courbe de tendance avec flèche. Il est décliné en
512/192 px (PWA), en icône Apple tactile (180 px, fond opaque) et en
.ico pour les raccourcis Windows. Les copies destinées à la PWA sont
placées dans ``static/`` (servies par Streamlit sous ``/app/static/``).

Usage : ``python generer_logo.py``
"""
from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw

RACINE = Path(__file__).resolve().parent
ASSETS = RACINE / "assets"
STATIQUE = RACINE / "static"

TAILLE = 1024
BASE = 820
BARRES = [(157, 200), (347, 300), (537, 400), (727, 500)]  # (x, hauteur)
LARGEUR_BARRE = 140
BLEU_HAUT = (47, 85, 151)    # #2F5597, couleur des graphiques du rapport
BLEU_BAS = (28, 53, 89)      # #1C3559
ORANGE = (255, 159, 28)      # #FF9F1C
BLANC = (255, 255, 255)


def _points_tendance() -> list[tuple[int, int]]:
    points = []
    for x, hauteur in BARRES:
        centre = x + LARGEUR_BARRE // 2
        haut = BASE - hauteur
        points.append((centre, haut - 90))
    return points


def _dessiner() -> Image.Image:
    """Dessine le logo en 1024×1024."""
    image = Image.new("RGB", (TAILLE, TAILLE))
    dessin = ImageDraw.Draw(image)
    # Fond dégradé vertical bleu.
    for ligne in range(TAILLE):
        ratio = ligne / TAILLE
        couleur = tuple(int(BLEU_HAUT[i] + (BLEU_BAS[i] - BLEU_HAUT[i]) * ratio)
                        for i in range(3))
        dessin.line([(0, ligne), (TAILLE, ligne)], fill=couleur)
    # Barres blanches aux angles légèrement arrondis.
    for x, hauteur in BARRES:
        haut = BASE - hauteur
        dessin.rounded_rectangle([x, haut, x + LARGEUR_BARRE, BASE + 16],
                                  radius=16, fill=BLANC)
    # Ligne de socle.
    dessin.rectangle([140, BASE + 16, 884, BASE + 32], fill=(180, 200, 225))
    # Courbe de tendance orange, points et flèche.
    points = _points_tendance()
    dessin.line(points, fill=ORANGE, width=26, joint="curve")
    (x1, y1), (x2, y2) = points[-2], points[-1]
    import math
    vx, vy = x2 - x1, y2 - y1
    norme = math.hypot(vx, vy)
    ux, uy = vx / norme, vy / norme
    px, py = -uy, ux
    pointe = (x2 + ux * 58, y2 + uy * 58)
    base_g = (x2 - ux * 4 + px * 44, y2 - uy * 4 + py * 44)
    base_d = (x2 - ux * 4 - px * 44, y2 - uy * 4 - py * 44)
    dessin.polygon([pointe, base_g, base_d], fill=ORANGE)
    for cx, cy in points:
        dessin.ellipse([cx - 30, cy - 30, cx + 30, cy + 30], fill=ORANGE,
                       outline=BLANC, width=10)
    return image


def _svg() -> str:
    points = " ".join(f"{x},{y}" for x, y in _points_tendance())
    barres = "\n".join(
        f'  <rect x="{x}" y="{BASE - h}" width="{LARGEUR_BARRE}" height="{h + 16}" '
        f'rx="16" fill="#FFFFFF"/>'
        for x, h in BARRES
    )
    import math
    (x1, y1), (x2, y2) = _points_tendance()[-2:]
    vx, vy = x2 - x1, y2 - y1
    norme = math.hypot(vx, vy)
    ux, uy = vx / norme, vy / norme
    px, py = -uy, ux
    pointe = f"{x2 + ux * 58:.0f},{y2 + uy * 58:.0f}"
    base_g = f"{x2 - ux * 4 + px * 44:.0f},{y2 - uy * 4 + py * 44:.0f}"
    base_d = f"{x2 - ux * 4 - px * 44:.0f},{y2 - uy * 4 - py * 44:.0f}"
    cercles = "\n".join(
        f'  <circle cx="{x}" cy="{y}" r="30" fill="#FF9F1C" stroke="#FFFFFF" '
        f'stroke-width="10"/>'
        for x, y in _points_tendance()
    )
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1024 1024" role="img"
     aria-label="Analyse de données : barres croissantes et courbe de tendance">
  <title>Analyseur KoboCollect</title>
  <defs>
    <linearGradient id="fond" x1="0" y1="0" x2="0" y2="1">
      <stop offset="0" stop-color="#2F5597"/>
      <stop offset="1" stop-color="#1C3559"/>
    </linearGradient>
  </defs>
  <rect width="1024" height="1024" fill="url(#fond)"/>
{barres}
  <rect x="140" y="{BASE + 16}" width="744" height="16" fill="#B4C8E1"/>
  <polygon points="{pointe} {base_g} {base_d}" fill="#FF9F1C"/>
  <polyline points="{points}" fill="none" stroke="#FF9F1C" stroke-width="26"
            stroke-linejoin="round" stroke-linecap="round"/>
{cercles}
</svg>
"""


def main() -> int:
    ASSETS.mkdir(parents=True, exist_ok=True)
    STATIQUE.mkdir(parents=True, exist_ok=True)
    logo = _dessiner()

    (ASSETS / "logo.svg").write_text(_svg(), encoding="utf-8")
    grand = logo.resize((512, 512), Image.LANCZOS)
    grand.save(ASSETS / "logo-512.png")
    grand.save(STATIQUE / "icon-512.png")
    petit = logo.resize((192, 192), Image.LANCZOS)
    petit.save(ASSETS / "logo-192.png")
    petit.save(STATIQUE / "icon-192.png")
    apple = logo.resize((180, 180), Image.LANCZOS).convert("RGB")
    apple.save(ASSETS / "apple-touch-icon.png")
    apple.save(STATIQUE / "apple-touch-icon.png")
    grand.save(ASSETS / "logo.ico",
               sizes=[(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (16, 16)])
    print(f"Logo généré dans {ASSETS} et {STATIQUE}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
