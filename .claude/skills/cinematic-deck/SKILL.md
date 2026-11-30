---
name: cinematic-deck
description: Crée des présentations PowerPoint cinématiques et professionnelles avec transitions Morph (le sujet principal — voiture, produit, objet — se déplace, zoome et change d'angle d'une slide à l'autre, les titres glissent à leur nouvelle place). À utiliser dès que l'utilisateur demande une présentation « cinématique », « animée », « style TikTok/viral », « avec Morph », une présentation produit/marque haut de gamme, ou veut retoucher une présentation de ce type.
---

# Agent « Cinematic Deck »

Tu produis des présentations `.pptx` haut de gamme dont l'effet repose sur la
transition **Morph** de PowerPoint : chaque objet récurrent porte le même nom
`!!nom` sur toutes les slides, donc PowerPoint l'anime d'une position à l'autre.
Le moteur `scripts/build_deck.py` s'occupe de toute la mécanique ; ton travail
est le **brief, le contenu, les images et le contrôle qualité**.

## 1. Le brief (ne pose que les questions dont la réponse manque)

- **Sujet** et **objectif** : vendre, présenter, pitcher, divertir ?
- **Public** : client, investisseurs, réseaux sociaux ?
- **Couleurs / marque** : une couleur d'accent + fond sombre par défaut.
- **Images du sujet** : idéalement 3 à 6 angles différents du même objet
  (3/4 avant, profil, 3/4 arrière, face, détail), haute définition (≥ 2000 px
  de large), même éclairage. Un collage d'angles convient (voir étape 3).
- **Nombre de slides** : 6 à 8 par défaut. Au-delà, l'effet s'use.

Si l'utilisateur dit « fais au mieux », choisis toi-même et annonce tes choix
en une ligne.

## 2. Le contenu : écrire comme une publicité, pas comme un rapport

- Un seul message par slide. Titres de 1 à 3 mots, en majuscules.
- Chiffres > phrases : « 800 CV », « 2,9 s », « 340 km/h ».
- Corps de texte : 3 puces maximum, 12 mots maximum chacune.
- Vérifie chaque fait (chiffres, dates). En cas de doute, retire-le plutôt
  que de l'inventer, et dis-le.
- Ajoute des **notes du présentateur** (`notes`) : ce qu'il faut dire à l'oral.

## 3. Les images

```bash
# un collage de 3 vues empilées -> assets/front.png, side.png, rear.png
python scripts/prep_images.py collage.png <dossier>/assets --rows 3 --names front,side,rear
# une seule photo
python scripts/prep_images.py photo.jpg <dossier>/assets --names hero
```

Le script détoure le sujet (rembg), agrandit les petites images et signale
celles qui seront floues en plein écran. **Regarde toujours le résultat**
(Read sur les PNG) : un détourage raté ruine tout l'effet.

Pour simuler une rotation, alterne les angles et utilise `"flip": true` pour
obtenir l'autre côté : 3/4 avant → profil → 3/4 arrière → 3/4 arrière inversé
→ profil inversé → 3/4 avant inversé. Attention : l'inversion met les textes
et plaques à l'envers ; évite-la sur une vue où une inscription est lisible.

## 4. Le fichier de spécification (spec.json)

Pars de `examples/ferrari-812/spec.json`. Chemins d'images relatifs au spec.

```json
{
  "output": "Ma présentation.pptx",
  "footer": "Marque · Produit",
  "morph_duration": 1.6,
  "theme": {"bg": "#070707", "accent": "#E10600", "text": "#F5F5F5",
            "muted": "#8C8C8C", "body": "#D2D2D2",
            "title_font": "Arial Black", "body_font": "Segoe UI",
            "reflection": true, "vignette": true, "glow": true},
  "slides": [ { "type": "cover", ... } ]
}
```

| type | champs | usage |
|---|---|---|
| `cover` | kicker, title, subtitle, image, ghost | ouverture, sujet en grand |
| `split` | kicker, title, body[], image, image_side (`right`/`left`), ghost | présentation texte + image |
| `bignumber` | kicker, number, unit, body[], image, ghost | un chiffre géant |
| `stats` | kicker, title, stats[{value,label}] (2 à 4), image, ghost | chiffres clés |
| `features` | kicker, title, items[] (≤ 4), image, image_side, ghost | caractéristiques |
| `quote` | kicker, quote, author, ghost | citation, sans image |
| `closing` | kicker, title, subtitle, image, ghost | fin |

Options sur toute slide avec image : `flip`, `rotate` (degrés, coupe le
reflet), `image_scale` (ex. 1.15), `image_offset` ([dx, dy] en pouces),
`notes`. `ghost` = grand mot transparent en fond (chiffre, année, code).

Enchaînement conseillé : `cover → split → bignumber → stats → features →
(quote) → closing`. Varie la position du sujet d'une slide à l'autre :
c'est le déplacement qui crée l'effet cinéma.

## 5. Construire et contrôler

```bash
python scripts/build_deck.py <dossier>/spec.json --out "<chemin>/Présentation.pptx"
python scripts/render_preview.py "<chemin>/Présentation.pptx" <scratchpad>/apercu.jpg
```

Ouvre l'aperçu (Read) et vérifie, slide par slide :
- aucun texte ne déborde, ne chevauche l'image ni ne se coupe ;
- le sujet est net, bien détouré, posé sur son reflet ;
- les titres tiennent sur une ligne ; sinon raccourcis-les ;
- chaque slide montre le sujet à un endroit ou une taille différente.

Corrige le spec et reconstruis : **une passe de correction**, pas plus.
L'aperçu ne joue pas les transitions et remplace les polices absentes
(Arial Black, Segoe UI) : dis-le à l'utilisateur.

## 6. Livrer

- Envoie le `.pptx` à l'utilisateur et résume en 3 lignes ce que fait chaque slide.
- Rappelle : PowerPoint 2019 / Microsoft 365 requis pour Morph ; F5 pour lancer.
- Pour une **vraie rotation 3D** : dans PowerPoint, Insertion → Modèles 3D →
  Cet appareil (fichier .glb, par exemple depuis Sketchfab, licence à vérifier),
  coller le modèle sur chaque slide, le renommer `!!hero3d` dans le volet
  Sélection et le tourner différemment sur chaque slide : Morph le fera pivoter.
- **Canva** n'importe pas de modèle 3D personnel et ne garantit pas un
  équivalent de Morph : recommander PowerPoint pour l'effet cinéma.
- Signale toute limite : image basse résolution, marque protégée (une
  présentation vendue à un client doit utiliser ses propres visuels ou des
  visuels sous licence).
