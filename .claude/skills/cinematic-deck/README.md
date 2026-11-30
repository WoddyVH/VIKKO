# Ton agent « Cinematic Deck »

Un agent Claude qui fabrique des présentations PowerPoint cinématiques, comme
celles qui deviennent virales sur TikTok : le produit se déplace, zoome et
change d'angle à chaque slide, et les titres glissent à leur nouvelle place
(transition Morph).

## Comment t'en servir

Ouvre une session Claude Code sur ce dépôt et demande simplement, par exemple :

> Fais-moi une présentation cinématique sur la Rolex Daytona, fond noir et or,
> 7 slides. Voici les photos : …

Claude suit alors les instructions de `SKILL.md` : il pose les questions qui
manquent, prépare les images (détourage), écrit les textes, construit le
`.pptx`, vérifie le rendu et te l'envoie.

Tu peux aussi l'appeler directement avec `/cinematic-deck`.

## Ce qu'il y a dans le dossier

| Fichier | Rôle |
|---|---|
| `SKILL.md` | les instructions de l'agent (le « cerveau ») |
| `scripts/build_deck.py` | construit le PowerPoint à partir d'un fichier `spec.json` |
| `scripts/prep_images.py` | découpe, agrandit et détoure les photos |
| `scripts/render_preview.py` | crée un aperçu des slides pour le contrôle qualité |
| `examples/ferrari-812/` | exemple complet (spec + images) |

## Ce que le rendu inclut automatiquement

- Le sujet détouré avec son **reflet au sol** et un **halo** de la couleur d'accent
- Un grand **mot fantôme** en fond (chiffre, année…)
- Un **effet de cinéma** (bords assombris)
- Une **barre de progression** qui s'allonge à chaque slide
- Des titres qui **s'ajustent automatiquement** pour ne jamais déborder
- Les **notes du présentateur**

## Pour le vendre

- **Une présentation sur mesure** : tu fournis le fichier fini au client.
- **Le savoir-faire** : tu configures cet agent pour l'équipe du client
  (ses couleurs, ses polices, ses produits) et tu le forme à l'utiliser.
