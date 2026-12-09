# fit-espacement : réduire le texte qui déborde d'une présentation PowerPoint

## À quoi ça sert

Les présentations générées par une IA débordent souvent : texte coupé en bas d'une zone, pied de page qui sort de la diapo, texte trop serré. L'IA ne voit pas le rendu final, donc elle ne s'en rend pas compte.

`fit_auto.py` ouvre votre fichier dans PowerPoint et laisse PowerPoint mesurer chaque zone de texte. Si un texte dépasse de sa zone ou de la diapo, l'outil réduit sa taille de police, par pas de 0,5 pt, jusqu'à ce qu'il tienne. Il ne descend jamais sous un minimum (12 pt par défaut). Si le texte ne tient pas même au minimum, il ne force rien : il vous le signale pour que vous raccourcissiez le texte.

Votre fichier d'origine n'est jamais modifié. Le résultat est une copie : `mon_deck_fit.pptx`.

## Ce qu'il faut

- **Windows.** Mac et Google Slides ne sont pas pris en charge.
- **PowerPoint installé** sur ce PC (celui d'Office). C'est lui qui fait la mesure.
- **Python 3.**
- **Le module pywin32**, qui permet à Python de piloter PowerPoint.

### Installer Python (une seule fois)

1. Allez sur https://www.python.org/downloads/ et téléchargez Python 3.
2. Lancez l'installateur. **Cochez la case « Add python.exe to PATH »** en bas de la première fenêtre, puis cliquez sur « Install Now ».

### Ouvrir un terminal dans le bon dossier

1. Mettez `fit_auto.py` et votre présentation dans le même dossier.
2. Ouvrez ce dossier dans l'Explorateur de fichiers.
3. Cliquez dans la barre d'adresse (là où le chemin du dossier est écrit), tapez `cmd`, puis appuyez sur Entrée. Une fenêtre noire s'ouvre : c'est le terminal, déjà placé dans votre dossier.

### Installer pywin32 (une seule fois)

Copiez cette ligne dans le terminal, puis appuyez sur Entrée :

```
pip install pywin32
```

## Utilisation

Remplacez `mon_deck.pptx` par le nom de votre fichier.

**1. Voir d'abord ce qui déborde, sans rien modifier :**

```
python fit_auto.py mon_deck.pptx --plan
```

**2. Corriger, ce qui écrit la copie `mon_deck_fit.pptx` :**

```
python fit_auto.py mon_deck.pptx
```

**Options :**

```
python fit_auto.py mon_deck.pptx 2,3,4
python fit_auto.py mon_deck.pptx --min 14
```

- `2,3,4` : ne traiter que les diapos 2, 3 et 4.
- `--min 14` : ne jamais descendre sous 14 pt. Par défaut, c'est 12 pt. En dessous, le texte devient difficile à lire depuis le fond d'une salle.

Exemple de rapport :

```
Diapo 2, « TextBox 3 » (•  Une idée par point, en une ligne si p...) : 18 -> 14,5 pt
Diapo 4, « TextBox 3 » (•  La réponse à la question, en une phra...) : ne tient pas même à 12 pt, à raccourcir

15 forme(s) de texte lue(s) : 1 corrigée(s), 1 à raccourcir à la main.
```

La taille indiquée est celle du texte principal de la zone. Les autres tailles de la même zone (un mot en gras plus grand, par exemple) sont réduites dans la même proportion. Le début du texte est affiché pour que vous retrouviez la zone.

Ouvrez toujours la copie dans PowerPoint et regardez chaque diapo avant de la présenter.

## Ce qu'il ne fait pas

Soyons clairs sur ses limites :

- **Il ne déplace pas les formes** et ne rééquilibre pas la mise en page. Pour ça, il y a la version avancée (plus bas).
- **Il réduit le texte, il ne le raccourcit pas.** Si une zone contient trop de mots, la seule vraie solution est d'en enlever. L'outil vous dit où.
- **Il ne voit pas un texte qui recouvre une autre forme** sans sortir de la diapo. Exemple : un paragraphe qui s'agrandit et passe par-dessus le pied de page ou une photo. Il ne vérifie que deux choses : le texte dépasse-t-il de sa zone, et dépasse-t-il de la diapo.
- **Il réduit jusqu'à ce que ça tienne, pas jusqu'à ce que ce soit beau.** Un texte corrigé peut toucher le bord de sa zone ou le bas de la diapo.
- **Il ignore les tableaux, les graphiques et les SmartArt.** Seules les zones de texte et les formes contenant du texte (même groupées) sont traitées.
- **Il ne repère pas les coupures gênantes**, comme un « % » ou un mot seul renvoyé à la ligne dans un titre.
- **Il peut être lent sur un gros deck.** Sur un PC portable ordinaire : environ 20 secondes pour 11 diapos et 128 zones de texte.
- **PowerPoint démarre en arrière-plan pendant qu'il tourne**, sans fenêtre visible. Ne travaillez pas dans PowerPoint en même temps. Si PowerPoint était déjà ouvert, l'outil le laisse ouvert. Pensez à fermer `mon_deck_fit.pptx` avant de relancer l'outil, sinon il ne peut pas écrire la copie.
- **La mesure dépend des polices installées sur votre PC.** Si la présentation utilise une police que le PC de la salle n'a pas, PowerPoint la remplace et le texte peut à nouveau déborder là-bas. Exportez un PDF de secours.
- Si une zone avait l'option « Ajuster le texte automatiquement » de PowerPoint et qu'elle a été corrigée, cette option est désactivée dans la copie. La taille écrite est alors la vraie taille, la même dans tous les logiciels.

## Version avancée : `fit.py` et `specs.py`

`fit.py` va plus loin que `fit_auto.py` :

- il **répartit l'espace vertical** de chaque diapo : il mesure chaque bloc de texte, puis place les blocs, les filets et les photos pour que l'espace libre soit partagé régulièrement, sans trou en bas ;
- il cherche **la plus grande taille de texte commune** qui tient sur la diapo, au lieu de réduire chaque zone séparément ;
- il gère les **tableaux natifs** de PowerPoint : texte réduit avec le reste, hauteur des lignes recalculée.

**Pourquoi elle n'est pas universelle.** `fit.py` ne devine pas la structure d'une diapo. Il lit `specs.py`, qui décrit à la main, diapo par diapo, quelles formes forment une colonne, un bloc, un tableau, par leur nom exact. Le `specs.py` fourni ici a été écrit pour une seule présentation. Sur la vôtre, il ne marchera pas tel quel.

**Pour l'utiliser sur votre deck :** donnez à Claude `fit.py`, ce `specs.py` comme modèle et votre présentation. Demandez-lui d'écrire le `specs.py` de votre deck. Ensuite, dans le dossier de l'outil, mettez votre présentation sous le nom `original.pptx` et une copie sous le nom `work.pptx`, puis :

```
python fit.py plan 2,3,4
python fit.py apply 2,3,4
```

`plan` affiche la taille trouvée pour chaque diapo sans rien enregistrer. `apply` modifie `work.pptx`. `original.pptx` n'est jamais modifié.

## Astuce

`fit_auto.py` est court (environ 130 lignes). Si votre besoin est un peu différent, donnez-le à Claude et décrivez ce que vous voulez. Exemples : un minimum différent pour les titres, laisser une marge au-dessus du pied de page, traiter aussi les tableaux.

## Licence

MIT, sauf indication contraire.
