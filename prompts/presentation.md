# Une présentation à partir d'une sortie, sur compte gratuit

Comptez une dizaine de messages en tout. La limite du compte gratuit compte les tokens : plus la conversation est longue, plus chaque message coûte cher. D'où les deux conversations ci-dessous.

## Avant de commencer : préparer les documents

- **La consigne** du professeur, ou le thème tel qu'il a été donné.
- **Vos notes** de la journée.
- **`modele.pptx`** : une présentation dont la mise en page vous plaît, réduite à 5 ou 6 diapositives (couverture, chiffres clés, texte et photos, tableau, schéma, conclusion). Supprimez les autres dans PowerPoint : chaque diapositive en trop coûte des tokens.
- **Le réglage** : Paramètres > Capacités > « Code execution and file creation » activé. Sans lui, pas de `.pptx`.
- **`photos.docx`** : un document Word avec 15 photos au plus.
  - Réduisez chaque photo : JPEG, environ 1 600 px de large, moins de 300 Ko.
  - Partez du fichier `photos-modele.docx` de ce kit.
  - Une photo par paragraphe, avec sa légende juste en dessous, au format :
    `P07 | Ligne de remplissage des godets | paysage`

L'IA ne voit pas les photos rangées dans le Word : elle lit les légendes et place chaque photo d'après sa légende. Une légende précise fait donc tout le travail.

## Conversation 1 : questions, contenu, diapositives

Joignez les quatre documents et collez ce prompt, en remplaçant ce qui est entre crochets :

```
grilling

Tu es un expert en conception de présentations orales scientifiques : goût
sûr, esthétique sobre, clarté, simplicité. Pense à tout ce qu'un expert
vérifie sans qu'on le lui dise : une idée par diapositive, un titre-phrase
qui dit le message, une hiérarchie visuelle nette, des alignements sur une
grille, des espaces blancs généreux, un contraste lisible au projecteur, des
couleurs, polices et marges cohérentes, des photos grandes et nettes plutôt
que nombreuses et petites, une légende sous chaque photo, les chiffres clés
mis en valeur, rien qui déborde, un rythme qui alterne les types de
diapositives, et un texte qui soutient l'oral au lieu de le remplacer.

Présentation orale de [durée] min, par [noms], pour [professeur], sur le thème
de la consigne jointe. Joints : la consigne, mes notes, photos.docx et
modele.pptx.

modele.pptx sert de modèle pour la mise en page, la typographie, les
espacements et la hiérarchie seulement. N'en reprends ni le contenu ni les
couleurs. Avant de construire, décris en 5 lignes la grille que tu en retiens
et propose une palette de 4 couleurs (hex) tirée du thème : une dominante,
deux d'appui, un accent.

Pose seulement les questions dont la réponse change le résultat, la plus
importante d'abord, chacune avec ta recommandation. Ne produis rien avant ma
réponse.

Règles de contenu :
- une thèse qui répond au thème ;
- chaque chiffre marqué [O] observé, [D] déclaré sur place, [B] bibliographie
  ou [C] calcul ;
- aucun chiffre inventé : marque [?] si tu doutes, et demande-moi.

Règles de forme : la palette tirée du thème. Titres en 28 pt, texte
entre 16 et 18 pt, jamais sous 12 pt, 60 mots au plus par diapositive, mêmes
marges partout.
```

Ensuite, un message par étape :

1. Répondez aux questions.
2. Demandez le contenu des diapositives dans un fichier `.md` téléchargeable, avec pour chaque diapositive le code de la photo choisie (P07…). Vérifiez les photos choisies, corrigez, puis téléchargez ce fichier.
3. Demandez la construction du `.pptx`. Corrigez deux ou trois diapositives en les nommant, pas tout le jeu. Téléchargez le fichier.
4. Écrivez `handoff`. C'est ici que la conversation devient trop lourde.

## Conversation 2 : le texte oral

Ouvrez une nouvelle conversation. Joignez le `.md` du contenu et le `.pptx`, puis collez le message donné par le handoff.

5. Demandez le texte oral, minuté par orateur, écrit dès le départ avec les règles du skill humanizer.
6. Demandez de placer ce texte dans les notes des diapositives, et la liste des questions probables du professeur.

Prévoyez 15 minutes de retouches à la main dans PowerPoint à la fin.

## Si ça bloque

| Problème | Que faire |
|---|---|
| Limite atteinte pendant la construction | Le `.md` est déjà sauvé : reprenez après cinq heures avec le handoff. |
| Texte qui déborde, mise en page laide | Faites corriger deux ou trois diapositives nommées, ou retouchez à la main. |
| Modèle mal reproduit | Décrivez en texte la palette, les polices et la disposition. |
| Photos mal placées | Envoyez un `.zip` de photos nommées `P07_godets.jpg`, ou insérez-les à la main. |
| Chiffre invérifiable | Fournissez votre source, ou laissez la marque [?]. |
