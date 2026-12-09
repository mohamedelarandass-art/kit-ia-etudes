# Kit IA pour les études

Ce kit sert à transformer un travail que vous avez en tête en résultat fini, quel que soit ce travail : rapport, présentation, projet, lettre, plan d'étude, analyse de données. Il contient trois skills prêts à l'emploi et une méthode de départ, `prompts/travail-general.md`. Tout fonctionne avec un compte gratuit.

## Un skill, c'est quoi ?

Un skill est un fichier texte d'instructions que l'IA lit quand elle en a besoin. Au lieu de réexpliquer votre méthode à chaque conversation, vous l'installez une fois.

| Skill | À quoi il sert |
|---|---|
| `grilling` | L'IA vous pose des questions avant de travailler, jusqu'à ce que vous soyez d'accord sur le résultat attendu. |
| `handoff` | L'IA résume la conversation pour que vous puissiez continuer dans une nouvelle, quand la limite approche. |
| `humanizer` | L'IA relit un texte pour qu'il ne « sonne » pas IA. Il est en anglais et assez long : utilisez-le à la fin, sur le texte final. |

## Télécharger le kit

Sur cette page GitHub : bouton vert **Code**, puis **Download ZIP**. Décompressez le fichier téléchargé.

## Installer dans Claude (claude.ai, compte gratuit)

1. Vérifiez que la création de fichiers est activée : **Settings > Capabilities > Create and edit files**.
2. Ouvrez **Customize > Skills**, cliquez sur **+**, puis **Create skill**, puis **Upload a skill**.
3. Choisissez un fichier du dossier `skills-md/` : `grilling.md`, `handoff.md` ou `humanizer.md`.
4. Recommencez pour les deux autres.

Les noms des menus peuvent changer selon la langue et la version de l'application.

## Utiliser avec Gemini ou une autre IA

Ouvrez le fichier du skill voulu dans le dossier `skills-md/`, copiez tout son texte et collez-le au début de votre conversation. Dans Gemini, vous pouvez aussi le coller dans les instructions d'un Gem pour le garder.

## Utiliser

1. Partez de `prompts/travail-general.md` : la méthode pour n'importe quel travail, avec les documents à réunir, le prompt de départ et les étapes.
2. Pour voir la méthode appliquée de bout en bout, lisez `prompts/presentation.md`, un exemple complet pour une présentation. Le modèle `photos-modele.docx` sert pour vos photos. Le travail se fait en deux conversations reliées par un handoff.

## Trois règles

- Le modèle (ancien rapport, ancienne présentation) sert pour la forme, jamais pour le contenu.
- Si une information manque dans vos notes, l'IA doit vous la demander, pas l'inventer.
- Vous relisez tout : c'est votre nom qui est sur le travail.

## Pour aller plus loin

- **Matt Pocock** : tous ses skills (grilling, handoff, wayfinder, et ceux pour les vrais projets de code) sur github.com/mattpocock/skills. Ils existent aussi en plugin, pour avoir toujours la dernière version. Ils marchent en gratuit, mais servent surtout aux longs travaux, donc plutôt aux comptes Pro.
- **wayfinder** (dans le même dépôt) : pour les gros travaux flous de plusieurs semaines, comme le PFE.
- **Fireship** : l'actualité tech en vidéos courtes, youtube.com/@Fireship.
- **Reddit** : les communautés r/ClaudeAI, r/ClaudeCode et r/codex, pour voir comment les autres s'en servent.
- **The Gray Cat** (YouTube) : l'IA appliquée au code (Cursor, MCP).
- **Google AI Plus, offre étudiante** : https://gemini.google/mc/students/?hl=fr

## Le support du séminaire

Le dossier [`support/`](support/) contient le support du séminaire (`seminaire-etudiants.excalidraw`). Pour le voir, allez sur excalidraw.com, puis menu > Open, et choisissez le fichier. Les noms des personnes ont été retirés ou floutés.

## Outils

- [`outils/fit-espacement/`](outils/fit-espacement/) : corrige le texte qui déborde dans un PowerPoint, en mesurant avec PowerPoint lui-même. Il faut Windows et PowerPoint. Le README du dossier explique comment l'utiliser et ce qu'il ne fait pas.

## Crédits et licences

- `grilling` et `handoff` sont adaptés des skills de Matt Pocock : github.com/mattpocock/skills (licence MIT).
- `humanizer` est le skill de Siqi Chen, non modifié : github.com/blader/humanizer (licence MIT).

Chaque dossier de skill contient le fichier `LICENSE` d'origine.
