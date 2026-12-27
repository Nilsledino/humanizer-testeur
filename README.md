# Humanizer & testeur

Un skill pour Claude, en français. Il aide à relire un devoir ou un mémoire au format Word : il mesure chaque partie dans le détecteur gratuit [ThesisDraft](https://thesisdraft.com/fr/tools/detecteur-ia/), retravaille les passages trop réguliers, contrôle que le sens n'a pas changé, puis compare et note les deux versions.

## Ce qu'il fait

1. Il découpe le document en parties de moins de 1 000 mots.
2. Il mesure chaque partie et garde les scores de départ.
3. Il reprend seulement les parties au-dessus de 20 : répétitions, ponctuation, rythme.
4. Il repasse ces parties, deux essais au plus.
5. Il compare avec l'original : idées, nuances, citations.
6. Il rend le Word et un rapport par partie.
7. Il note les deux versions sur 20, avec une raison pour chaque critère.

## Installer

1. Télécharger le dossier `humanizer-testeur` de ce dépôt.
2. Le compresser en `.zip`.
3. L'importer dans les réglages des skills de Claude.

## Utiliser

- Devoir déjà écrit : joindre le fichier Word et écrire « Humanizer & testeur sur ce document ».
- Idées en vrac : « Humanizer & testeur : j'ai des idées en vrac », puis coller ou dicter ses idées.
- Comparer seulement : joindre deux fichiers et écrire « Humanizer & testeur : compare et note ces deux versions ».

La mesure demande que Claude ait accès à un navigateur. Le texte est alors envoyé sur le site ThesisDraft.

## Limites

- Un score bas n'est pas garanti et ne prouve pas qu'un texte a été écrit sans IA. Un autre détecteur peut donner un autre résultat.
- Les observations du skill viennent de deux devoirs seulement.
- La note sur 20 est une estimation.
- L'aide d'une IA doit être déclarée quand l'établissement le demande. Ce skill ne sert pas à cacher un usage à déclarer.
- Ce projet n'est lié ni à ThesisDraft, ni à Anthropic.

## Licence

MIT, voir [LICENSE](LICENSE).
