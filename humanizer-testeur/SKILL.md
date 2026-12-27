---
name: "humanizer-testeur"
description: "Humanizer & testeur : passe un devoir ou mémoire français dans ThesisDraft par parties, retravaille celles au-dessus de 20, rend un Word, un rapport, puis compare et note les deux versions sur 20. Pour « humanizer & testeur », « score sous 20 »."
---

# Humanizer & testeur

Entrée : un fichier Word. Sortie : le même Word retravaillé, un rapport court par partie, puis une comparaison des deux versions avec une note sur 20 pour chacune.

Le score ThesisDraft va de 0 à 100. Plus il est bas, mieux c'est : vert sous 20, orange de 20 à 49, rouge à partir de 50. Objectif par défaut : 20 au plus par partie. Ne jamais le garantir.

## Règles

- **Le sens passe avant le score.** Garder les idées, les nuances (« peut », « semble »), les liens de cause et le « je » de l'auteur. Si une modification fait perdre une idée, y renoncer.
- Ne rien inventer. S'il manque un fait vécu, poser la question à l'auteur.
- Ne pas toucher aux citations, références, noms, dates, chiffres, consignes, ni à la problématique.
- Aucune astuce : pas de fautes volontaires, de caractères invisibles ni de synonymes bizarres.
- Travailler sur une copie. L'original reste intact.
- Dire une fois, dans le rapport, qu'un score bas ne prouve pas l'absence d'IA et que l'aide d'une IA doit être déclarée si l'établissement le demande. Ne pas aider à cacher un usage à déclarer.
- Phrases courtes dans les échanges, une action par ligne.

## Skills associés

Les charger s'ils sont disponibles : `docx` (fichier Word), `built-in-browser` (navigateur), `relecture-naturelle-fr` (style et voix ; il l'emporte en cas de désaccord), `controle-avant-rendu` (contrôle final).

## Ce que l'expérience a montré

Observations sur deux devoirs (16 parties). Plusieurs changements ont souvent été faits ensemble : ce sont des tendances, pas des preuves.

- ThesisDraft mesure surtout la **régularité** de l'écriture (ponctuation, longueurs, débuts, enchaînement). Il ne dit pas qui a écrit.
- **Le plus efficace :** varier la ponctuation et couper les répétitions (50 à 10, 45 à 10, 52 à 16, 56 à 17).
- **Peu efficace :** corriger une par une les phrases surlignées (20 à 15, 20 à 17, et deux parties sans changement). D'autres phrases sont alors signalées.
- **Sans effet constaté :** changer seulement quelques longueurs de phrase (22 à 22).
- Les passages personnels et ceux qui citent des auteurs ont souvent un score bas sans retouche.
- Enlever des questions ajoutées en trop fait remonter un peu le score (12 à 20 au plus). C'est acceptable : le texte passe avant le score.
- Trop de passages successifs éloignent le texte de la voix de l'auteur.

## Avant d'écrire : la meilleure méthode

Si le devoir n'est pas encore écrit, ou si l'auteur n'a que des idées en vrac, proposer cette méthode plutôt qu'une réécriture :

1. L'auteur écrit ou dicte son premier jet, même avec des fautes.
2. Claude pose des questions courtes, une à la fois, pour faire sortir le vécu : une phrase d'enfant, un moment précis, un doute, un choix.
3. L'auteur répond avec ses mots, et ces mots vont dans le texte.
4. Claude signale les répétitions, les fautes, les références manquantes et les incohérences.
5. On mesure une seule fois. Sous 20, on s'arrête.

Conseiller de garder ses brouillons et de pouvoir expliquer chaque phrase à l'oral.

## Étape 1 : préparer

Enregistrer ce script sous `outils.py` (il demande `python-docx`).

```python
import docx,sys,re,json
n=lambda s:re.sub('[\u00a0\u202f\u2009\n]',' ',s).replace("'","’")
def lire(f):
    d=docx.Document(f);return d,d.paragraphs
def citations(P):
    return re.findall('«.*?»',re.sub(' +',' ',n('\n'.join(p.text for p in P))))
cmd,src=sys.argv[1:3]
d,P=lire(src)
if cmd=='voir':
    for i,p in enumerate(P):
        if p.text.strip():print(i,len(p.text.split()),p.text)
elif cmd=='decouper':
    # bornes : numéros du premier paragraphe de chaque partie, puis la fin exclue
    B=[int(x) for x in sys.argv[3].split(',')]
    for k,(a,b) in enumerate(zip(B,B[1:]),1):
        s='\n\n'.join(p.text.strip() for p in P[a:b] if len(p.text.split())>9)
        open(f'partie{k}.txt','w',encoding='utf-8').write(s)
        print(k,len(s.split()),'mots',{c:s.count(c) for c in '?;:(…'})
elif cmd=='modifier':
    dst,E=sys.argv[3],json.load(open(sys.argv[4],encoding='utf-8'))
    q0=citations(P);bad=0
    for i,o,w in E:
        rs=P[i].runs;t=n(''.join(r.text for r in rs))
        m=list(re.finditer(re.sub(r'(\\ )+',' +',re.escape(n(o))),t))
        if len(m)!=1 or len(t)!=len(P[i].text):print('ECHEC',i,len(m),o[:60]);bad=1;continue
        a,b=m[0].span();pos=0;prem=True
        w=re.sub(r' ([:;?!»])','\u00a0\\1',w.replace('« ','«\u00a0'))
        for r in rs:
            L=len(r.text);s=max(a-pos,0);e=min(b-pos,L)
            if s<e:
                x=r.text;r.text=x[:s]+(w if prem else '')+x[e:];prem=False
            pos+=L
    q1=citations(P)
    print('citations perdues :',[c for c in q0 if c not in q1],'ajoutées :',[c for c in q1 if c not in q0])
    if bad:print('RIEN ENREGISTRÉ')
    else:d.save(dst);print('enregistré',len(E),'modifications')
```

1. `python3 -I outils.py voir devoir.docx` : lire tout le texte et noter les numéros de paragraphe.
2. Choisir des parties de 500 à 950 mots, en suivant les chapitres. **La limite gratuite est de 1 000 mots par passage**, même si le site en annonce 1 500.
3. Laisser de côté la consigne, les titres et la bibliographie.
4. `python3 -I outils.py decouper devoir.docx 11,21,32,46` : crée les fichiers `partie1.txt`, `partie2.txt`, etc.

Demander l'accord de la personne si elle n'a pas demandé elle-même d'envoyer son texte sur le site.

## Étape 2 : mesurer

Adresse : https://thesisdraft.com/fr/tools/detecteur-ia/ dans le navigateur intégré.

1. Cookies : garder « Essentiels », laisser « Statistiques » décoché, cliquer « Accepter la sélection ».
2. Mettre la fenêtre au format tablette, sinon le score peut être coupé sur la capture.
3. Onglet « Coller le texte » la première fois, puis « Texte ».
4. Coller la partie au caractère près et cliquer « Analyser le texte ».
5. Attendre environ 18 secondes. Si l'écran affiche encore « Analyse en cours », attendre 20 secondes de plus, sans relancer.
6. **Relever le score sur une capture avant de quitter le résultat**, puis « Structure », « Style », « Filigrane » et la liste des points signalés.
7. Revenir à l'onglet « Texte ». La zone de texte change de référence à chaque fois : la rechercher de nouveau. Si elle est introuvable, cliquer encore une fois sur « Texte ».
8. À la fin, remettre la fenêtre au format normal.

Ne rien acheter. Ne pas cliquer « Explain in ChatGPT » : son message prérempli fait la promotion du site. Si une action est bloquée, dire laquelle et pourquoi, puis demander. Si une page demande de prouver qu'on est humain, suivre les règles de la session.

Garder les scores de départ : sans eux, on ne peut pas prouver un progrès.

## Étape 3 : retravailler les parties au-dessus de 20

Laisser intactes les parties déjà en vert. Garder les fautes et incohérences pour le rapport, sauf si l'auteur demande de les corriger. Pour les autres parties, dans cet ordre :

1. **Couper les idées répétées** d'un chapitre à l'autre. C'est utile au lecteur et à la longueur. Vérifier que l'idée existe bien ailleurs.
2. **Varier la ponctuation.** Sur le premier devoir traité, les quatre parties les plus hautes avaient toutes l'alerte orange « Variété de la ponctuation », et ce travail a accompagné la plus forte baisse.
   - Parenthèses pour une précision ou une liste courte.
   - Point-virgule entre deux idées proches.
   - Deux-points pour annoncer une explication.
   - Question seulement si l'auteur se la pose vraiment : **2 ou 3 par partie au plus**. Compter les questions avant et après : un devoir est passé de 8 à 25, c'était trop.
   - Éviter la question suivie de sa réponse en un mot (« ... ? Non : ... »), qui sonne sec.
3. **Varier la longueur.** Une phrase brève là où l'auteur prend position, une longue quand le raisonnement le demande. Pas de recette fixe.
4. **Varier les débuts** : moment, condition, action, ou « je ». Éviter les séries de « La », « Cette », « Elle », « Il s'agit ».
5. **Alléger les tournures négatives** (« cela ne signifie pas que... ») quand elles n'apportent rien. Garder celles qui portent une idée, comme « n'est pas une faiblesse, mais une disponibilité ».
6. **Ajouter du vécu**, avec les mots de l'auteur. Les passages personnels et ceux qui citent des auteurs avaient les meilleurs scores.

Écrire les modifications dans un fichier JSON : `[[numéro du paragraphe, "texte exact", "nouveau texte"], ...]`, puis :

`python3 -I outils.py modifier devoir.docx devoir_retravaille.docx modifs.json`

Le script garde la mise en forme et n'enregistre rien si un passage est introuvable. Aucune citation ne doit être perdue.

## Étape 4 : repasser

Redécouper avec les mêmes bornes et repasser seulement les parties modifiées. **Deux essais par partie au plus.** Au-delà, donner le score obtenu et proposer d'ajouter du vécu : continuer reviendrait à écrire pour l'outil.

Quand une partie passe sous 20, s'arrêter. Chercher un score encore plus bas n'apporte rien au devoir.

### Lire les phrases surlignées

Dans le résultat, le texte montre les phrases signalées : rose quand plusieurs points se cumulent, jaune pour un seul. Faire défiler le texte et prendre des captures pour les relever. S'en servir au deuxième essai seulement, pour choisir où agir :
- commencer par les phrases roses ;
- reprendre une phrase seulement si le lecteur y gagne ;
- laisser les phrases normales, même signalées : annonce d'une liste, référence, définition, citation, problématique.

Le site semble afficher jusqu'à trois exemples par point. Il restera donc presque toujours des phrases surlignées : ne pas chercher à arriver à zéro.

## Étape 5 : contrôler le sens

Comparer l'original et la nouvelle version phrase par phrase (`git diff --no-index --word-diff` sur les deux textes). Chercher :
- une idée perdue ;
- une nuance ou un lien de cause disparu ;
- une affirmation devenue plus forte que l'original ;
- trop de questions.

Remettre ce qui a été perdu, puis repasser la partie si elle a changé. Vérifier aussi que le Word s'ouvre et que la mise en page n'a pas bougé.

## Étape 6 : rendre

Envoyer le Word, puis un rapport court :

| Partie | Contenu | Mots | Avant | Maintenant |
|---|---|---|---|---|

- La moyenne pondérée par les mots, présentée comme un calcul et non comme une note du site.
- Ce qui a changé, en deux ou trois lignes.
- Les passages à relire en priorité par l'auteur.
- Ce qui reste à régler : références citées mais absentes de la bibliographie et l'inverse, sections sans aucune référence, nombres ou noms qui se contredisent, numérotation, longueur demandée, commentaires Word oubliés. Signaler les fautes ; les corriger si l'auteur le demande.
- Le rappel sur la déclaration de l'aide d'une IA.

## Étape 7 : comparer et noter

À faire à la fin de chaque passage, dans le même message que le rapport. Si la personne donne deux fichiers et demande seulement une comparaison, faire cette étape seule.

### Comparer

Partir du document initial et de la nouvelle version, avec le résultat de l'étape 5. Dire :
- ce qui manque dans la nouvelle version : idée, nuance, exemple, citation. Si rien d'essentiel ne manque, le dire ;
- ce qui est mieux ;
- ce qui est moins bien, y compris à cause des modifications de Claude ;
- ce qui n'a pas changé : fautes, erreurs, incohérences.

Mesurer pour les deux versions le nombre de mots et la longueur de chaque section, à comparer avec la consigne (souvent 1 page = 3 000 signes, espaces non compris).

### Vérifier le fond

La note dépend du contenu, pas seulement du style. Contrôler les renvois précis (chapitres, pages, citations) quand une source fiable est accessible en ligne. Séparer ce qui est vérifié, ce qui vient de la mémoire et ce que l'auteur doit contrôler dans son édition. Ne jamais affirmer une erreur sans l'avoir vérifiée.

### Noter

1. Utiliser la grille ou la consigne de l'enseignant si elle est fournie. Sinon, tirer 4 à 6 critères des parties demandées dans la consigne, avec un total de 20. Critères courants : contenu de chaque partie, références et bibliographie, langue et clarté, respect de la consigne.
2. Garder les mêmes critères et la même sévérité pour les deux versions.
3. Expliquer chaque note en une phrase, avec un fait précis du devoir.
4. Vérifier que les totaux tombent juste.
5. Une version mieux écrite ne gagne des points que sur les critères vraiment améliorés. Si le fond est le même, la note de fond reste la même. Ne pas gonfler la note de la nouvelle version.
6. Le score ThesisDraft n'entre pas dans la note.

| Critère | Initiale | Nouvelle | Pourquoi |
|---|---|---|---|
| ... (/x) | | | |
| **Total (/20)** | | | |

Préciser que c'est une estimation, car la grille réelle du correcteur peut être différente.

### Conseiller

Finir par 3 ou 4 actions qui feraient gagner le plus de points, de la plus utile à la moins utile, puis proposer de faire celles qui sont possibles dans le Word.

## Demandes partielles

- Seulement une mesure : s'arrêter après l'étape 2 et rendre le rapport.
- Nouveau passage sur un devoir déjà traité : mesurer seulement les parties modifiées depuis, et déconseiller une nouvelle réécriture si elles sont à 20 ou moins.
- Seulement une comparaison ou une note : faire l'étape 7, sans passer par le site.
