# Série RH : cahier des charges v1

## But

Un RH de PME doit produire le même document pour plusieurs salariés (avenants, attestations, courriers). Il dépose son modèle Word et sa liste Excel, vérifie, et télécharge un document Word par salarié.

Décisions de l'utilisateur (24/12/2026) : un seul fichier HTML hors ligne pour Chrome et Edge, sans .exe ni signature ; réserves à accepter avant usage ; construit sans Codex.

Échec même si « ça marche » : un document part avec un repère non remplacé, une donnée absente non signalée, ou les données d'un autre salarié.

## Approches

- Remplacer les repères dans le fichier Word, dans le navigateur (retenu) : mise en page conservée, rien à installer.
- Produire un PDF : un navigateur ne convertit pas fidèlement un document Word. Écarté.
- Publipostage de Word : déjà disponible, mais sans un fichier nommé par salarié ni contrôle des données manquantes.

## Modèle Word

- `.docx` seulement. Repères `{Nom}` dans le corps, les tableaux, les zones de texte, les en-têtes, les pieds de page et les notes.
- Un repère découpé par Word en plusieurs morceaux est recollé ; il prend la mise en forme de son accolade ouvrante.
- Rapprochement avec les titres Excel sans tenir compte des accents, de la casse ni des apostrophes. Deux colonnes de même titre : pas de choix automatique.
- Signalés : accolade non fermée, commentaires, modifications suivies, champs de publipostage Word.

## Liste

- `.xlsx` ou `.csv`, choix de la feuille et de la ligne d'en-tête, une ligne par document. Lignes vides et lignes de total ignorées.
- Chaque repère reçoit une colonne ou un texte identique pour tous.
- Formats : texte, date longue (« 1er février 2027 »), date courte, montant (« 2 850,00 € »), nombre, pourcentage (« 80 % », lu d'après le format de la cellule Excel).
- Ligne masquée dans Excel (à la main ou par un filtre) : écartée et signalée, l'utilisateur peut la cocher.
- Donnée vide ou illisible : ligne écartée et signalée. L'utilisateur peut la garder ; l'emplacement reste alors vide.

## Résultat

- Aperçu du texte pour chaque salarié, et téléchargement d'un seul document pour essai.
- ZIP avec un `.docx` par ligne cochée. Nom réglable avec des repères, caractères interdits par Windows remplacés, doublons numérotés.

## Contraintes

Comme Masque RH : CSP `connect-src 'none'`, aucune donnée conservée dans le navigateur, réserves à chaque ouverture, guides transmis avec l'outil.

## Hors de la v1

PDF, accords automatiques, conditions dans le modèle, `.doc`, modèles juridiques validés, mise en ligne.
