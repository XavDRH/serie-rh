# Série RH

Un modèle Word, une liste Excel, un document Word par salarié : avenants, attestations, courriers. L'outil est gratuit et s'ouvre dans Chrome ou Edge. Vos fichiers restent sur votre PC.

## Télécharger

**[Télécharger serie-rh.zip](https://github.com/XavDRH/serie-rh/releases/latest/download/serie-rh.zip)**

1. Faites un clic droit sur le fichier téléchargé, puis « Extraire tout… ».
2. Dans le dossier obtenu, double-cliquez sur `serie-rh.html`.
3. Lisez les réserves, acceptez-les, puis cliquez sur « Essayer avec un exemple ».

Le bouton vert « Code » de GitHub donne les sources, pas l'outil prêt à l'emploi.

**[Télécharger le guide d'installation et d'utilisation (Word)](https://github.com/XavDRH/serie-rh/releases/latest/download/guide-serie-rh.docx)**. Il est aussi dans le ZIP.

![Étape Vérifier, avec des salariés fictifs : les lignes incomplètes sont écartées](public/aide/images/verifier.png)

## Réserves

- Relisez chaque document avant de le signer ou de l'envoyer.
- L'outil ne vérifie pas vos clauses et ne donne pas de conseil juridique. Les modèles fournis sont fictifs.
- L'outil est fourni en l'état et sans garantie. Les réserves complètes s'affichent à chaque ouverture et figurent dans le guide.

## Licence

Série RH est sous [licence MIT](LICENSE) : vous pouvez l'utiliser, le modifier et le rediffuser en conservant la mention de licence.

## Pour les développeurs

`npm install`, puis `npm test`, `npm run types` et `npm run build`. Le résultat est dans `dist/`. La construction (`construire.mjs`) n'utilise aucun composant natif. Les règles sont dans le [cahier des charges](CAHIER-DES-CHARGES.md), et les licences des bibliothèques embarquées dans [LICENCES-TIERS.txt](public/LICENCES-TIERS.txt).
