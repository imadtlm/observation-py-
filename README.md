# Générateur d'observations des élèves — version 1

## Fonctionnement
- Importer un classeur Excel `.xlsx`.
- Le programme parcourt les feuilles qui correspondent au modèle examiné.
- Les notes sont lues dans E, F et G, à partir de la ligne 9.
- Chaque feuille reconnue est traitée comme une classe : l'application affiche ses effectifs, sa moyenne, sa médiane, ses notes extrêmes et deux graphiques de résultats.
- La moyenne est calculée selon :
  `M = (((E + F) / 2) + (G * 2)) / 3`
- L'observation est écrite dans la colonne H.
- Les autres cellules et feuilles sont conservées autant que possible.
- Les lignes avec une note manquante, invalide ou hors de 0 à 20 sont ignorées.

## Lancer sur Windows
1. Installer Python.
2. Ouvrir un terminal dans ce dossier.
3. Installer les dépendances :
   `py -m pip install -r requirements.txt`
4. Lancer l'application :
   `py -m streamlit run app.py`

Streamlit ouvrira l'application dans le navigateur.

## Hébergement
Le code peut ensuite être placé dans un dépôt GitHub et déployé sur Streamlit Community Cloud.
Ne publiez jamais le fichier Excel réel contenant les données nominatives des élèves dans le dépôt GitHub.

## À vérifier
Cette version est adaptée au classeur fourni : ligne 8 pour les intitulés, lignes élèves à partir de 9,
notes en E/F/G et observations en H. Faites un essai sur une copie du classeur.
