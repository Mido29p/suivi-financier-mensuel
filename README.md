# Suivi financier mensuel

Classeur Excel pour suivre les dépenses et les revenus mensuels, comparer les dépenses aux budgets, gérer les récurrences et importer automatiquement les opérations depuis des PDF.

## Fichiers

- `suivi_financier_mensuel.xlsx` : classeur enrichi avec les tableaux, formules et graphiques.
- `import_pdf.py` : lit les PDF à texte sélectionnable et produit `operations.csv` et `journal.csv`.
- `macro_import_pdf.bas` : module VBA qui appelle Python et importe les résultats dans Excel.
- `generer_xlsm.py` : génère le classeur `.xlsm` avec la macro sous Windows.
- `requirements.txt` : dépendances Python.

## Fonctionnalités

- Onglets **Dépenses** et **Revenus** avec 500 lignes prêtes à l’utilisation.
- Mois calculé automatiquement à partir de la date calendaire de l’opération.
- Onglet **Budget** avec les mois de 2026 et 2027 déjà renseignés.
- Onglet **Récurrences** pour générer automatiquement les dépenses répétitives.
- Onglet **Journal import** pour contrôler les fichiers traités et éviter les doublons.
- Catégories proposées par règles de libellé, puis modifiables manuellement.
- Débits importés en dépenses et crédits importés en revenus.
- Alertes de dépassement de budget à 100 %.
- Tableau de bord avec revenus, solde, synthèse mensuelle, synthèse par catégorie et graphiques.
- Liens hypertextes vers les PDF sources.

## Installation sous Windows

Prérequis : Excel pour Windows et Python 3.11 ou supérieur, avec Python ajouté au PATH.

1. Installer les dépendances :

   ```powershell
   py -m pip install -r requirements.txt
   ```

2. Fermer Excel, puis générer le classeur avec la macro :

   ```powershell
   py generer_xlsm.py
   ```

   Si Excel refuse l’accès au projet VBA, activez **Accès fiable au modèle de projet VBA** dans les options de confiance d’Excel. Vous pouvez aussi ouvrir `suivi_financier_mensuel.xlsx`, importer `macro_import_pdf.bas` avec **Alt+F11 > Fichier > Importer**, puis enregistrer le classeur au format `.xlsm`.

3. Ouvrir `suivi_financier_mensuel.xlsm` et autoriser les macros.

4. Dans l’onglet **Paramètres**, renseigner :
   - **Dossier PDF** : dossier local contenant les relevés.
   - **Script Python** : chemin complet de `import_pdf.py`.
   - **Exécutable Python** : `py` ou `python`.
   - **Mois récurrences** : mois au format `AAAA-MM` pour le bouton dédié.
   - **Dossier export** : laisser vide pour utiliser le dossier temporaire de Windows.

## Import des PDF

1. Placez les PDF dans le dossier configuré. Ils doivent contenir du texte sélectionnable ; une image scannée nécessite un OCR.
2. Dans **Tableau de bord**, cliquez sur **Importer les PDF**.
3. Python lit les PDF et produit les fichiers CSV. La macro VBA les importe ensuite dans le classeur.
4. Vérifiez les catégories proposées et modifiez-les si nécessaire dans **Dépenses** ou **Revenus**.
5. Les récurrences actives sont générées pour les mois importés, sans doublon. Le bouton **Générer les récurrences** utilise le mois configuré dans **Paramètres**.

Le **Journal import** conserve le nom des fichiers, la période, le nombre d’opérations et les totaux débits/crédits.

## Saisie manuelle

1. Saisir les opérations dans **Dépenses** ou **Revenus**.
2. Renseigner les montants des cellules jaunes dans **Budget**.
3. Renseigner les lignes **Récurrences** avec **Actif = Oui** pour les dépenses répétitives.
4. Choisir l’année analysée dans la cellule **B3** du **Tableau de bord**.

Conservez les noms des onglets, car la macro les utilise pour écrire les données. Masquez vos informations personnelles avant de partager un PDF ou une capture d’écran.
