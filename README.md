# Steco Excel(ence)

Application Windows Forms (.NET Framework 4.7.2) pour automatiser la recherche et la copie de plans à partir d’une nomenclature Excel.

## ✨ Fonctionnalités

- Chargement d’un fichier Excel (`.xlsx` / `.xls`)
- Filtrage des lignes selon plusieurs colonnes (ex. IRIS, Fabrication, Camion)
- Extraction et tri des références (préfixes)
- Recherche et copie des fichiers associés dans une bibliothèque :
  - PDF modifiés
  - DWG
  - TAG / JPG (traçages)
  - DXF (sous-traitance)
- Génération d’un dossier de résultat horodaté
- Génération d’un fichier des références restant à tracer

## 🧱 Stack technique

- C# / Windows Forms
- .NET Framework 4.7.2
- `Microsoft.Office.Interop.Excel`

## ✅ Prérequis

- Windows
- Microsoft Excel installé
- .NET Framework 4.7.2
- Bibliothèque de fichiers organisée avec les sous-dossiers suivants :
  - `PDF`
  - `DWG`
  - `TAG et JPG`
  - `DXF`

## ▶️ Utilisation

1. Lancer l’application.
2. Vérifier le chemin de bibliothèque dans **Adresse bibliothèque**.
3. Sélectionner les colonnes Excel à utiliser (colonne référence, IRIS, Fabrication, Camion).
4. Cocher les types de fichiers à récupérer (PDF, DWG, TAG/JPG, DXF).
5. Cliquer sur **Ouvrir** et choisir le fichier Excel.
6. Attendre la fin du traitement.

> Au démarrage, un splash screen rappelle de fermer Excel et de placer la feuille à traiter en première position.

## 📂 Résultats générés

Pour chaque traitement, l’application crée un dossier horodaté dans le répertoire de l’exécutable, contenant notamment :

- `Liste.txt` : références extraites/triées
- Dossiers par type de documents copiés
- `Liste des plans qui restent à tracer.txt`

## 🛠️ Build / Exécution (Visual Studio)

1. Ouvrir `Steco Excel(ence).sln`
2. Restaurer les références si nécessaire
3. Compiler en `Debug` ou `Release`
4. Exécuter le projet de démarrage

## ⚠️ Notes

- L’application utilise l’automatisation Excel (Interop) : Excel doit être disponible sur le poste.
- Le code ferme les processus Excel en cours d’exécution pendant le traitement ; à utiliser avec précaution.

## 📄 Licence

Aucune licence définie pour le moment.
