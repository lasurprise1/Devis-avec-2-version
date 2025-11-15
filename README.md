# Système de Gestion de Devis - Bureau

## Description
Application VB.NET pour la gestion complète de devis avec suivi des statuts, génération de PDF, et gestion des bons de commande.

## Structure du Projet

### Fichiers Créés

#### Form7.vb (10,264 lignes)
**Formulaire principal de gestion des devis**

Fonctionnalités principales:
- 📋 Création et modification de devis
- 🔍 Recherche et filtrage avancés
- 📊 Statistiques en temps réel
- 📄 Génération de PDF avec iTextSharp
- 🔄 Gestion des statuts (Brouillon, Déposé, Retourné, Accepté, Commandé, Facturé)
- 💰 Calcul automatique des montants HT/TTC
- 📑 Gestion des sections et lignes de devis
- 🎯 Interface avec recherche en temps réel et compteur

Composants principaux:
- `dgvListeDevis`: DataGridView pour la liste des devis
- `dgvLignesDevis`: DataGridView pour les lignes du devis sélectionné
- Barre de recherche avec compteur en temps réel
- Boutons d'actions contextuels selon le statut

### Dépendances Identifiées

#### Classes et Modules Requis (non fournis):

1. **DbHelper** - Classe d'accès à la base de données
   - Méthode: `GetData(query, parameters)` → DataTable
   - Méthode: `ExecuteNonQuery(query, parameters)` → Integer
   - Connexion SQL Server

2. **ModuleGlobalFunctions** - Module de fonctions utilitaires
   - `ConvertirMontantEnLettres(montant)` → String
   - `FormatTelephone(telephone)` → String
   - `NettoyerTexte(texte)` → String
   - Autres fonctions globales

3. **Form4** - Bon de Commande
   - Création de bons de commande à partir de devis acceptés
   - Table BonsDeCommande:
     - BonCommandeID (INT, PK)
     - DevisID (INT, FK)
     - NumeroBon (VARCHAR)
     - NumeroBonCommande (VARCHAR)
     - DateBonCommande (DATETIME)
     - ARefacturer (VARCHAR)

4. **Form6** - Dépôt de Devis
   - Formulaire pour marquer un devis comme "Déposé"

5. **Form18** - Retour de Devis
   - Formulaire pour gérer le retour de devis
   - Permet d'indiquer Accepté/Révision/Rejeté

#### Bibliothèques NuGet:

```xml
<PackageReference Include="iTextSharp" Version="5.5.13.3" />
<PackageReference Include="System.Data.SqlClient" Version="4.8.5" />
```

### Structure de la Base de Données

#### Table: Devis
```sql
- DevisID (INT, PK)
- NumeroDevis (VARCHAR)
- ProjetID (INT, FK)
- DateCreation (DATETIME)
- DateModification (DATETIME)
- MontantHT (DECIMAL)
- MontantTTC (DECIMAL)
- TVA (DECIMAL)
- Statut (VARCHAR)
  * BROUILLON
  * DÉPOSÉ / DEPOSÉ
  * RETOURNÉ / RETOURNE
  * ACCEPTÉ / ACCEPTE
  * RÉVISION / REVISIONS
  * REJETÉ / REJETE
  * COMMANDÉ / COMMANDE
  * FACTURÉ / FACTURE
- TypeDevis (VARCHAR)
```

#### Table: LignesDevis
```sql
- LigneDevisID (INT, PK)
- DevisID (INT, FK)
- TacheID (INT, FK, NULL)
- Designation (VARCHAR)
- Unite (VARCHAR)
- Quantite (DECIMAL)
- PrixUnitaire (DECIMAL)
- MontantLigne (DECIMAL)
- SectionNom (VARCHAR)
- TypeLigne (VARCHAR)
- OrdreAffichage (INT)
- EstLibreDefinitif (BIT)
```

#### Table: BonsDeCommande
```sql
- BonCommandeID (INT, PK)
- DevisID (INT, FK)
- NumeroBon (VARCHAR)
- NumeroBonCommande (VARCHAR)
- DateBonCommande (DATETIME)
- ARefacturer (VARCHAR)
```

#### Table: Projets / AppelsProjets
```sql
- ProjetID (INT, PK)
- NomProjet (VARCHAR)
- ClientID (INT, FK)
- DateDebut (DATETIME)
- DateFin (DATETIME)
```

#### Table: TachesPredefinies
```sql
- TacheID (INT, PK)
- Designation (VARCHAR)
- Unite (VARCHAR)
- PrixUnitaire (DECIMAL)
```

#### Table: DepotDevis
```sql
- DepotID (INT, PK)
- DevisID (INT, FK)
- DateDepot (DATETIME)
- Lieu (VARCHAR)
```

#### Table: RetourDevis
```sql
- RetourID (INT, PK)
- DevisID (INT, FK)
- DateRetour (DATETIME)
- DecisionClient (VARCHAR)
- Commentaires (TEXT)
```

### Flux de Travail des Statuts

```
BROUILLON
    ↓ (btnDeposer → Form6)
DÉPOSÉ
    ↓ (btnRetour → Form18)
RETOURNÉ
    ↓ (Form18: Décision client)
    ├─→ ACCEPTÉ
    ├─→ RÉVISION
    └─→ REJETÉ

ACCEPTÉ
    ↓ (btnCommande → Form4)
COMMANDÉ
    ↓ (btnCreerFacture)
FACTURÉ
```

## Implémentation Actuelle

### ✅ Terminé
- Form7.vb complet (première et deuxième parties fusionnées)
- Structure de données identifiée
- Workflow des statuts documenté
- Dépendances listées

### 🔄 À Implémenter

1. **DbHelper.vb** - Classe d'accès aux données
2. **ModuleGlobalFunctions.vb** - Fonctions utilitaires
3. **Form4.vb** - Bon de commande
4. **Form6.vb** - Dépôt de devis
5. **Form18.vb** - Retour de devis
6. Scripts SQL pour créer les tables

## Notes Importantes

### Génération de PDF
- Utilise iTextSharp 5.5.13.3
- Template PDF avec en-tête et pied de page
- Chemin configurable pour les templates
- Export vers dossiers organisés par client/projet

### Gestion des Sections
- Les devis peuvent être divisés en sections
- Chaque section peut contenir plusieurs lignes
- Ordre d'affichage configurable
- Support des lignes libres et prédéfinies

### Recherche Avancée
- Recherche en temps réel dans tous les champs
- Filtrage par statut, client, projet
- Compteur dynamique avec montant total
- Surlignage des résultats

### Sécurité
- Protection contre l'injection SQL via paramètres
- Validation des montants
- Vérification des statuts avant actions
- Gestion des droits utilisateur (à implémenter)

## Configuration Requise

- Windows 10/11
- .NET Framework 4.7.2 ou supérieur
- SQL Server 2016 ou supérieur
- Visual Studio 2019/2022

## Installation

1. Cloner le repository
2. Restaurer les packages NuGet
3. Configurer la chaîne de connexion SQL Server
4. Exécuter les scripts SQL pour créer les tables
5. Compiler le projet

## Auteur

Projet de gestion de devis pour bureau d'études

## Version

Version Finale - Implémentation complète de Form7
