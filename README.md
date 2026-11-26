# 🎓 Gestion ENSEA : Système de gestion académique en Excel / VBA

Application de gestion d'école développée en **Excel VBA** dans le cadre de notre projet de première année à l'**ENSEA d'Abidjan** (École Nationale Supérieure de Statistique et d'Économie Appliquée).

Elle centralise toute la vie académique d'un établissement : étudiants, classes, cours, enseignants, notes, relevés de notes et tableaux de bord. Elle comprend un espace **Administrateur** et un espace **Enseignant**.

Page d'accueil

---

## ✨ Fonctionnalités

| Module | Ce qu'il permet |
|---|---|
| 🔐 **Connexion** | Authentification par identifiant et mot de passe, trois tentatives au maximum, droits différents selon le rôle |
| 👨‍🎓 **Étudiants** | Inscription, modification et suppression, recherche instantanée, filtre par classe, suivi des paiements et des absences |
| 🏫 **Classes & cours** | Création de classes (effectifs calculés automatiquement) ; cours avec dates, statut, coefficient, volume horaire et enseignant responsable |
| 👩‍🏫 **Enseignants** | Affectation des cours, contrôle du volume horaire (240 h au maximum) avec une jauge visuelle |
| 📝 **Notes** | Saisie contrôlée (note sur 20, date, doublons), calcul de la moyenne pondérée et de la mention |
| 📄 **Relevés de notes** | Relevé officiel (moyennes par matière, rang, mention, décision) exportable en **PDF**, pour un étudiant ou pour une classe entière |
| 📊 **Tableaux de bord** | Indicateurs clés, statistiques par classe, graphique des moyennes, export vers une feuille Excel |
| 🗂️ **Base de données** | Consultation des feuilles en lecture seule (feuilles protégées), réservée à l'administrateur |

## 🖼️ Aperçu

| Connexion | Menu principal |
|---|---|

| Étudiants | Classes et cours |
|---|---|

| Enseignants | Saisie des notes |
|---|---|

| Relevé de notes | Tableau de bord |
|---|---|

🎬 Une vidéo de démonstration est disponible dans le dossier.

## 🚀 Utilisation

1. Téléchargez `Gestion_ENSEA.xlsm`. Sur la page du fichier, cliquez sur *Download raw file*.
2. Si Windows a bloqué le fichier : clic droit sur le fichier, puis **Propriétés**, cochez **Débloquer** et validez.
3. Ouvrez-le dans Microsoft Excel (Windows) et cliquez sur **Activer le contenu** pour autoriser les macros.
4. L'écran de connexion s'ouvre automatiquement.

**Comptes de démonstration**

| Rôle | Identifiant | Mot de passe |
|---|---|---|
| Administrateur | `U001` | `admin123` |
| Enseignant | `U002` | `user123` |

> Les données fournies (étudiants, notes, etc.) sont fictives et servent uniquement à la démonstration.

**Configuration requise :** Microsoft Excel 2016 ou une version plus récente (Microsoft 365 recommandé) sous Windows.

**Modèle de données** (une feuille Excel par table, masquées et protégées) :

- `Étudiants` (ID, Nom, Prénom, Cycle, Niveau, Classe, Paiement, Absences)
- `Classes` (Cycle, Niveau, Classe, Effectif)
- `Cours` (ID, Intitulé, Classe, Statut, Dates, Coefficient, Volume horaire, ID Enseignant)
- `Enseignants` (ID, Nom, Type, Spécialité, Cours attribués, Volume horaire)
- `Notes` (ID Note, ID Étudiant, ID Cours, Matière, Note, Coefficient, Date)
- `Utilisateurs` (ID, Nom, Mot de passe, Rôle, ID Enseignant lié)

**Calcul de la moyenne générale :** la moyenne de chaque matière est la moyenne pondérée de ses notes ; la moyenne générale pondère ensuite les moyennes des matières par le coefficient du cours.


## 🛠️ Technologies

Excel · VBA · UserForms (MSForms) · export PDF · graphiques Excel

## 👥 Auteurs

Projet réalisé par **AMADOU · CHLOE · DASEBO · KETOTSA**, étudiants Analystes Statisticiens à l'ENSEA d'Abidjan (Côte d'Ivoire).

---

*Des nuits blanches, beaucoup de café et une équipe soudée 🙏
