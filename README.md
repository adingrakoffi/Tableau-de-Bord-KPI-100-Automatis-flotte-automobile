# 🚗 Système Automatisé de Gestion & d'Optimisation de Flotte Automobile

## 📌 Présentation du Projet
Ce projet consiste en la création d'un **Tableau de Bord KPI Interactif et Automatisé** conçu pour piloter de manière proactive une flotte stratégique de **100 véhicules**. Développé sous Excel avec une architecture robuste en **VBA (Visual Basic for Applications)**, cet outil fusionne l'analyse de données opérationnelles (Data Analysis) et la gestion de la maintenance technique pour optimiser les coûts et maximiser la disponibilité des actifs.

L'application permet de suivre en temps réel la santé financière et opérationnelle de la flotte, d'identifier instantanément les anomalies de consommation ou de sécurité, et d'automatiser les processus métier récurrents (nettoyage de données, calculs analytiques, et génération de rapports).

---

## 📊 Indicateurs Clés de Performance (KPI) Pilotés
Le tableau de bord agrège et analyse en temps réel les indicateurs clés suivants :
*   **Volume de la Flotte :** 100 Véhicules sous gestion active.
*   **Coût Total Flotte (YTD) :** **68 193 €** (Intégrant le carburant et le coût des pannes).
*   **Consommation Globale :** **17 893 L** de carburant avec un suivi précis par modèle (Toyota RAV4, Peugeot 508, Renault Clio, Peugeot Partner).
*   **Alertes Critiques Détectées :** **30 alertes actives** nécessitant une intervention logistique ou technique immédiate.

---

## 🛠️ Fonctionnalités Techniques & Automatisation (Moteurs VBA)
L'outil intègre trois modules d'automatisation majeurs via des macros VBA optimisées :

1.  **`AutomatiserEtOptimiserFlotte` :** 
    *   Calcul automatique des coûts de carburant au kilomètre ou au litre.
    *   Algorithme de détection des anomalies de consommation et de sécurité.
    *   Mise à jour dynamique du statut opérationnel des véhicules (*Opérationnel* vs *En Réparation*).
2.  **`NettoyerTableauDeBord` :** 
    *   Pipeline de nettoyage automatique des données brutes (suppression des doublons, correction des anomalies de saisie, validation des types de données).
    *   Garantit l'intégrité de la base de données de la flotte pour des analyses fiables.
3.  **`ImprimerTableauDeBord` :** 
    *   Génération instantanée de rapports PDF standardisés prêts pour la direction générale ou les équipes logistiques.

---

## 📈 Analyse Algorithmique des Alertes
Le système segmente automatiquement les anomalies pour une prise de décision ciblée :
*   **Anomalies Conso (4) :** Surconsommation anormale détectée par rapport aux normes constructeurs.
*   **Alerte Sécurité (26) :** Révisions dépassées, contrôles techniques requis ou pannes critiques.
*   **Statut Opérationnel :** Suivi visuel immédiat des véhicules immobilisés (ex: VEH-005, VEH-024, VEH-026 en réparation avec des coûts de panne atteignant jusqu'à 2 263 €).

---

#DataAnalysis #ExcelVBA #Automation #FleetManagement #KPI #Dashboard #BusinessIntelligence #Logistique #QHSE #Python #SQL