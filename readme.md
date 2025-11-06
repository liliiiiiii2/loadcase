🧩 Nom du projet :

Load Case Organizer – Outil d’analyse et de génération de rapports à partir des exports CAESAR II

🧠 Description du projet

Développement d’un logiciel de bureau intelligent permettant de convertir automatiquement les fichiers Excel générés par le logiciel CAESAR II (analyse de contraintes sur les tuyauteries industrielles) en rapports exploitables et formatés selon les besoins des ingénieurs.

L’application offre une interface graphique simple (drag & drop) :
l’utilisateur dépose le fichier Excel brut (output.xlsx), et le programme nettoie, filtre et restructure les données pour produire un résultat clair et exploitable (Résultat.xlsx).

⚙️ Fonctionnalités principales

🧹 Nettoyage automatique du fichier d’origine :

Suppression des lignes d’en-tête inutiles (informations de version, métadonnées, etc.)

Suppression du texte en bas du fichier (“Load Case Definition Key” et au-delà)

🧾 Filtrage intelligent :

Suppression des colonnes inutiles (MX, MY, MZ, FX, FZ)

Exclusion automatique des lignes dont le Type = "ANC" (ancrages)

🔄 Transformation et mise en forme des données :

Conservation des nœuds (Node) et transposition des valeurs associées

Génération d’un tableau final conforme à un modèle défini (Résultat.xlsx)

📤 Export automatique :

Génération du rapport Excel final prêt à être utilisé ou copié

🖱️ Interface graphique ergonomique (PyQt) :

Fonction de glisser-déposer du fichier d’entrée

Barre de progression et messages d’état clairs

🛠️ Stack technique

Langage : Python

Bibliothèques principales :

pandas – traitement et transformation des données Excel

openpyxl – lecture / écriture des fichiers .xlsx

PyQt5 – création de l’interface graphique

Architecture :

Séparation claire entre logique de traitement et interface utilisateur

Gestion robuste des fichiers volumineux (> 500 lignes)

🚀 Résultat

Temps de traitement réduit de plusieurs minutes à quelques secondes

Aucune manipulation manuelle d’Excel requise

Données nettoyées, homogènes et prêtes à être utilisées dans les calculs ou rapports finaux

📸 Aperçu visuel

(optionnel si tu veux l’ajouter plus tard)
Tu peux inclure une capture d’écran montrant :

l’interface PyQt (zone de drag & drop),

et un aperçu du tableau Excel généré.

💡 Compétences démontrées

Automatisation de tâches d’ingénierie

Traitement de données Excel complexes

Développement d’interfaces Python (PyQt)

Optimisation et structuration du code pour des fichiers volumineux

Capacité à comprendre un besoin métier (CAESAR II) et le traduire en solution logicielle