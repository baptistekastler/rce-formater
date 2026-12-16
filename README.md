# rce-formatter
Ce dépôt contient les codes qui permettent de créer l'interface locale de mise en style de tous les documents de RCE
# Formatage automatisé RCE en local

Application web sans serveur permettant à tout membre du comité de rédaction de **RCE** de formater automatiquement un manuscrit (`.docx`, `.odt`, `.md`, `.txt`) selon la feuille de style officielle et la charte typographique de la revue.

## Confidentialité et fonctionnement
- **Aucune installation requise** : l'outil s'exécute directement dans le navigateur web via WebAssembly (Stlite).
- **Confidentialité garantie** : aucun fichier n'est envoyé sur un serveur externe ; tout le traitement s'effectue en mémoire vive sur l'ordinateur de l'utilisateur, avec anonymisation automatique des métadonnées Word (`Relecture RCE`).
