
# CallPlanner PRO — URSSAF Final (Local + Mode Propriétaire)

## Démarrage
1) Installer les dépendances
   npm install

2) Lancer le serveur local
   npm start

3) Ouvrir dans le navigateur
   http://localhost:3000

- Une clé d'accès sera créée automatiquement (`access.key`).
- Une clé propriétaire sera créée automatiquement (`owner.key`) — ne pas la partager.
- Pour changer la clé d'accès, il faut **l'ancienne clé** + **la clé propriétaire**.

## Fonctions
- Multi-unités (création, collaborateurs)
- Import planning Excel/CSV (modèle dans /templates)
- Saisie besoins TEL + souhaits collaborateurs
- Calcul automatique (avec alertes manques / conflits)
- Export Excel du planning
- Sécurité locale : `access.key` pour les utilisateurs, `owner.key` pour le propriétaire
