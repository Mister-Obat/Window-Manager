# Suivi des incidents

Créer un ticket si un bug dépasse une session : contexte, symptômes, reproduction, attendu/observé, hypothèses, actions, décision et statut. Fermer seulement après validation utilisateur. Toute modification du restore doit rester traçable ici.

## En surveillance

- [DBG-20260324-01](DBG-20260324-01.md) : échec de lancement, cwd invalide et placement des fenêtres tardives. Décision : tolérer une erreur partielle sans abandon global.
- [DBG-20260324-02](DBG-20260324-02.md) : changement d'ordre des écrans. Décision : adaptation déterministe et resauvegarde des scénarios anciens.
- [DBG-20260324-03](DBG-20260324-03.md) : couleurs et doublons du terminal. Décision : améliorer l'affichage sans changer le format de Logger.

## Historique validé

- [DBG-20260303-01](DBG-20260303-01.md) : écran noir PowerTerminal; clôture utilisateur du 2026-03-03. Les repaint et relances brutes Electron sont des essais négatifs à ne pas réintroduire sans contrôle.

Statuts et récits repris à l'identique du suivi antérieur lors de l'audit documentaire du 2026-12-14; les actions annoncées ne constituent pas de nouvelles validations. Les fonctions correspondantes ont été repérées dans restorer.py et window_manager.pyw. Lire seulement le ticket concerné. [Contrôles et effets](../exploitation.md).
