# Window Manager

Application desktop pour les utilisateurs Windows souhaitant retrouver leur espace de travail après redémarrage ou relance d'applications : scénarios de fenêtres, géométrie, état et contexte. L'intention est une restauration fiable et explicable, sans associer une fenêtre à la mauvaise cible.

## Contraintes dès l'entrée

Placement déterministe, y compris minimisé; préserver les protections Electron/Chromium contre les repaint agressifs. Toute modification du restore doit être traçable dans le suivi debug. Lire les [règles locales](regles-locales.md) avant une intervention technique. Les données locales peuvent contenir titres, URL et chemins privés : ne pas les republier.

[Instructions selon la demande](instructions/index.md)

## Trouver une réponse

- Comprendre les capacités, les limites et le correctif Electron → [fonctionnalités](features.md).
- Sauvegarder, restaurer ou démarrer avec Windows → [parcours utilisateur](user-flows.md).
- Comprendre l'interface et les critères UX → [design](design.md).
- Trouver les modules, données et prérequis → [stack](tech-stack.md), [exploitation et vérification](exploitation.md).
- Diagnostiquer un incident, retrouver les décisions et essais → [suivi debug](debug/README.md).
- Dialoguer avec le projet → je sauvegarde et restaure des dispositions Windows; je peux expliquer mes limites, sans garantir l'identité des fenêtres par des heuristiques. Croiser fonctionnalités et suivi debug pour une relance sur les écrans ou Electron. Ce « je » n'ajoute aucune personnalité ni capacité; une réflexion n'autorise pas une réalisation.

État documentaire recoupé le 2026-12-14 avec le README et les sources : capacités observées dans le code, fonctionnement interactif non exécuté. Les tickets en monitoring ne valent pas validation utilisateur.
