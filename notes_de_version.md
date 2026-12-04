# Version 1.4.15

- Recherche d'un ancien dossier, revue :
  - le n° de dossier se remplit tout seul depuis le chemin de l'Excel, et chaque génération est enregistrée avec ce n° (avant, rien n'était enregistré si la case était vide) ;
  - on peut chercher « 1039 », « 2026.1039 », « 2026-1039 » ou un mot de l'adresse (« Ladeuze ») ; case vide = toutes les missions ;
  - si le n° n'est pas dans l'historique, le programme va voir directement dans le dossier 2026.NNNN de la Dropbox et y retrouve les rapports déjà générés ;
  - bouton « Ajouter des dossiers existants… » : parcourt un dossier (un 2026.NNNN, une tranche ou tout « Dossiers DEF ») et ajoute toutes les missions PL trouvées ;
  - double-clic sur une ligne : ouvre le dossier des rapports.
