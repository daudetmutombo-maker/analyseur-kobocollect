# INVENTAIRE — XLSForm « Cartographie logistique RDC »

Source unique : `XLSForm_KoboToolbox/XLSForm_Cartographie_Logistique_RDC_KoboToolbox.xlsx`  
Version du formulaire : **2026.12.11-v5** · identifiant : `cartographie_logistique_rdc_2026`  
Généré automatiquement par `Analyseur_KoboCollect/src/inventaire_xlsform.py` — le classeur est lu, jamais modifié.

> Règle de lecture : tous les libellés, codes et modalités ci-dessous proviennent du classeur. Aucun contenu n'est saisi à la main. Si le formulaire change, relancer le script met l'inventaire à jour.

## 1. Synthèse

| Élément | Valeur |
|---|---|
| Titre du formulaire | Cartographie logistique RDC — Fiches terrain 0 à 8 (KoboToolbox) |
| Langue par défaut | Français (fr) |
| Langues des libellés | Français (fr), English (en) |
| Lignes `survey` (hors en-tête) | 338 |
| Champs et textes d'aide (hors conteneurs) | 308 |
| Groupes | 9 |
| Groupes répétés (`repeat`) | 6 |
| Blocs conditionnels (groupe ou répétition) | 14 |
| Notes / textes d'aide | 31 |
| Champs obligatoires (`required`) | 16 |
| Champs avec condition (`relevant`) | 261 |
| Champs avec contrainte | 82 |
| Champs calculés | 18 |
| Champs en filtre en cascade | 2 |
| Listes de choix / modalités | 33 / 403 |
| Champs média à téléverser (image, audio, fichier) | 2 |
| Illustrations intégrées (`image::`) | 12 référencées, 12 présentes dans `medias/` |
| Champs exclus du rapport par défaut (données personnelles) | 7 |

### Répartition par type

| Type XLSForm | Champs | Analyse prévue |
|---|---:|---|
| `select_one` | 101 | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) |
| `text` | 77 | Fréquence des réponses libres ; verbatims courts cités entre guillemets |
| `decimal` | 53 | Moyenne, médiane, min, max, écart-type, valeurs atypiques |
| `note` | 31 | Aucune : texte d'aide ou illustration, pas une question |
| `calculate` | 18 | Distribution de l'indicateur calculé |
| `integer` | 15 | Moyenne, médiane, min, max, écart-type, valeurs atypiques |
| `select_multiple` | 7 | Pourcentage de répondants et pourcentage de réponses (n = répondants) |
| `geopoint` | 3 | Répartition géographique, points hors zone |
| `image` | 2 | Taux de remplissage (photos reçues / attendues) |
| `date` | 1 | Évolution du nombre d'entretiens dans le temps |

## 2. Structure du formulaire

L'ordre est celui de la feuille `survey`. Le chemin indique l'emboîtement réel ; les champs d'un `repeat` sont répétés une fois par ligne (produit, itinéraire, zone…).

```text
En-tête (commun à toutes les fiches)
FICHE 1 — Établissement : inventaire et position GPS  [fiche1]  (26 champs)
FICHE 3 — Entrepôts, CDR, EVG, officines : stockage, pertes, coûts, livraison (répondant : pharmacien gérant ; financier pour la partie B)  [fiche3]  (44 champs)
↻ Pertes par cause  [fiche3 → f3_pertes_rep]  (4 champs)
↻ Produit traceur — stock  [fiche3 → f3_produits_rep]  (4 champs)
FICHE 4 — ESS : approvisionnement, ruptures, stockage, coûts supportés (infirmier titulaire / responsable pharmacie)  [fiche4]  (36 champs)
↻ Produit traceur — disponibilité ESS  [fiche4 → f4_produits_rep]  (4 champs)
FICHE 2 — DPS : circuit de distribution, contraintes et pistes  [fiche2]  (32 champs)
↻ ZS — établissement source  [fiche2 → f2_mapping_rep]  (4 champs)
FICHE 5 — Transporteur : itinéraires, charges et coûts  [fiche5]  (37 champs)
↻ Itinéraire  [fiche5 → f5_itin_rep]  (5 champs)
FICHE 6 — Tronçon : distance, temps, état + catégorisation BCZ→ESS de l'Excel DESIGN (remplie par l'enquêteur, une soumission par tronçon)  [fiche6]  (36 champs)
FICHE 7 — Coût d'acquisition (UNFPA RDC, ANAMED, transitaire) — ne pas répéter entreposage/distribution (Fiches 3-5)  [fiche7]  (5 champs)
↻ Ligne de commande / produit  [fiche7 → f7_lignes_rep]  (20 champs)
FICHE 8 — Guide d'entretien semi-directif (catégorie cochée = seules ses questions spécifiques s'affichent)  [fiche8]  (25 champs)
Fin de la soumission — résultat de la visite  [cloture]  (6 champs)
```

| Groupe / répétition | Chemin technique | Type | Champs |
|---|---|---|---:|
| En-tête (commun à toutes les fiches) | `En-tête (commun à toutes les fiches)` | section | 20 |
| FICHE 1 — Établissement : inventaire et position GPS | `fiche1` | group | 26 |
| FICHE 3 — Entrepôts, CDR, EVG, officines : stockage, pertes, coûts, livraison (répondant : pharmacien gérant ; financier pour la partie B) | `fiche3` | group | 44 |
| Pertes par cause | `fiche3 → f3_pertes_rep` | repeat | 4 |
| Produit traceur — stock | `fiche3 → f3_produits_rep` | repeat | 4 |
| FICHE 4 — ESS : approvisionnement, ruptures, stockage, coûts supportés (infirmier titulaire / responsable pharmacie) | `fiche4` | group | 36 |
| Produit traceur — disponibilité ESS | `fiche4 → f4_produits_rep` | repeat | 4 |
| FICHE 2 — DPS : circuit de distribution, contraintes et pistes | `fiche2` | group | 32 |
| ZS — établissement source | `fiche2 → f2_mapping_rep` | repeat | 4 |
| FICHE 5 — Transporteur : itinéraires, charges et coûts | `fiche5` | group | 37 |
| Itinéraire | `fiche5 → f5_itin_rep` | repeat | 5 |
| FICHE 6 — Tronçon : distance, temps, état + catégorisation BCZ→ESS de l'Excel DESIGN (remplie par l'enquêteur, une soumission par tronçon) | `fiche6` | group | 36 |
| FICHE 7 — Coût d'acquisition (UNFPA RDC, ANAMED, transitaire) — ne pas répéter entreposage/distribution (Fiches 3-5) | `fiche7` | group | 5 |
| Ligne de commande / produit | `fiche7 → f7_lignes_rep` | repeat | 20 |
| FICHE 8 — Guide d'entretien semi-directif (catégorie cochée = seules ses questions spécifiques s'affichent) | `fiche8` | group | 25 |
| Fin de la soumission — résultat de la visite | `cloture` | group | 6 |

> Ordre de la feuille `survey` : 1 → 3 → 4 → 2 → 5 → 6 → 7 → 8. L'inventaire le reproduit tel quel.

## 3. Champs, analyses et visualisations proposées

Règles appliquées, par type : `select_one` → effectifs et % (anneau si ≤ 5 modalités) ; `select_multiple` → % de répondants et % de réponses ; numérique → moyenne, médiane, min, max, écart-type ; date → évolution de la collecte ; `geopoint` → carte ; `text` → fréquences, verbatims ou contrôle de remplissage selon la nature du champ ; `calculate` → indicateur ; média → taux de remplissage. Les pourcentages sont toujours calculés sur les répondants réellement concernés par le `relevant`.

### En-tête commun

Chemin : `En-tête (commun à toutes les fiches)`

| Champ | Libellé (français) | Type | Liste de choix | Obligatoire | Analyse proposée | Visualisation |
|---|---|---|---|---|---|---|
| `logo_anamed` | — | `note` | — | non | Texte d'aide illustré : `logo-anamed.png` | — |
| `logo_ministere_sante` | — | `note` | — | non | Texte d'aide illustré : `logo-ministere-sante.png` | — |
| `intro` | Étude de cartographie logistique et d'analyse coût-efficacité du réseau logistique — RDC. KoboToolbox / KoboCollect. Règles : période de référence = 12 derniers mois (coûts et pertes), 3 derniers mois (ruptures). Valeur inconnue (NSP) ou refus (RF) : laisser le champ vide — ne jamais mettre 0 pour un inconnu. Montants en USD (ou CDF avec taux noté) ; pour chaque montant : P = pièce vue, E = estimation. Aucune donnée de patient. | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `type_visite` | Quelle fiche terrain allez-vous remplir ? | `select_one` | `type_visite` | oui | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `date_visite` | Date de la visite / de l'entretien | `date` | — | oui | Évolution du nombre d'entretiens dans le temps | Courbe |
| `enqueteur_nom` | Nom de l'enquêteur | `text` | — | oui | Exclu du rapport par défaut (donnée personnelle) : contrôle de remplissage seulement | Tableau |
| `enqueteur_code` | Code de l'enquêteur (si attribué) | `text` | — | non | Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses | Tableau |
| `dps` | DPS (ou niveau national) | `select_one` | `dps` | oui | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `carte_nationale` | Carte nationale — les 9 provinces cibles de la collecte (DPS). ★ = chef-lieu DPS. CDR/EVG/ESS : positions relevées au GPS (Fiche 1) pendant la collecte. | `note` | — | non | Texte d'aide illustré : `carte_nationale.png` | — |
| `carte_hk` | Carte — Haut-Katanga (DPS) : chef-lieu DPS Lubumbashi (-11,664 ; 27,483). Zones de santé de référence (Excel DESIGN) : 27. CDR/EVG/ESS : positions relevées au GPS (Fiche 1) pendant la collecte. | `note` | — | non | Texte d'aide illustré : `carte_hk.png` | — |
| `carte_mn` | Carte — Maniema (DPS) : chef-lieu DPS Kindu (-2,949 ; 25,918). Zones de santé de référence (Excel DESIGN) : 18. CDR/EVG/ESS : positions relevées au GPS (Fiche 1) pendant la collecte. | `note` | — | non | Texte d'aide illustré : `carte_mn.png` | — |
| `carte_kr` | Carte — Kasaï Central (DPS) : chef-lieu DPS Kananga (-5,895 ; 22,409). Zones de santé de référence (Excel DESIGN) : 26. CDR/EVG/ESS : positions relevées au GPS (Fiche 1) pendant la collecte. | `note` | — | non | Texte d'aide illustré : `carte_kr.png` | — |
| `carte_ke` | Carte — Kasaï Oriental (DPS) : chef-lieu DPS Mbuji-Mayi (-6,126 ; 23,600). Zones de santé de référence (Excel DESIGN) : 19. CDR/EVG/ESS : positions relevées au GPS (Fiche 1) pendant la collecte. | `note` | — | non | Texte d'aide illustré : `carte_ke.png` | — |
| `carte_it` | Carte — Ituri (DPS) : chef-lieu DPS Bunia (1,562 ; 30,248). Zones de santé de référence (Excel DESIGN) : 36. CDR/EVG/ESS : positions relevées au GPS (Fiche 1) pendant la collecte. | `note` | — | non | Texte d'aide illustré : `carte_it.png` | — |
| `carte_kc` | Carte — Kongo Central (DPS) : chef-lieu DPS Matadi (-5,826 ; 13,461). Zones de santé de référence (Excel DESIGN) : 31. CDR/EVG/ESS : positions relevées au GPS (Fiche 1) pendant la collecte. | `note` | — | non | Texte d'aide illustré : `carte_kc.png` | — |
| `carte_tp` | Carte — Tshopo (DPS) : chef-lieu DPS Kisangani (0,518 ; 25,206). Zones de santé de référence (Excel DESIGN) : 23. CDR/EVG/ESS : positions relevées au GPS (Fiche 1) pendant la collecte. | `note` | — | non | Texte d'aide illustré : `carte_tp.png` | — |
| `carte_kn` | Carte — Kinshasa (DPS) : chef-lieu DPS Kinshasa (-4,320 ; 15,342). Zones de santé de référence (Excel DESIGN) : 35. CDR/EVG/ESS : positions relevées au GPS (Fiche 1) pendant la collecte. | `note` | — | non | Texte d'aide illustré : `carte_kn.png` | — |
| `carte_kl` | Carte — Kwilu (DPS) : chef-lieu DPS Bandundu (-3,320 ; 17,377). Zones de santé de référence (Excel DESIGN) : 24. CDR/EVG/ESS : positions relevées au GPS (Fiche 1) pendant la collecte. | `note` | — | non | Texte d'aide illustré : `carte_kl.png` | — |
| `zone_sante` | Zone de santé | `select_one` | `zone_sante` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `zone_sante_autre` | Zone de santé — préciser si absente de la liste | `text` | — | non | Fréquence des réponses libres ; regroupement des réponses proches | Tableau |

### FICHE 1 — Établissement : inventaire et position GPS

Chemin : `fiche1`

| Champ | Libellé (français) | Type | Liste de choix | Obligatoire | Analyse proposée | Visualisation |
|---|---|---|---|---|---|---|
| `f1_consentement_texte` | « Je m'appelle ___. Je travaille pour l'étude sur la logistique des produits de santé de la reproduction, menée avec le Ministère de la Santé et l'UNFPA. Je voudrais vous poser des questions sur l'approvisionnement, le stockage et la distribution, pendant environ 15 à 60 minutes selon le type d'établissement. Votre participation est volontaire ; vous pouvez refuser une question ou arrêter à tout moment. Vos réponses sont confidentielles et votre nom ne sera pas cité. » | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `f1_consentement` | Le répondant accepte de participer | `select_one` | `oui_non` | oui | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f1_type_etab` | 1. Type d'établissement | `select_one` | `type_etab` | oui | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f1_statut` | 2. Statut | `select_one` | `statut_etab` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f1_activite_12mois` | 3. En activité depuis au moins 12 mois et a géré/reçu au moins un produit traceur sur la période ? (si Non : noter la raison puis arrêter) | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f1_raison_non_activite` | Raison si Non (question 3) | `text` | — | non | Fréquence des réponses ; verbatims courts cités | Tableau ; barres |
| `f1_gps` | 4. Coordonnées GPS — relevées à l'extérieur, devant l'entrée (précision visée : 10 m ou mieux) | `geopoint` | — | non | Répartition géographique, points hors zone | Carte (fond non requis hors ligne) |
| `f1_source_type` | 5a. Type de l'établissement qui vous approvisionne | `select_one` | `type_etab_troncon` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f1_source_nom` | 5b. Nom de l'établissement qui vous approvisionne | `text` | — | non | Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses | Tableau |
| `f1_source_lieu` | 5c. Lieu de l'établissement source | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f1_mode_arrivee` | 6. Mode habituel d'arrivée des produits | `select_one` | `mode_arrivee` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f1_nom_etab` | Nom de l'établissement | `text` | — | oui | Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses | Tableau |
| `f1_code_etab` | Code de l'établissement | `text` | — | non | Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses | Tableau |
| `f1_nom_repondant` | Nom du répondant (confidentiel — ne pas citer dans les rapports) | `text` | — | non | Exclu du rapport par défaut (donnée personnelle) : contrôle de remplissage seulement | Tableau |
| `f1_fonction_repondant` | Fonction du répondant | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f1_produits_geres` | 7. Produits traceurs gérés (plusieurs réponses) | `select_multiple` | `produits_traceurs` | non | Pourcentage de répondants et pourcentage de réponses (n = répondants) | Barres horizontales |
| `f1_nb_approvisionnes` | 8. Nombre d'établissements ou d'ESS approvisionnés (sauf ESS) | `integer` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f1_surface_m2` | 9a. Surface de stockage (m²) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f1_volume_m3` | 9b. Volume utile de stockage (m³) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f1_part_espace_sante_repro_pct` | 10. Part de l'espace occupée par les produits de santé de la reproduction (%) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f1_chaine_froid` | 11. Chaîne du froid | `select_one` | `chaine_froid` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f1_source_energie` | 12. Source d'énergie principale | `select_one` | `source_energie` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f1_nb_personnel_stockage` | 13. Nombre de personnes au stockage et à la distribution | `integer` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f1_photo_accord_info` | 14a. Photo de la façade / du lieu de stockage : accord du répondant ? | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f1_photo` | 14b. Photo de la façade et du lieu de stockage | `image` | — | non | Taux de remplissage (photos reçues / attendues) | Tableau |
| `f1_photo_numero` | 14c. N° de la photo | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |

### FICHE 3 — Entrepôts, CDR, EVG, officines : stockage, pertes, coûts, livraison (répondant : pharmacien gérant ; financier pour la partie B)

Chemin : `fiche3`

| Champ | Libellé (français) | Type | Liste de choix | Obligatoire | Analyse proposée | Visualisation |
|---|---|---|---|---|---|---|
| `f3_valeur_stock_moyen_usd` | 2. Valeur moyenne du stock des produits traceurs sur 12 mois (USD) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f3_valeur_stock_pe` | Valeur du stock : pièce vue ou estimation ? | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_taux_occupation_pct` | 3. Taux d'occupation de l'espace de stockage (%) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f3_pertes_titre` | 4. Valeur des produits perdus sur 12 mois, par cause (ajouter une ligne par cause) | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `f3_produits_titre` | 5. Stock, espace occupé et ruptures par produit traceur (une ligne par produit géré) | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `f3_obs_titre` | 6. Grille d'observation du stockage (remplie par l'enquêteur — Oui/Non) | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `f3_obs_rayonnage_palettes` | Produits sur rayonnage ou palettes, hors du sol | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_obs_temperature_thermometre` | Température adaptée et thermomètre lisible | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_obs_absence_humidite` | Absence d'humidité | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_obs_absence_nuisibles` | Absence de nuisibles | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_obs_local_ferme_cle` | Local fermé à clé et protégé | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_obs_extincteur` | Extincteur présent | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_obs_fiches_stock_jour` | Fiches de stock à jour | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_obs_tri_peremption` | Produits rangés par date de péremption | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_score_note` | Score conformité : nombre de « Oui » sur 8 (vérifié par l'enquêteur) | `text` | — | non | Distribution des scores observés ; contrôle que la valeur est bien un entier et correspond à la grille | Barres des scores |
| `f3_couts_titre` | B. Coûts d'entreposage sur 12 mois (USD/an) | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `f3_cout_loyer` | Loyer ou valeur locative (USD/an) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f3_cout_loyer_pe` | Loyer ou valeur locative (USD/an) : pièce vue ou estimation ? | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_cout_energie` | Énergie (électricité, carburant du groupe) (USD/an) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f3_cout_energie_pe` | Énergie (électricité, carburant du groupe) (USD/an) : pièce vue ou estimation ? | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_cout_salaires` | Salaires et primes du personnel de stockage (USD/an) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f3_cout_salaires_pe` | Salaires et primes du personnel de stockage (USD/an) : pièce vue ou estimation ? | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_cout_manutention` | Manutention et entretien (USD/an) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f3_cout_manutention_pe` | Manutention et entretien (USD/an) : pièce vue ou estimation ? | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_cout_securite_assurance` | Sécurité et assurance (USD/an) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f3_cout_securite_assurance_pe` | Sécurité et assurance (USD/an) : pièce vue ou estimation ? | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_nb_livres` | 8. Nombre d'établissements ou d'ESS livrés | `integer` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f3_frequence_livraison` | 9. Fréquence habituelle des livraisons | `select_one` | `frequence` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_delai_moyen_jours` | 10. Délai moyen entre la commande du client et la livraison (jours) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f3_qui_transporte` | 11. Qui transporte ? | `select_one` | `qui_transporte` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_tournee_titre` | 12. Une tournée de livraison représentative | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `f3_tournee_cout_usd` | Coût de la tournée (USD) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f3_tournee_cout_usd_pe` | Coût de la tournée (USD) : pièce vue ou estimation ? | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_tournee_poids_moyen_kg` | Poids moyen livré (kg) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f3_tournee_distance_km` | Distance parcourue (km) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f3_poids_total_distribue_tonnes` | Poids total distribué sur 12 mois (tonnes) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f3_difficulte_rang1` | 13. Principales difficultés pour livrer (classer top 3) — rang 1 (le plus important) | `select_one` | `facteurs_retard` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_difficulte_rang2` | 13. Principales difficultés pour livrer (classer top 3) — rang 2 | `select_one` | `facteurs_retard` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_difficulte_rang3` | 13. Principales difficultés pour livrer (classer top 3) — rang 3 | `select_one` | `facteurs_retard` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_difficulte_autre` | 13. Principales difficultés pour livrer (classer top 3) — préciser « Autre » | `text` | — | non | Fréquence des réponses libres ; regroupement des réponses proches | Tableau |
| `f3_piste_rang1` | 14. Pistes d'amélioration les plus utiles (classer top 3) — rang 1 (le plus important) | `select_one` | `pistes_amelioration` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_piste_rang2` | 14. Pistes d'amélioration les plus utiles (classer top 3) — rang 2 | `select_one` | `pistes_amelioration` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_piste_rang3` | 14. Pistes d'amélioration les plus utiles (classer top 3) — rang 3 | `select_one` | `pistes_amelioration` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_piste_autre` | 14. Pistes d'amélioration les plus utiles (classer top 3) — préciser « Autre » | `text` | — | non | Fréquence des réponses libres ; regroupement des réponses proches | Tableau |

### Pertes par cause · répétition

Chemin : `fiche3 → f3_pertes_rep`

| Champ | Libellé (français) | Type | Liste de choix | Obligatoire | Analyse proposée | Visualisation |
|---|---|---|---|---|---|---|
| `f3_perte_cause` | Cause de la perte | `select_one` | `causes_pertes` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_perte_autre` | Préciser la cause (si Autre) | `text` | — | non | Fréquence des réponses libres ; regroupement des réponses proches | Tableau |
| `f3_perte_valeur_usd` | Valeur (USD) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f3_perte_pe` | Pièce vue ou estimation ? | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |

### Produit traceur — stock · répétition

Chemin : `fiche3 → f3_produits_rep`

| Champ | Libellé (français) | Type | Liste de choix | Obligatoire | Analyse proposée | Visualisation |
|---|---|---|---|---|---|---|
| `f3_prod_produit` | Produit traceur | `select_one` | `produits_traceurs` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f3_prod_valeur_stock_usd` | Valeur moyenne du stock sur 12 mois (USD) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f3_prod_part_espace_pct` | Part de l'espace occupée (%) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f3_prod_jours_rupture_3mois` | Jours de rupture sur les 3 derniers mois | `integer` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |

### FICHE 4 — ESS : approvisionnement, ruptures, stockage, coûts supportés (infirmier titulaire / responsable pharmacie)

Chemin : `fiche4`

| Champ | Libellé (français) | Type | Liste de choix | Obligatoire | Analyse proposée | Visualisation |
|---|---|---|---|---|---|---|
| `f4_zone_prevue_echantillonnage` | Zone de trajet prévue à l'échantillonnage (en-tête de fiche) | `select_one` | `zone_traj` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_note_q1q2` | Questions Fiche 4 n°1-2 (source d'approvisionnement, mode d'arrivée) : voir Fiche 1 Q5-6 ci-dessus — ne pas redemander. | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `f4_temps_sec_h` | 3a. Temps de trajet habituel vers la source — saison sèche (heures) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f4_temps_pluies_h` | 3b. Temps de trajet habituel vers la source — saison des pluies (heures) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f4_zone_trajet_calculee` | Zone de trajet calculée (d'après saison sèche) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |
| `f4_moyen_transport` | 4. Moyen de transport utilisé (plusieurs réponses) | `select_multiple` | `modes_transport_f4` | non | Pourcentage de répondants et pourcentage de réponses (n = répondants) | Barres horizontales |
| `f4_frequence` | 5. Fréquence habituelle de commande ou de réception | `select_one` | `frequence` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_delai_moyen_jours` | 6. Délai moyen entre commande et réception (jours) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f4_poids_total_recu_kg` | 7a. Poids total reçu sur 12 mois — produits de santé de la reproduction (kg) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f4_nb_receptions` | 7b. Nombre de réceptions sur 12 mois | `integer` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f4_nb_colis_si_pas_poids` | 7c. Si seul le nombre de colis est connu : nombre de colis | `integer` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f4_poids_moyen_colis_kg` | 7d. Poids moyen d'un colis (kg) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f4_cout_dernier_ramassage_usd` | 8a. Si l'ESS enlève les produits : coût du dernier ramassage (USD) — transport, carburant, per diem, bac/pirogue | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f4_cout_dernier_ramassage_usd_pe` | 8a. Si l'ESS enlève les produits : coût du dernier ramassage (USD) — transport, carburant, per diem, bac/pirogue : pièce vue ou estimation ? | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_nb_ramassages_12mois` | 8b. Nombre de ramassages sur 12 mois | `integer` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f4_poids_moyen_enleve_kg` | 8c. Poids moyen enlevé (kg) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f4_produits_titre` | 9. Disponibilité par produit traceur (fiche de stock vue) — une ligne par produit offert | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `f4_valeur_perimes_abimes_usd` | 10. Valeur des produits périmés ou abîmés sur 12 mois (USD) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f4_valeur_perimes_abimes_usd_pe` | 10. Valeur des produits périmés ou abîmés sur 12 mois (USD) : pièce vue ou estimation ? | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_obs_titre` | 11. Grille d'observation du stockage ESS (remplie par l'enquêteur) | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `f4_obs_rayonnage_palettes` | Produits sur rayonnage ou palettes, hors du sol | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_obs_temperature_refrigerateur` | Température adaptée ou réfrigérateur fonctionnel | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_obs_absence_humidite` | Absence d'humidité | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_obs_absence_nuisibles` | Absence de nuisibles | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_obs_acces_stock_controle` | Accès au stock contrôlé | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_obs_fiches_stock_jour` | Fiches de stock à jour | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_score_note` | Score de conformité ESS : nombre de « Oui » sur 6 | `text` | — | non | Distribution des scores observés ; contrôle que la valeur est bien un entier et correspond à la grille | Barres des scores |
| `f4_cause_rang1` | 12. Principales causes de rupture ou de retard (classer top 3) — rang 1 (le plus important) | `select_one` | `facteurs_retard` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_cause_rang2` | 12. Principales causes de rupture ou de retard (classer top 3) — rang 2 | `select_one` | `facteurs_retard` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_cause_rang3` | 12. Principales causes de rupture ou de retard (classer top 3) — rang 3 | `select_one` | `facteurs_retard` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_cause_autre` | 12. Principales causes de rupture ou de retard (classer top 3) — préciser « Autre » | `text` | — | non | Fréquence des réponses libres ; regroupement des réponses proches | Tableau |
| `f4_pratiques_non_officielles` | 13. (Facultatif, aucun nom) Des paiements ou pratiques non officiels interviennent-ils dans l'approvisionnement ? | `select_one` | `oui_non_nsp` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_piste_rang1` | 14. Amélioration la plus utile pour votre ESS (classer top 3) — rang 1 (le plus important) | `select_one` | `pistes_amelioration` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_piste_rang2` | 14. Amélioration la plus utile pour votre ESS (classer top 3) — rang 2 | `select_one` | `pistes_amelioration` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_piste_rang3` | 14. Amélioration la plus utile pour votre ESS (classer top 3) — rang 3 | `select_one` | `pistes_amelioration` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_piste_autre` | 14. Amélioration la plus utile pour votre ESS (classer top 3) — préciser « Autre » | `text` | — | non | Fréquence des réponses libres ; regroupement des réponses proches | Tableau |

### Produit traceur — disponibilité ESS · répétition

Chemin : `fiche4 → f4_produits_rep`

| Champ | Libellé (français) | Type | Liste de choix | Obligatoire | Analyse proposée | Visualisation |
|---|---|---|---|---|---|---|
| `f4_prod_produit` | Produit traceur | `select_one` | `produits_traceurs` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_prod_offert` | Offert par l'ESS ? | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_prod_disponible_jour` | Disponible le jour de la visite ? | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f4_prod_jours_rupture_3mois` | Jours de rupture (3 derniers mois) | `integer` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |

### FICHE 2 — DPS : circuit de distribution, contraintes et pistes

Chemin : `fiche2`

| Champ | Libellé (français) | Type | Liste de choix | Obligatoire | Analyse proposée | Visualisation |
|---|---|---|---|---|---|---|
| `f2_consentement_texte` | « Je m'appelle ___. Je travaille pour l'étude sur la logistique des produits de santé de la reproduction, menée avec le Ministère de la Santé et l'UNFPA. Je voudrais vous poser des questions sur l'approvisionnement, le stockage et la distribution, pendant environ 40 minutes. Votre participation est volontaire ; vous pouvez refuser une question ou arrêter à tout moment. Vos réponses sont confidentielles et votre nom ne sera pas cité. » | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `f2_consentement` | Le répondant accepte de participer | `select_one` | `oui_non` | oui | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f2_nom_repondant` | Nom du répondant (confidentiel) | `text` | — | non | Exclu du rapport par défaut (donnée personnelle) : contrôle de remplissage seulement | Tableau |
| `f2_fonction_repondant` | Fonction du répondant (Médecin Chef de Division / pharmacien logistique / financier) | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f2_code_fiche` | Code de la fiche | `text` | — | non | Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses | Tableau |
| `f2_nb_zones_sante` | 1a. Nombre de zones de santé | `integer` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f2_nb_ess_publiques` | 1b. Nombre d'ESS publiques | `integer` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f2_nb_ess_privees` | 1c. Nombre d'ESS privées | `integer` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f2_mapping_titre` | 2. CDR/EVG source par zone de santé (une ligne par ZS) | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `f2_liste_ref_ess_avec_gps` | 3. Existe-t-il une liste de référence des ESS de la DPS avec leurs coordonnées ? (si oui, en demander une copie) | `select_one` | `oui_non_nsp` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f2_liste_ref_copie` | 3b. Copie de la liste de référence (si fournie) | `image` | — | non | Taux de remplissage (photos reçues / attendues) | Tableau |
| `f2_qui_transporte_ess` | 4. Qui assure le plus souvent le transport vers les ESS ? | `select_one` | `acteur_transport` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f2_plan_distribution_ecrit` | 5. Existe-t-il un plan de distribution écrit ? | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f2_frequence_plan` | 6. Si oui, fréquence prévue des livraisons | `select_one` | `frequence` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f2_modes_transport` | 7. Modes de transport utilisés pour la distribution (plusieurs réponses) | `select_multiple` | `modes_transport` | non | Pourcentage de répondants et pourcentage de réponses (n = répondants) | Barres horizontales |
| `f2_budget_distribution_usd` | 8. Budget annuel de la DPS pour la distribution (carburant, per diems, entretien, location) (USD) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f2_budget_distribution_usd_pe` | 8. Budget annuel de la DPS pour la distribution (carburant, per diems, entretien, location) (USD) : pièce vue ou estimation ? | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f2_nb_ess_non_desservies` | 9. Nombre d'ESS non desservies ou desservies moins d'une fois par trimestre | `integer` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f2_facteur_rang1` | 10. Principaux facteurs de retard ou de rupture (classer top 3) — rang 1 (le plus important) | `select_one` | `facteurs_retard` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f2_facteur_rang2` | 10. Principaux facteurs de retard ou de rupture (classer top 3) — rang 2 | `select_one` | `facteurs_retard` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f2_facteur_rang3` | 10. Principaux facteurs de retard ou de rupture (classer top 3) — rang 3 | `select_one` | `facteurs_retard` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f2_facteur_autre` | 10. Principaux facteurs de retard ou de rupture (classer top 3) — préciser « Autre » | `text` | — | non | Fréquence des réponses libres ; regroupement des réponses proches | Tableau |
| `f2_nb_ess_rupture_1mois_12mois` | 11. Nombre d'ESS ayant eu une rupture de plus d'un mois d'un produit traceur sur les 12 derniers mois | `integer` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f2_pratiques_non_officielles` | 12. (Facultatif, aucun nom) Existe-t-il des pratiques non officielles ? | `select_one` | `oui_non_nsp` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f2_pratiques_type` | 13. Si oui, de quel type ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f2_piste_rang1` | 14. Pistes d'amélioration les plus utiles pour votre province (classer top 3) — rang 1 (le plus important) | `select_one` | `pistes_amelioration` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f2_piste_rang2` | 14. Pistes d'amélioration les plus utiles pour votre province (classer top 3) — rang 2 | `select_one` | `pistes_amelioration` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f2_piste_rang3` | 14. Pistes d'amélioration les plus utiles pour votre province (classer top 3) — rang 3 | `select_one` | `pistes_amelioration` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f2_piste_autre` | 14. Pistes d'amélioration les plus utiles pour votre province (classer top 3) — préciser « Autre » | `text` | — | non | Fréquence des réponses libres ; regroupement des réponses proches | Tableau |
| `f2_piste1_qui_agit` | 15a. Pour la piste classée première : qui doit agir ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f2_piste1_financement` | 15b. Pour la piste classée première : avec quel financement ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f2_piste1_calendrier` | 15c. Pour la piste classée première : en combien de temps ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |

### ZS — établissement source · répétition

Chemin : `fiche2 → f2_mapping_rep`

| Champ | Libellé (français) | Type | Liste de choix | Obligatoire | Analyse proposée | Visualisation |
|---|---|---|---|---|---|---|
| `f2_map_zs` | Zone de santé | `select_one` | `zone_sante` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f2_map_source_type` | CDR ou EVG source (type) | `select_one` | `type_etab_troncon` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f2_map_source_nom` | Nom du CDR / EVG source | `text` | — | non | Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses | Tableau |
| `f2_map_mode` | Les ESS vont chercher (E) ou sont livrées (L) | `select_one` | `mode_arrivee_zs` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |

### FICHE 5 — Transporteur : itinéraires, charges et coûts

Chemin : `fiche5`

| Champ | Libellé (français) | Type | Liste de choix | Obligatoire | Analyse proposée | Visualisation |
|---|---|---|---|---|---|---|
| `f5_consentement_texte` | « Je m'appelle ___. Je travaille pour l'étude sur la logistique des produits de santé de la reproduction, menée avec le Ministère de la Santé et l'UNFPA. Je voudrais vous poser des questions sur l'approvisionnement, le stockage et la distribution, pendant environ 30 minutes. Votre participation est volontaire ; vous pouvez refuser une question ou arrêter à tout moment. Vos réponses sont confidentielles et votre nom ne sera pas cité. » | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `f5_consentement` | Le répondant accepte de participer | `select_one` | `oui_non` | oui | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f5_nom_prestataire` | Nom du prestataire | `text` | — | oui | Exclu du rapport par défaut (donnée personnelle) : contrôle de remplissage seulement | Tableau |
| `f5_nom_repondant` | Nom du répondant (confidentiel) | `text` | — | non | Exclu du rapport par défaut (donnée personnelle) : contrôle de remplissage seulement | Tableau |
| `f5_code_fiche` | Code de la fiche | `text` | — | non | Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses | Tableau |
| `f5_type_moyen` | 1. Type de moyen de transport | `select_one` | `type_moyen_f5` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f5_type_moyen_autre` | Préciser le moyen (si Autre) | `text` | — | non | Fréquence des réponses libres ; regroupement des réponses proches | Tableau |
| `f5_capacite_tonnes` | 2. Capacité de charge (tonnes) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f5_itin_titre` | 3. Principaux itinéraires pour les produits de santé (une ligne par itinéraire) | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `f5_tournee_charge_kg` | 4a. Tournée représentative : charge transportée (kg) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f5_tournee_distance_km` | 4b. Distance totale parcourue (km) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f5_tournee_duree_h` | 4c. Durée totale (heures) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f5_tournee_nb_ess_livrees` | 4d. Nombre d'ESS ou d'établissements livrés | `integer` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f5_tournee_retour_vide` | 4e. Retour à vide ? | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f5_couts_titre` | 5. Coûts de cette tournée (USD) | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `f5_cout_carburant` | Carburant | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f5_cout_carburant_pe` | Carburant : pièce vue ou estimation ? | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f5_cout_per_diems` | Per diems de l'équipe | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f5_cout_per_diems_pe` | Per diems de l'équipe : pièce vue ou estimation ? | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f5_cout_entretien` | Entretien du véhicule | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f5_cout_entretien_pe` | Entretien du véhicule : pièce vue ou estimation ? | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f5_cout_peages_bacs` | Péages, bacs ou pirogues | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f5_cout_peages_bacs_pe` | Péages, bacs ou pirogues : pièce vue ou estimation ? | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f5_cout_autres_frais` | Autres frais | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f5_cout_autres_frais_pe` | Autres frais : pièce vue ou estimation ? | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f5_cout_tournee_total_usd` | Coût total de la tournée (USD, calculé) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |
| `f5_tarif_facture_usd` | 6. Tarif facturé au client pour cette tournée (USD) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f5_tarif_facture_usd_pe` | 6. Tarif facturé au client pour cette tournée (USD) : pièce vue ou estimation ? | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f5_nb_tournees_12mois` | 7. Nombre de tournées pour les produits de santé sur 12 mois | `integer` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f5_obstacle_rang1` | 8. Principaux obstacles (classer top 3) — rang 1 (le plus important) | `select_one` | `facteurs_retard` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f5_obstacle_rang2` | 8. Principaux obstacles (classer top 3) — rang 2 | `select_one` | `facteurs_retard` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f5_obstacle_rang3` | 8. Principaux obstacles (classer top 3) — rang 3 | `select_one` | `facteurs_retard` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f5_obstacle_autre` | 8. Principaux obstacles (classer top 3) — préciser « Autre » | `text` | — | non | Fréquence des réponses libres ; regroupement des réponses proches | Tableau |
| `f5_retard_moyen_jours` | 9. Retard moyen causé par ces obstacles (jours) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f5_pratiques_non_officielles` | 10. (Facultatif, aucun nom) Existe-t-il des paiements non officiels sur vos itinéraires ? | `select_one` | `oui_non_nsp` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f5_conditions` | 11. Conditions pour livrer plus loin ou à moindre coût (plusieurs réponses) | `select_multiple` | `conditions_livraison` | non | Pourcentage de répondants et pourcentage de réponses (n = répondants) | Barres horizontales |
| `f5_conditions_autre` | Préciser « Autre » (conditions) | `text` | — | non | Fréquence des réponses libres ; regroupement des réponses proches | Tableau |

### Itinéraire · répétition

Chemin : `fiche5 → f5_itin_rep`

| Champ | Libellé (français) | Type | Liste de choix | Obligatoire | Analyse proposée | Visualisation |
|---|---|---|---|---|---|---|
| `f5_itin_depart` | Départ | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f5_itin_arrivee` | Arrivée | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f5_itin_distance_km` | Distance (km) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f5_itin_duree_seche_h` | Durée saison sèche (h) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f5_itin_duree_pluies_h` | Durée saison des pluies (h) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |

### FICHE 6 — Tronçon : distance, temps, état + catégorisation BCZ→ESS de l'Excel DESIGN (remplie par l'enquêteur, une soumission par tronçon)

Chemin : `fiche6`

| Champ | Libellé (français) | Type | Liste de choix | Obligatoire | Analyse proposée | Visualisation |
|---|---|---|---|---|---|---|
| `f6_code_troncon` | Code du tronçon | `text` | — | oui | Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses | Tableau |
| `f6_ess_desservie_nom` | ESS desservie (nom) | `text` | — | non | Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses | Tableau |
| `f6_ess_desservie_code` | Code de l'ESS desservie | `text` | — | non | Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses | Tableau |
| `f6_origine_nom` | 1a. Origine du tronçon (nom) | `text` | — | non | Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses | Tableau |
| `f6_origine_type` | 1b. Origine : type d'établissement | `select_one` | `type_etab_troncon` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f6_origine_gps` | 2. Coordonnées GPS de l'origine | `geopoint` | — | non | Répartition géographique, points hors zone | Carte (fond non requis hors ligne) |
| `f6_destination_nom` | 3a. Destination du tronçon (nom) | `text` | — | non | Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses | Tableau |
| `f6_destination_type` | 3b. Destination : type d'établissement | `select_one` | `type_etab_troncon` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f6_destination_gps` | 4. Coordonnées GPS de la destination | `geopoint` | — | non | Répartition géographique, points hors zone | Carte (fond non requis hors ligne) |
| `f6_distance_km` | 5. Distance réelle (km) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f6_temps_sec_h` | 6. Temps de trajet réel en saison sèche (heures) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f6_temps_pluies_h` | 7. Temps de trajet en saison des pluies (heures) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f6_mode` | 8. Mode de transport du tronçon | `select_one` | `mode_troncon` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f6_etat` | 9. État du tronçon | `select_one` | `etat_troncon` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f6_obstacles` | 10. Obstacles rencontrés (plusieurs réponses) | `select_multiple` | `obstacles_troncon` | non | Pourcentage de répondants et pourcentage de réponses (n = répondants) | Barres horizontales |
| `f6_obstacles_autre` | Préciser l'obstacle (si Autre) | `text` | — | non | Fréquence des réponses libres ; regroupement des réponses proches | Tableau |
| `f6_origine_mesures` | 11. Origine des mesures (plusieurs réponses) | `select_multiple` | `origine_mesures` | non | Pourcentage de répondants et pourcentage de réponses (n = répondants) | Barres horizontales |
| `f6_zone_trajet_calculee` | Zone de trajet de l'ESS calculée (temps sec du tronçon — trajet complet à consolider en analyse) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |
| `f6_cat_titre` | CATÉGORISATION Excel DESIGN — à remplir quand le tronçon est BCZ → CS/ESS (feuille CATEGORISATION). Points et catégorie sont calculés exactement selon l'Excel. | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `cat_dist_bcz_cs_km` | Distance BCZ → CS/ESS (km) — Excel : 0 à 400 | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `cat_etat_route` | État de la route (Excel : Bon/Moyen/Mauvais) | `select_one` | `etat_route_cat` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `cat_securite_oui_non` | Sécurité (Excel Oui/Non — sens à valider, voir README : Oui=1 pt, Non=10 pts) | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `cat_obstacle_geo_oui_non` | Obstacle géographique (Excel Oui/Non : Oui=20 pts, Non=1 pt) | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `cat_pts_distance` | Points distance (Excel) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |
| `cat_pts_route` | Points état de la route (Excel) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |
| `cat_pts_securite` | Points sécurité (Excel) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |
| `cat_pts_obstacle` | Points obstacle géographique (Excel) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |
| `cat_total_points` | Total des points (Excel) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |
| `cat_categorie` | Catégorie A/B/C (Excel : <31=A, 31-60=B, ≥61=C) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |
| `cat_montant` | Montant Excel (A=5, B=20, C=30 — unité non précisée dans le fichier source) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |
| `cat_observation` | Observation (colonne O de l'Excel) | `text` | — | non | Fréquence des réponses ; verbatims courts cités | Tableau ; barres |
| `f6_trans_titre` | TRANSPORT Excel DESIGN (feuille TRANSPORT, BCZ → ESS) — plusieurs moyens possibles | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `trans_moyens` | Moyen de transport BCZ → ESS (plusieurs réponses) | `select_multiple` | `modes_transport` | non | Pourcentage de répondants et pourcentage de réponses (n = répondants) | Barres horizontales |
| `trans_moyen_autre` | Préciser le moyen (si Autre) | `text` | — | non | Fréquence des réponses libres ; regroupement des réponses proches | Tableau |
| `trans_duree_voyage_h` | Durée du voyage BCZ → ESS (heures) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `trans_observation` | Observation transport (Excel) | `text` | — | non | Fréquence des réponses ; verbatims courts cités | Tableau ; barres |

### FICHE 7 — Coût d'acquisition (UNFPA RDC, ANAMED, transitaire) — ne pas répéter entreposage/distribution (Fiches 3-5)

Chemin : `fiche7`

| Champ | Libellé (français) | Type | Liste de choix | Obligatoire | Analyse proposée | Visualisation |
|---|---|---|---|---|---|---|
| `f7_structure` | Structure (UNFPA RDC / ANAMED / transitaire…) | `text` | — | oui | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f7_nom_fonction_repondant` | Nom et fonction du répondant | `text` | — | non | Exclu du rapport par défaut (donnée personnelle) : contrôle de remplissage seulement | Tableau |
| `f7_periode_couverte` | Période couverte (12 mois — préciser les dates) | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f7_code_fiche` | Code de la fiche | `text` | — | non | Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses | Tableau |
| `f7_titre_rep` | Une ligne par produit traceur et par commande de la période. Poids (kg) obligatoire pour le coût par tonne. Coût rendu et parts calculés automatiquement. | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |

### Ligne de commande / produit · répétition

Chemin : `fiche7 → f7_lignes_rep`

| Champ | Libellé (français) | Type | Liste de choix | Obligatoire | Analyse proposée | Visualisation |
|---|---|---|---|---|---|---|
| `f7_produit` | Produit traceur | `select_one` | `produits_traceurs` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f7_num_commande_contrat` | N° commande ou contrat | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f7_voie_entree` | Voie d'entrée | `select_one` | `voie_entree` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f7_voie_autre` | Préciser la voie (si Autre) | `text` | — | non | Fréquence des réponses libres ; regroupement des réponses proches | Tableau |
| `f7_quantite` | Quantité | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f7_poids_kg` | Poids (kg) — OBLIGATOIRE | `decimal` | — | oui | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f7_prix_achat_usd` | Prix d'achat (USD) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f7_fret_international_usd` | Fret international (USD) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f7_assurance_usd` | Assurance (USD) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f7_dedouanement_taxes_usd` | Dédouanement et taxes (USD) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f7_transport_national_usd` | Transport national (USD) | `decimal` | — | non | Moyenne, médiane, min, max, écart-type, valeurs atypiques | Histogramme + boîte à moustaches |
| `f7_piece_ou_estimation` | Pièce vue (P) ou estimation (E) | `select_one` | `pe_source` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f7_cout_rendu_total_usd` | Coût rendu total (USD, calculé) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |
| `f7_cout_par_kg_usd` | Coût par kg (USD, calculé) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |
| `f7_cout_par_tonne_usd` | Coût par tonne (USD, calculé) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |
| `f7_part_prix_achat_pct` | Part Prix d'achat dans le coût rendu (%) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |
| `f7_part_fret_international_pct` | Part Fret dans le coût rendu (%) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |
| `f7_part_assurance_pct` | Part Assurance dans le coût rendu (%) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |
| `f7_part_dedouanement_taxes_pct` | Part Dédouanement/taxes dans le coût rendu (%) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |
| `f7_part_transport_national_pct` | Part Transport national dans le coût rendu (%) | `calculate` | — | non | Distribution de l'indicateur calculé | Carte chiffre clé |

### FICHE 8 — Guide d'entretien semi-directif (catégorie cochée = seules ses questions spécifiques s'affichent)

Chemin : `fiche8`

| Champ | Libellé (français) | Type | Liste de choix | Obligatoire | Analyse proposée | Visualisation |
|---|---|---|---|---|---|---|
| `f8_consentement_texte` | « Je m'appelle ___. Je travaille pour l'étude sur la logistique des produits de santé de la reproduction, menée avec le Ministère de la Santé et l'UNFPA. Je voudrais vous poser des questions sur l'approvisionnement, le stockage et la distribution, pendant environ 30 à 45 minutes. Votre participation est volontaire ; vous pouvez refuser une question ou arrêter à tout moment. Vos réponses sont confidentielles et votre nom ne sera pas cité. » | `note` | — | non | Aucune : texte d'aide ou illustration, pas une question | — |
| `f8_consentement` | Le répondant accepte de participer | `select_one` | `oui_non` | oui | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f8_accord_audio` | Le répondant accepte l'enregistrement audio ? | `select_one` | `oui_non` | non | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f8_code_entretien` | Code de l'entretien | `text` | — | non | Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses | Tableau |
| `f8_fonction_repondant` | Fonction du répondant (DPS ou niveau national : voir champ DPS commun) | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_langue_entretien` | Langue de l'entretien | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_categorie` | Catégorie interrogée | `select_one` | `categorie_entretien` | oui | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `f8_nom_repondant` | Nom du répondant (confidentiel, si noté par l'enquêteur) | `text` | — | non | Exclu du rapport par défaut (donnée personnelle) : contrôle de remplissage seulement | Tableau |
| `f8_q81_arrivee_produits` | 8.1. Comment les produits de santé de la reproduction arrivent-ils jusqu'aux ESS, dans votre domaine de responsabilité ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_q82_blocages` | 8.2. Quels blocages causent retards, ruptures ou pertes ? Exemple récent ? Pratiques non officielles (sans suggérer de cause) ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_q83_priorite_changement` | 8.3. Que changeriez-vous en priorité pour que les produits arrivent plus vite et à moindre coût ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_q84_dps_organisation` | 8.4. [DPS] Quelle organisation serait réaliste dans votre province (entrepôt plus proche, livraison groupée, autre mode) ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_q85_dps_moyens` | 8.5. [DPS] Quels acteurs, quel budget et quel calendrier faudrait-il ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_q86_cdr_livrer_plus` | 8.6. [CDR] Que faudrait-il pour livrer plus souvent ou plus loin ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_q87_cdr_effet_couts` | 8.7. [CDR] Quel est l'effet, selon vous, des pertes et des retards sur les coûts ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_q88_evg_choix` | 8.8. [EVG] Comment choisissez-vous vos fournisseurs et vos moyens de transport ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_q89_evg_mutualiser` | 8.9. [EVG] Seriez-vous prêt à mutualiser le transport avec d'autres ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_q810_comite_ruptures` | 8.10. [Comité de santé] Quelles ruptures la population signale-t-elle ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_q811_comite_paiement` | 8.11. [Comité de santé] La communauté ou l'ESS paie-t-elle pour le transport des produits ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_q812_transp_conditions` | 8.12. [Transporteur] Quelles conditions vous permettraient de livrer plus loin ou moins cher ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_q813_transp_mode` | 8.13. [Transporteur] Un changement de mode de transport est-il possible sur vos itinéraires ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_q814_nat_reformes` | 8.14. [National] Quelles réformes du réseau sont possibles et prioritaires ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_q815_nat_variation_couts` | 8.15. [National] Pourquoi les coûts varient-ils selon les produits et les voies d'entrée ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_q816_nat_financement` | 8.16. [National] Quels financements, acteurs et calendrier pour mettre en œuvre les changements ? | `text` | — | non | Fréquence des réponses libres ; verbatims courts cités entre guillemets | Tableau ; barres des réponses les plus fréquentes |
| `f8_remarques_enqueteur` | Remarques de l'enquêteur (ambiance, éléments non dits, documents obtenus) | `text` | — | non | Fréquence des réponses ; verbatims courts cités | Tableau ; barres |

### Fin de la soumission — résultat de la visite

Chemin : `cloture`

| Champ | Libellé (français) | Type | Liste de choix | Obligatoire | Analyse proposée | Visualisation |
|---|---|---|---|---|---|---|
| `statut_visite` | La visite / l'entretien a-t-il pu être réalisé ? | `select_one` | `statut_visite` | oui | Effectifs et pourcentages (n = répondants concernés par la condition `relevant`) | Barres ; anneau si 5 modalités au plus |
| `statut_site_nom` | Nom du site/établissement concerné par le statut | `text` | — | non | Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses | Tableau |
| `statut_code_site` | Code du site/établissement concerné | `text` | — | non | Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses | Tableau |
| `statut_raison_detail` | Raison détaillée (fermé, inaccessible, refus, absent…) | `text` | — | non | Fréquence des réponses ; verbatims courts cités | Tableau ; barres |
| `statut_remplacement_code` | Code/nom du site de remplacement dans la même strate (le cas échéant) | `text` | — | non | Contrôle de remplissage et des doublons ; liste des valeurs si peu nombreuses | Tableau |
| `observations_finales` | Observations finales de l'enquêteur (documents obtenus, limites…) | `text` | — | non | Fréquence des réponses ; verbatims courts cités | Tableau ; barres |

### Illustrations intégrées

Images affichées dans le formulaire, lues dans le dossier `medias/`. Les deux champs média remplis par l'enquêteur (`f1_photo`, `f2_liste_ref_copie`) figurent dans les tableaux de champs ci-dessus.

| Fichier | Utilisé par | Présent dans `medias/` |
|---|---|---|
| `carte_hk.png` | `carte_hk` | oui |
| `carte_it.png` | `carte_it` | oui |
| `carte_kc.png` | `carte_kc` | oui |
| `carte_ke.png` | `carte_ke` | oui |
| `carte_kl.png` | `carte_kl` | oui |
| `carte_kn.png` | `carte_kn` | oui |
| `carte_kr.png` | `carte_kr` | oui |
| `carte_mn.png` | `carte_mn` | oui |
| `carte_nationale.png` | `carte_nationale` | oui |
| `carte_tp.png` | `carte_tp` | oui |
| `logo-anamed.png` | `logo_anamed` | oui |
| `logo-ministere-sante.png` | `logo_ministere_sante` | oui |

## 4. Conditions, contraintes, calculs et cascades

### Conditions portées par un groupe ou une répétition

Un bloc conditionnel masque **tous** ses champs quand la condition est fausse. L'analyse doit donc compter les fiches réellement concernées, et non l'effectif total.

| Bloc | Type | `relevant` | `constraint` | `calculation` |
|---|---|---|---|---|
| `fiche1` | group | `(${type_visite}='etablissement_ess' or ${type_visite}='etablissement_entrepot')` | — | — |
| `fiche3` | group | `${type_visite}='etablissement_entrepot'` | — | — |
| `f3_pertes_rep` | repeat | `${f1_consentement}='oui'` | — | — |
| `f3_produits_rep` | repeat | `${f1_consentement}='oui'` | — | — |
| `fiche4` | group | `${type_visite}='etablissement_ess'` | — | — |
| `f4_produits_rep` | repeat | `${f1_consentement}='oui'` | — | — |
| `fiche2` | group | `${type_visite}='dps'` | — | — |
| `f2_mapping_rep` | repeat | `${f2_consentement}='oui'` | — | — |
| `fiche5` | group | `${type_visite}='transporteur'` | — | — |
| `f5_itin_rep` | repeat | `${f5_consentement}='oui'` | — | — |
| `fiche6` | group | `${type_visite}='troncon'` | — | — |
| `fiche7` | group | `${type_visite}='cout_acquisition'` | — | — |
| `f7_lignes_rep` | repeat | `${type_visite}='cout_acquisition'` | — | — |
| `fiche8` | group | `${type_visite}='entretien'` | — | — |

### Règles portées par un champ

Seuls les champs portant au moins une règle figurent ici ; les autres sont posés sans condition.

| Champ | Section | `relevant` (affichage) | `constraint` (validité) | `calculation` | `choice_filter` |
|---|---|---|---|---|---|
| `dps` | `En-tête (commun à toutes les fiches)` | `${type_visite}!='cout_acquisition'` | — | — | — |
| `carte_nationale` | `En-tête (commun à toutes les fiches)` | `${dps}!=''` | — | — | — |
| `carte_hk` | `En-tête (commun à toutes les fiches)` | `${dps}='hk'` | — | — | — |
| `carte_mn` | `En-tête (commun à toutes les fiches)` | `${dps}='mn'` | — | — | — |
| `carte_kr` | `En-tête (commun à toutes les fiches)` | `${dps}='kr'` | — | — | — |
| `carte_ke` | `En-tête (commun à toutes les fiches)` | `${dps}='ke'` | — | — | — |
| `carte_it` | `En-tête (commun à toutes les fiches)` | `${dps}='it'` | — | — | — |
| `carte_kc` | `En-tête (commun à toutes les fiches)` | `${dps}='kc'` | — | — | — |
| `carte_tp` | `En-tête (commun à toutes les fiches)` | `${dps}='tp'` | — | — | — |
| `carte_kn` | `En-tête (commun à toutes les fiches)` | `${dps}='kn'` | — | — | — |
| `carte_kl` | `En-tête (commun à toutes les fiches)` | `${dps}='kl'` | — | — | — |
| `zone_sante` | `En-tête (commun à toutes les fiches)` | `(${type_visite}='etablissement_ess' or ${type_visite}='etablissement_entrepot' or ${type_visite}='dps')` | — | — | `dps=${dps}` |
| `zone_sante_autre` | `En-tête (commun à toutes les fiches)` | `(${type_visite}='etablissement_ess' or ${type_visite}='etablissement_entrepot' or ${type_visite}='dps') and ${dps}='national'` | — | — | — |
| `f1_consentement_texte` | `fiche1` | `${type_visite}!=''` | — | — | — |
| `f1_consentement` | `fiche1` | `${type_visite}!=''` | — | — | — |
| `f1_type_etab` | `fiche1` | `${f1_consentement}='oui'` | — | — | — |
| `f1_statut` | `fiche1` | `${f1_consentement}='oui'` | — | — | — |
| `f1_activite_12mois` | `fiche1` | `${f1_consentement}='oui'` | — | — | — |
| `f1_raison_non_activite` | `fiche1` | `${f1_activite_12mois}='non'` | — | — | — |
| `f1_gps` | `fiche1` | `${f1_consentement}='oui'` | — | — | — |
| `f1_source_type` | `fiche1` | `${f1_consentement}='oui'` | — | — | — |
| `f1_source_nom` | `fiche1` | `${f1_consentement}='oui'` | — | — | — |
| `f1_source_lieu` | `fiche1` | `${f1_consentement}='oui'` | — | — | — |
| `f1_mode_arrivee` | `fiche1` | `${f1_consentement}='oui'` | — | — | — |
| `f1_nom_etab` | `fiche1` | `${f1_consentement}='oui'` | — | — | — |
| `f1_code_etab` | `fiche1` | `${f1_consentement}='oui'` | — | — | — |
| `f1_nom_repondant` | `fiche1` | `${f1_consentement}='oui'` | — | — | — |
| `f1_fonction_repondant` | `fiche1` | `${f1_consentement}='oui'` | — | — | — |
| `f1_produits_geres` | `fiche1` | `${f1_consentement}='oui' and ${f1_type_etab}!='ess'` | — | — | — |
| `f1_nb_approvisionnes` | `fiche1` | `${f1_consentement}='oui' and ${f1_type_etab}!='ess'` | `.>=0` | — | — |
| `f1_surface_m2` | `fiche1` | `${f1_consentement}='oui' and ${f1_type_etab}!='ess'` | `.>=0` | — | — |
| `f1_volume_m3` | `fiche1` | `${f1_consentement}='oui' and ${f1_type_etab}!='ess'` | `.>=0` | — | — |
| `f1_part_espace_sante_repro_pct` | `fiche1` | `${f1_consentement}='oui' and ${f1_type_etab}!='ess'` | `.>=0 and .<=100` | — | — |
| `f1_chaine_froid` | `fiche1` | `${f1_consentement}='oui' and ${f1_type_etab}!='ess'` | — | — | — |
| `f1_source_energie` | `fiche1` | `${f1_consentement}='oui' and ${f1_type_etab}!='ess'` | — | — | — |
| `f1_nb_personnel_stockage` | `fiche1` | `${f1_consentement}='oui' and ${f1_type_etab}!='ess'` | `.>=0` | — | — |
| `f1_photo_accord_info` | `fiche1` | `${f1_consentement}='oui' and ${f1_type_etab}!='ess'` | — | — | — |
| `f1_photo` | `fiche1` | `${f1_photo_accord_info}='oui'` | — | — | — |
| `f1_photo_numero` | `fiche1` | `${f1_photo_accord_info}='oui'` | — | — | — |
| `f3_valeur_stock_moyen_usd` | `fiche3` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f3_valeur_stock_pe` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_taux_occupation_pct` | `fiche3` | `${f1_consentement}='oui'` | `.>=0 and .<=100` | — | — |
| `f3_pertes_titre` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_perte_autre` | `fiche3 → f3_pertes_rep` | `${f3_perte_cause}='autre'` | — | — | — |
| `f3_perte_valeur_usd` | `fiche3 → f3_pertes_rep` | — | `.>=0` | — | — |
| `f3_produits_titre` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_prod_valeur_stock_usd` | `fiche3 → f3_produits_rep` | — | `.>=0` | — | — |
| `f3_prod_part_espace_pct` | `fiche3 → f3_produits_rep` | — | `.>=0 and .<=100` | — | — |
| `f3_prod_jours_rupture_3mois` | `fiche3 → f3_produits_rep` | — | `.>=0` | — | — |
| `f3_obs_titre` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_obs_rayonnage_palettes` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_obs_temperature_thermometre` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_obs_absence_humidite` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_obs_absence_nuisibles` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_obs_local_ferme_cle` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_obs_extincteur` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_obs_fiches_stock_jour` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_obs_tri_peremption` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_score_note` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_couts_titre` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_cout_loyer` | `fiche3` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f3_cout_loyer_pe` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_cout_energie` | `fiche3` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f3_cout_energie_pe` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_cout_salaires` | `fiche3` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f3_cout_salaires_pe` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_cout_manutention` | `fiche3` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f3_cout_manutention_pe` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_cout_securite_assurance` | `fiche3` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f3_cout_securite_assurance_pe` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_nb_livres` | `fiche3` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f3_frequence_livraison` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_delai_moyen_jours` | `fiche3` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f3_qui_transporte` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_tournee_titre` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_tournee_cout_usd` | `fiche3` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f3_tournee_cout_usd_pe` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_tournee_poids_moyen_kg` | `fiche3` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f3_tournee_distance_km` | `fiche3` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f3_poids_total_distribue_tonnes` | `fiche3` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f3_difficulte_rang1` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_difficulte_rang2` | `fiche3` | `${f1_consentement}='oui'` | `not(${f3_difficulte_rang1}) or . != ${f3_difficulte_rang1}` | — | — |
| `f3_difficulte_rang3` | `fiche3` | `${f1_consentement}='oui'` | `(not(${f3_difficulte_rang1}) or . != ${f3_difficulte_rang1}) and (not(${f3_difficulte_rang2}) or . != ${f3_difficulte_rang2})` | — | — |
| `f3_difficulte_autre` | `fiche3` | `(${f1_consentement}='oui') and (${f3_difficulte_rang1}='autre' or ${f3_difficulte_rang2}='autre' or ${f3_difficulte_rang3}='autre')` | — | — | — |
| `f3_piste_rang1` | `fiche3` | `${f1_consentement}='oui'` | — | — | — |
| `f3_piste_rang2` | `fiche3` | `${f1_consentement}='oui'` | `not(${f3_piste_rang1}) or . != ${f3_piste_rang1}` | — | — |
| `f3_piste_rang3` | `fiche3` | `${f1_consentement}='oui'` | `(not(${f3_piste_rang1}) or . != ${f3_piste_rang1}) and (not(${f3_piste_rang2}) or . != ${f3_piste_rang2})` | — | — |
| `f3_piste_autre` | `fiche3` | `(${f1_consentement}='oui') and (${f3_piste_rang1}='autre' or ${f3_piste_rang2}='autre' or ${f3_piste_rang3}='autre')` | — | — | — |
| `f4_zone_prevue_echantillonnage` | `fiche4` | `${f1_consentement}='oui'` | — | — | — |
| `f4_note_q1q2` | `fiche4` | `${f1_consentement}='oui'` | — | — | — |
| `f4_temps_sec_h` | `fiche4` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f4_temps_pluies_h` | `fiche4` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f4_zone_trajet_calculee` | `fiche4` | `${f1_consentement}='oui'` | — | `if(${f4_temps_sec_h}='', '', if(${f4_temps_sec_h}<2,'moins_2h', if(${f4_temps_sec_h}<=5,'2_5h','plus_5h')))` | — |
| `f4_moyen_transport` | `fiche4` | `${f1_consentement}='oui'` | — | — | — |
| `f4_frequence` | `fiche4` | `${f1_consentement}='oui'` | — | — | — |
| `f4_delai_moyen_jours` | `fiche4` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f4_poids_total_recu_kg` | `fiche4` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f4_nb_receptions` | `fiche4` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f4_nb_colis_si_pas_poids` | `fiche4` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f4_poids_moyen_colis_kg` | `fiche4` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f4_cout_dernier_ramassage_usd` | `fiche4` | `(${f1_consentement}='oui') and (${f1_mode_arrivee}='enleves_etab' or ${f1_mode_arrivee}='les_deux')` | `.>=0` | — | — |
| `f4_cout_dernier_ramassage_usd_pe` | `fiche4` | `(${f1_consentement}='oui') and (${f1_mode_arrivee}='enleves_etab' or ${f1_mode_arrivee}='les_deux')` | — | — | — |
| `f4_nb_ramassages_12mois` | `fiche4` | `(${f1_consentement}='oui') and (${f1_mode_arrivee}='enleves_etab' or ${f1_mode_arrivee}='les_deux')` | `.>=0` | — | — |
| `f4_poids_moyen_enleve_kg` | `fiche4` | `(${f1_consentement}='oui') and (${f1_mode_arrivee}='enleves_etab' or ${f1_mode_arrivee}='les_deux')` | `.>=0` | — | — |
| `f4_produits_titre` | `fiche4` | `${f1_consentement}='oui'` | — | — | — |
| `f4_prod_disponible_jour` | `fiche4 → f4_produits_rep` | `${f4_prod_offert}='oui'` | — | — | — |
| `f4_prod_jours_rupture_3mois` | `fiche4 → f4_produits_rep` | — | `.>=0` | — | — |
| `f4_valeur_perimes_abimes_usd` | `fiche4` | `${f1_consentement}='oui'` | `.>=0` | — | — |
| `f4_valeur_perimes_abimes_usd_pe` | `fiche4` | `${f1_consentement}='oui'` | — | — | — |
| `f4_obs_titre` | `fiche4` | `${f1_consentement}='oui'` | — | — | — |
| `f4_obs_rayonnage_palettes` | `fiche4` | `${f1_consentement}='oui'` | — | — | — |
| `f4_obs_temperature_refrigerateur` | `fiche4` | `${f1_consentement}='oui'` | — | — | — |
| `f4_obs_absence_humidite` | `fiche4` | `${f1_consentement}='oui'` | — | — | — |
| `f4_obs_absence_nuisibles` | `fiche4` | `${f1_consentement}='oui'` | — | — | — |
| `f4_obs_acces_stock_controle` | `fiche4` | `${f1_consentement}='oui'` | — | — | — |
| `f4_obs_fiches_stock_jour` | `fiche4` | `${f1_consentement}='oui'` | — | — | — |
| `f4_score_note` | `fiche4` | `${f1_consentement}='oui'` | — | — | — |
| `f4_cause_rang1` | `fiche4` | `${f1_consentement}='oui'` | — | — | — |
| `f4_cause_rang2` | `fiche4` | `${f1_consentement}='oui'` | `not(${f4_cause_rang1}) or . != ${f4_cause_rang1}` | — | — |
| `f4_cause_rang3` | `fiche4` | `${f1_consentement}='oui'` | `(not(${f4_cause_rang1}) or . != ${f4_cause_rang1}) and (not(${f4_cause_rang2}) or . != ${f4_cause_rang2})` | — | — |
| `f4_cause_autre` | `fiche4` | `(${f1_consentement}='oui') and (${f4_cause_rang1}='autre' or ${f4_cause_rang2}='autre' or ${f4_cause_rang3}='autre')` | — | — | — |
| `f4_pratiques_non_officielles` | `fiche4` | `${f1_consentement}='oui'` | — | — | — |
| `f4_piste_rang1` | `fiche4` | `${f1_consentement}='oui'` | — | — | — |
| `f4_piste_rang2` | `fiche4` | `${f1_consentement}='oui'` | `not(${f4_piste_rang1}) or . != ${f4_piste_rang1}` | — | — |
| `f4_piste_rang3` | `fiche4` | `${f1_consentement}='oui'` | `(not(${f4_piste_rang1}) or . != ${f4_piste_rang1}) and (not(${f4_piste_rang2}) or . != ${f4_piste_rang2})` | — | — |
| `f4_piste_autre` | `fiche4` | `(${f1_consentement}='oui') and (${f4_piste_rang1}='autre' or ${f4_piste_rang2}='autre' or ${f4_piste_rang3}='autre')` | — | — | — |
| `f2_consentement_texte` | `fiche2` | `${type_visite}='dps'` | — | — | — |
| `f2_consentement` | `fiche2` | `${type_visite}='dps'` | — | — | — |
| `f2_nom_repondant` | `fiche2` | `${f2_consentement}='oui'` | — | — | — |
| `f2_fonction_repondant` | `fiche2` | `${f2_consentement}='oui'` | — | — | — |
| `f2_code_fiche` | `fiche2` | `${f2_consentement}='oui'` | — | — | — |
| `f2_nb_zones_sante` | `fiche2` | `${f2_consentement}='oui'` | `.>=0` | — | — |
| `f2_nb_ess_publiques` | `fiche2` | `${f2_consentement}='oui'` | `.>=0` | — | — |
| `f2_nb_ess_privees` | `fiche2` | `${f2_consentement}='oui'` | `.>=0` | — | — |
| `f2_mapping_titre` | `fiche2` | `${f2_consentement}='oui'` | — | — | — |
| `f2_map_zs` | `fiche2 → f2_mapping_rep` | — | — | — | `dps=${dps}` |
| `f2_liste_ref_ess_avec_gps` | `fiche2` | `${f2_consentement}='oui'` | — | — | — |
| `f2_liste_ref_copie` | `fiche2` | `${f2_liste_ref_ess_avec_gps}='oui'` | — | — | — |
| `f2_qui_transporte_ess` | `fiche2` | `${f2_consentement}='oui'` | — | — | — |
| `f2_plan_distribution_ecrit` | `fiche2` | `${f2_consentement}='oui'` | — | — | — |
| `f2_frequence_plan` | `fiche2` | `${f2_plan_distribution_ecrit}='oui'` | — | — | — |
| `f2_modes_transport` | `fiche2` | `${f2_consentement}='oui'` | — | — | — |
| `f2_budget_distribution_usd` | `fiche2` | `${f2_consentement}='oui'` | `.>=0` | — | — |
| `f2_budget_distribution_usd_pe` | `fiche2` | `${f2_consentement}='oui'` | — | — | — |
| `f2_nb_ess_non_desservies` | `fiche2` | `${f2_consentement}='oui'` | `.>=0` | — | — |
| `f2_facteur_rang1` | `fiche2` | `${f2_consentement}='oui'` | — | — | — |
| `f2_facteur_rang2` | `fiche2` | `${f2_consentement}='oui'` | `not(${f2_facteur_rang1}) or . != ${f2_facteur_rang1}` | — | — |
| `f2_facteur_rang3` | `fiche2` | `${f2_consentement}='oui'` | `(not(${f2_facteur_rang1}) or . != ${f2_facteur_rang1}) and (not(${f2_facteur_rang2}) or . != ${f2_facteur_rang2})` | — | — |
| `f2_facteur_autre` | `fiche2` | `(${f2_consentement}='oui') and (${f2_facteur_rang1}='autre' or ${f2_facteur_rang2}='autre' or ${f2_facteur_rang3}='autre')` | — | — | — |
| `f2_nb_ess_rupture_1mois_12mois` | `fiche2` | `${f2_consentement}='oui'` | `.>=0` | — | — |
| `f2_pratiques_non_officielles` | `fiche2` | `${f2_consentement}='oui'` | — | — | — |
| `f2_pratiques_type` | `fiche2` | `${f2_pratiques_non_officielles}='oui'` | — | — | — |
| `f2_piste_rang1` | `fiche2` | `${f2_consentement}='oui'` | — | — | — |
| `f2_piste_rang2` | `fiche2` | `${f2_consentement}='oui'` | `not(${f2_piste_rang1}) or . != ${f2_piste_rang1}` | — | — |
| `f2_piste_rang3` | `fiche2` | `${f2_consentement}='oui'` | `(not(${f2_piste_rang1}) or . != ${f2_piste_rang1}) and (not(${f2_piste_rang2}) or . != ${f2_piste_rang2})` | — | — |
| `f2_piste_autre` | `fiche2` | `(${f2_consentement}='oui') and (${f2_piste_rang1}='autre' or ${f2_piste_rang2}='autre' or ${f2_piste_rang3}='autre')` | — | — | — |
| `f2_piste1_qui_agit` | `fiche2` | `${f2_consentement}='oui'` | — | — | — |
| `f2_piste1_financement` | `fiche2` | `${f2_consentement}='oui'` | — | — | — |
| `f2_piste1_calendrier` | `fiche2` | `${f2_consentement}='oui'` | — | — | — |
| `f5_consentement_texte` | `fiche5` | `${type_visite}='transporteur'` | — | — | — |
| `f5_consentement` | `fiche5` | `${type_visite}='transporteur'` | — | — | — |
| `f5_nom_prestataire` | `fiche5` | `${f5_consentement}='oui'` | — | — | — |
| `f5_nom_repondant` | `fiche5` | `${f5_consentement}='oui'` | — | — | — |
| `f5_code_fiche` | `fiche5` | `${f5_consentement}='oui'` | — | — | — |
| `f5_type_moyen` | `fiche5` | `${f5_consentement}='oui'` | — | — | — |
| `f5_type_moyen_autre` | `fiche5` | `${f5_type_moyen}='autre'` | — | — | — |
| `f5_capacite_tonnes` | `fiche5` | `${f5_consentement}='oui'` | `.>=0` | — | — |
| `f5_itin_titre` | `fiche5` | `${f5_consentement}='oui'` | — | — | — |
| `f5_itin_distance_km` | `fiche5 → f5_itin_rep` | — | `.>=0` | — | — |
| `f5_itin_duree_seche_h` | `fiche5 → f5_itin_rep` | — | `.>=0` | — | — |
| `f5_itin_duree_pluies_h` | `fiche5 → f5_itin_rep` | — | `.>=0` | — | — |
| `f5_tournee_charge_kg` | `fiche5` | `${f5_consentement}='oui'` | `.>=0` | — | — |
| `f5_tournee_distance_km` | `fiche5` | `${f5_consentement}='oui'` | `.>=0` | — | — |
| `f5_tournee_duree_h` | `fiche5` | `${f5_consentement}='oui'` | `.>=0` | — | — |
| `f5_tournee_nb_ess_livrees` | `fiche5` | `${f5_consentement}='oui'` | `.>=0` | — | — |
| `f5_tournee_retour_vide` | `fiche5` | `${f5_consentement}='oui'` | — | — | — |
| `f5_couts_titre` | `fiche5` | `${f5_consentement}='oui'` | — | — | — |
| `f5_cout_carburant` | `fiche5` | `${f5_consentement}='oui'` | `.>=0` | — | — |
| `f5_cout_carburant_pe` | `fiche5` | `${f5_consentement}='oui'` | — | — | — |
| `f5_cout_per_diems` | `fiche5` | `${f5_consentement}='oui'` | `.>=0` | — | — |
| `f5_cout_per_diems_pe` | `fiche5` | `${f5_consentement}='oui'` | — | — | — |
| `f5_cout_entretien` | `fiche5` | `${f5_consentement}='oui'` | `.>=0` | — | — |
| `f5_cout_entretien_pe` | `fiche5` | `${f5_consentement}='oui'` | — | — | — |
| `f5_cout_peages_bacs` | `fiche5` | `${f5_consentement}='oui'` | `.>=0` | — | — |
| `f5_cout_peages_bacs_pe` | `fiche5` | `${f5_consentement}='oui'` | — | — | — |
| `f5_cout_autres_frais` | `fiche5` | `${f5_consentement}='oui'` | `.>=0` | — | — |
| `f5_cout_autres_frais_pe` | `fiche5` | `${f5_consentement}='oui'` | — | — | — |
| `f5_cout_tournee_total_usd` | `fiche5` | `${f5_consentement}='oui'` | — | `coalesce(${f5_cout_carburant},0)+coalesce(${f5_cout_per_diems},0)+coalesce(${f5_cout_entretien},0)+coalesce(${f5_cout_peages_bacs},0)+coalesce(${f5_cout_autres_frais},0)` | — |
| `f5_tarif_facture_usd` | `fiche5` | `${f5_consentement}='oui'` | `.>=0` | — | — |
| `f5_tarif_facture_usd_pe` | `fiche5` | `${f5_consentement}='oui'` | — | — | — |
| `f5_nb_tournees_12mois` | `fiche5` | `${f5_consentement}='oui'` | `.>=0` | — | — |
| `f5_obstacle_rang1` | `fiche5` | `${f5_consentement}='oui'` | — | — | — |
| `f5_obstacle_rang2` | `fiche5` | `${f5_consentement}='oui'` | `not(${f5_obstacle_rang1}) or . != ${f5_obstacle_rang1}` | — | — |
| `f5_obstacle_rang3` | `fiche5` | `${f5_consentement}='oui'` | `(not(${f5_obstacle_rang1}) or . != ${f5_obstacle_rang1}) and (not(${f5_obstacle_rang2}) or . != ${f5_obstacle_rang2})` | — | — |
| `f5_obstacle_autre` | `fiche5` | `(${f5_consentement}='oui') and (${f5_obstacle_rang1}='autre' or ${f5_obstacle_rang2}='autre' or ${f5_obstacle_rang3}='autre')` | — | — | — |
| `f5_retard_moyen_jours` | `fiche5` | `${f5_consentement}='oui'` | `.>=0` | — | — |
| `f5_pratiques_non_officielles` | `fiche5` | `${f5_consentement}='oui'` | — | — | — |
| `f5_conditions` | `fiche5` | `${f5_consentement}='oui'` | — | — | — |
| `f5_conditions_autre` | `fiche5` | `(${f5_consentement}='oui') and selected(${f5_conditions},'autre')` | — | — | — |
| `f6_code_troncon` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `f6_ess_desservie_nom` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `f6_ess_desservie_code` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `f6_origine_nom` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `f6_origine_type` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `f6_origine_gps` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `f6_destination_nom` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `f6_destination_type` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `f6_destination_gps` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `f6_distance_km` | `fiche6` | `${type_visite}='troncon'` | `.>=0` | — | — |
| `f6_temps_sec_h` | `fiche6` | `${type_visite}='troncon'` | `.>=0` | — | — |
| `f6_temps_pluies_h` | `fiche6` | `${type_visite}='troncon'` | `.>=0` | — | — |
| `f6_mode` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `f6_etat` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `f6_obstacles` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `f6_obstacles_autre` | `fiche6` | `(${type_visite}='troncon') and selected(${f6_obstacles},'autre')` | — | — | — |
| `f6_origine_mesures` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `f6_zone_trajet_calculee` | `fiche6` | `${type_visite}='troncon'` | — | `if(${f6_temps_sec_h}='', '', if(${f6_temps_sec_h}<2,'moins_2h', if(${f6_temps_sec_h}<=5,'2_5h','plus_5h')))` | — |
| `f6_cat_titre` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `cat_dist_bcz_cs_km` | `fiche6` | `${type_visite}='troncon'` | `.>=0 and .<=400` | — | — |
| `cat_etat_route` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `cat_securite_oui_non` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `cat_obstacle_geo_oui_non` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `cat_pts_distance` | `fiche6` | `${type_visite}='troncon'` | — | `if(${cat_dist_bcz_cs_km}='' or ${cat_dist_bcz_cs_km}=0,'', if(${cat_dist_bcz_cs_km}<11,5, if(${cat_dist_bcz_cs_km}<51,20,40)))` | — |
| `cat_pts_route` | `fiche6` | `${type_visite}='troncon'` | — | `if(${cat_etat_route}='bon',5, if(${cat_etat_route}='moyen',15, if(${cat_etat_route}='mauvais',30,'')))` | — |
| `cat_pts_securite` | `fiche6` | `${type_visite}='troncon'` | — | `if(${cat_securite_oui_non}='oui',1, if(${cat_securite_oui_non}='non',10,''))` | — |
| `cat_pts_obstacle` | `fiche6` | `${type_visite}='troncon'` | — | `if(${cat_obstacle_geo_oui_non}='oui',20, if(${cat_obstacle_geo_oui_non}='non',1,''))` | — |
| `cat_total_points` | `fiche6` | `${type_visite}='troncon'` | — | `if(coalesce(${cat_pts_distance},0)+coalesce(${cat_pts_route},0)+coalesce(${cat_pts_securite},0)+coalesce(${cat_pts_obstacle},0)=0,'', coalesce(${cat_pts_distance},0)+coalesce(${cat_pts_route},0)+coalesce(${cat_pts_securite},0)+coalesce(${cat_pts_obstacle},0))` | — |
| `cat_categorie` | `fiche6` | `${type_visite}='troncon'` | — | `if(${cat_total_points}='', '', if(${cat_total_points}<31,'A', if(${cat_total_points}<61,'B','C')))` | — |
| `cat_montant` | `fiche6` | `${type_visite}='troncon'` | — | `if(${cat_categorie}='A',5, if(${cat_categorie}='B',20, if(${cat_categorie}='C',30,'')))` | — |
| `cat_observation` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `f6_trans_titre` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `trans_moyens` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `trans_moyen_autre` | `fiche6` | `(${type_visite}='troncon') and selected(${trans_moyens},'autre')` | — | — | — |
| `trans_duree_voyage_h` | `fiche6` | `${type_visite}='troncon'` | `.>=0` | — | — |
| `trans_observation` | `fiche6` | `${type_visite}='troncon'` | — | — | — |
| `f7_structure` | `fiche7` | `${type_visite}='cout_acquisition'` | — | — | — |
| `f7_nom_fonction_repondant` | `fiche7` | `${type_visite}='cout_acquisition'` | — | — | — |
| `f7_periode_couverte` | `fiche7` | `${type_visite}='cout_acquisition'` | — | — | — |
| `f7_code_fiche` | `fiche7` | `${type_visite}='cout_acquisition'` | — | — | — |
| `f7_titre_rep` | `fiche7` | `${type_visite}='cout_acquisition'` | — | — | — |
| `f7_voie_autre` | `fiche7 → f7_lignes_rep` | `${f7_voie_entree}='autre'` | — | — | — |
| `f7_quantite` | `fiche7 → f7_lignes_rep` | — | `.>=0` | — | — |
| `f7_poids_kg` | `fiche7 → f7_lignes_rep` | — | `.>0` | — | — |
| `f7_prix_achat_usd` | `fiche7 → f7_lignes_rep` | — | `.>=0` | — | — |
| `f7_fret_international_usd` | `fiche7 → f7_lignes_rep` | — | `.>=0` | — | — |
| `f7_assurance_usd` | `fiche7 → f7_lignes_rep` | — | `.>=0` | — | — |
| `f7_dedouanement_taxes_usd` | `fiche7 → f7_lignes_rep` | — | `.>=0` | — | — |
| `f7_transport_national_usd` | `fiche7 → f7_lignes_rep` | — | `.>=0` | — | — |
| `f7_cout_rendu_total_usd` | `fiche7 → f7_lignes_rep` | — | — | `coalesce(${f7_prix_achat_usd},0)+coalesce(${f7_fret_international_usd},0)+coalesce(${f7_assurance_usd},0)+coalesce(${f7_dedouanement_taxes_usd},0)+coalesce(${f7_transport_national_usd},0)` | — |
| `f7_cout_par_kg_usd` | `fiche7 → f7_lignes_rep` | — | — | `if(${f7_poids_kg}>0, ${f7_cout_rendu_total_usd} div ${f7_poids_kg}, '')` | — |
| `f7_cout_par_tonne_usd` | `fiche7 → f7_lignes_rep` | — | — | `if(${f7_poids_kg}>0, ${f7_cout_rendu_total_usd} div ${f7_poids_kg}*1000, '')` | — |
| `f7_part_prix_achat_pct` | `fiche7 → f7_lignes_rep` | — | — | `if(${f7_cout_rendu_total_usd}>0, coalesce(${f7_prix_achat_usd},0) div ${f7_cout_rendu_total_usd}*100, '')` | — |
| `f7_part_fret_international_pct` | `fiche7 → f7_lignes_rep` | — | — | `if(${f7_cout_rendu_total_usd}>0, coalesce(${f7_fret_international_usd},0) div ${f7_cout_rendu_total_usd}*100, '')` | — |
| `f7_part_assurance_pct` | `fiche7 → f7_lignes_rep` | — | — | `if(${f7_cout_rendu_total_usd}>0, coalesce(${f7_assurance_usd},0) div ${f7_cout_rendu_total_usd}*100, '')` | — |
| `f7_part_dedouanement_taxes_pct` | `fiche7 → f7_lignes_rep` | — | — | `if(${f7_cout_rendu_total_usd}>0, coalesce(${f7_dedouanement_taxes_usd},0) div ${f7_cout_rendu_total_usd}*100, '')` | — |
| `f7_part_transport_national_pct` | `fiche7 → f7_lignes_rep` | — | — | `if(${f7_cout_rendu_total_usd}>0, coalesce(${f7_transport_national_usd},0) div ${f7_cout_rendu_total_usd}*100, '')` | — |
| `f8_consentement_texte` | `fiche8` | `${type_visite}='entretien'` | — | — | — |
| `f8_consentement` | `fiche8` | `${type_visite}='entretien'` | — | — | — |
| `f8_accord_audio` | `fiche8` | `${f8_consentement}='oui'` | — | — | — |
| `f8_code_entretien` | `fiche8` | `${f8_consentement}='oui'` | — | — | — |
| `f8_fonction_repondant` | `fiche8` | `${f8_consentement}='oui'` | — | — | — |
| `f8_langue_entretien` | `fiche8` | `${f8_consentement}='oui'` | — | — | — |
| `f8_categorie` | `fiche8` | `${f8_consentement}='oui'` | — | — | — |
| `f8_nom_repondant` | `fiche8` | `${f8_consentement}='oui'` | — | — | — |
| `f8_q81_arrivee_produits` | `fiche8` | `${f8_consentement}='oui'` | — | — | — |
| `f8_q82_blocages` | `fiche8` | `${f8_consentement}='oui'` | — | — | — |
| `f8_q83_priorite_changement` | `fiche8` | `${f8_consentement}='oui'` | — | — | — |
| `f8_q84_dps_organisation` | `fiche8` | `(${f8_consentement}='oui') and ${f8_categorie}='gestionnaire_dps'` | — | — | — |
| `f8_q85_dps_moyens` | `fiche8` | `(${f8_consentement}='oui') and ${f8_categorie}='gestionnaire_dps'` | — | — | — |
| `f8_q86_cdr_livrer_plus` | `fiche8` | `(${f8_consentement}='oui') and ${f8_categorie}='responsable_cdr'` | — | — | — |
| `f8_q87_cdr_effet_couts` | `fiche8` | `(${f8_consentement}='oui') and ${f8_categorie}='responsable_cdr'` | — | — | — |
| `f8_q88_evg_choix` | `fiche8` | `(${f8_consentement}='oui') and ${f8_categorie}='pharmacien_evg'` | — | — | — |
| `f8_q89_evg_mutualiser` | `fiche8` | `(${f8_consentement}='oui') and ${f8_categorie}='pharmacien_evg'` | — | — | — |
| `f8_q810_comite_ruptures` | `fiche8` | `(${f8_consentement}='oui') and ${f8_categorie}='president_comite_sante'` | — | — | — |
| `f8_q811_comite_paiement` | `fiche8` | `(${f8_consentement}='oui') and ${f8_categorie}='president_comite_sante'` | — | — | — |
| `f8_q812_transp_conditions` | `fiche8` | `(${f8_consentement}='oui') and ${f8_categorie}='transporteur'` | — | — | — |
| `f8_q813_transp_mode` | `fiche8` | `(${f8_consentement}='oui') and ${f8_categorie}='transporteur'` | — | — | — |
| `f8_q814_nat_reformes` | `fiche8` | `(${f8_consentement}='oui') and ${f8_categorie}='niveau_national'` | — | — | — |
| `f8_q815_nat_variation_couts` | `fiche8` | `(${f8_consentement}='oui') and ${f8_categorie}='niveau_national'` | — | — | — |
| `f8_q816_nat_financement` | `fiche8` | `(${f8_consentement}='oui') and ${f8_categorie}='niveau_national'` | — | — | — |
| `f8_remarques_enqueteur` | `fiche8` | `${f8_consentement}='oui'` | — | — | — |
| `statut_site_nom` | `cloture` | `${statut_visite}!='realisee'` | — | — | — |
| `statut_code_site` | `cloture` | `${statut_visite}!='realisee'` | — | — | — |
| `statut_raison_detail` | `cloture` | `${statut_visite}!='realisee'` | — | — | — |
| `statut_remplacement_code` | `cloture` | `${statut_visite}='remplace'` | — | — | — |

### Champs obligatoires

| Champ | Libellé |
|---|---|
| `type_visite` | Quelle fiche terrain allez-vous remplir ? |
| `date_visite` | Date de la visite / de l'entretien |
| `enqueteur_nom` | Nom de l'enquêteur |
| `dps` | DPS (ou niveau national) |
| `f1_consentement` | Le répondant accepte de participer |
| `f1_type_etab` | 1. Type d'établissement |
| `f1_nom_etab` | Nom de l'établissement |
| `f2_consentement` | Le répondant accepte de participer |
| `f5_consentement` | Le répondant accepte de participer |
| `f5_nom_prestataire` | Nom du prestataire |
| `f6_code_troncon` | Code du tronçon |
| `f7_structure` | Structure (UNFPA RDC / ANAMED / transitaire…) |
| `f7_poids_kg` | Poids (kg) — OBLIGATOIRE |
| `f8_consentement` | Le répondant accepte de participer |
| `f8_categorie` | Catégorie interrogée |
| `statut_visite` | La visite / l'entretien a-t-il pu être réalisé ? |

## 5. Listes de choix

33 listes, 403 modalités. La colonne `dps` porte l'attribut de cascade utilisé par `choice_filter` pour n'afficher que les zones de la province choisie.

### `type_visite` — 7 modalités

Utilisée par : `type_visite`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `etablissement_ess` | Établissement ESS (Fiches 1 + 4) | ESS facility (Forms 1 + 4) | — |
| `etablissement_entrepot` | Entrepôt / CDR / EVG / officine (Fiches 1 + 3) | Warehouse / CDR / EVG / pharmacy (Forms 1 + 3) | — |
| `dps` | DPS (Fiche 2) | Provincial Health Division (Form 2) | — |
| `transporteur` | Transporteur (Fiche 5) | Transporter (Form 5) | — |
| `troncon` | Tronçon (Fiche 6) | Road segment (Form 6) | — |
| `cout_acquisition` | Coût d'acquisition (Fiche 7) | Acquisition cost (Form 7) | — |
| `entretien` | Entretien (Fiche 8) | Interview (Form 8) | — |

### `oui_non` — 2 modalités

Utilisée par : `f1_consentement`, `f1_activite_12mois`, `f1_photo_accord_info`, `f3_obs_rayonnage_palettes`, `f3_obs_temperature_thermometre`, `f3_obs_absence_humidite`, `f3_obs_absence_nuisibles`, `f3_obs_local_ferme_cle`, `f3_obs_extincteur`, `f3_obs_fiches_stock_jour`, `f3_obs_tri_peremption`, `f4_prod_offert`, `f4_prod_disponible_jour`, `f4_obs_rayonnage_palettes`, `f4_obs_temperature_refrigerateur`, `f4_obs_absence_humidite`, `f4_obs_absence_nuisibles`, `f4_obs_acces_stock_controle`, `f4_obs_fiches_stock_jour`, `f2_consentement`, `f2_plan_distribution_ecrit`, `f5_consentement`, `f5_tournee_retour_vide`, `cat_securite_oui_non`, `cat_obstacle_geo_oui_non`, `f8_consentement`, `f8_accord_audio`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `oui` | Oui | Yes | — |
| `non` | Non | No | — |

### `oui_non_nsp` — 4 modalités

Utilisée par : `f4_pratiques_non_officielles`, `f2_liste_ref_ess_avec_gps`, `f2_pratiques_non_officielles`, `f5_pratiques_non_officielles`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `oui` | Oui | Yes | — |
| `non` | Non | No | — |
| `nsp` | Ne sait pas (NSP) | Don't know (DK) | — |
| `rf` | Refus (RF) | Refusal | — |

### `pe_source` — 2 modalités

Utilisée par : `f3_valeur_stock_pe`, `f3_perte_pe`, `f3_cout_loyer_pe`, `f3_cout_energie_pe`, `f3_cout_salaires_pe`, `f3_cout_manutention_pe`, `f3_cout_securite_assurance_pe`, `f3_tournee_cout_usd_pe`, `f4_cout_dernier_ramassage_usd_pe`, `f4_valeur_perimes_abimes_usd_pe`, `f2_budget_distribution_usd_pe`, `f5_cout_carburant_pe`, `f5_cout_per_diems_pe`, `f5_cout_entretien_pe`, `f5_cout_peages_bacs_pe`, `f5_cout_autres_frais_pe`, `f5_tarif_facture_usd_pe`, `f7_piece_ou_estimation`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `p` | P — Pièce vue (facture, registre, reçu) | P — Document seen | — |
| `e` | E — Estimation du répondant | E — Respondent estimate | — |

### `statut_etab` — 3 modalités

Utilisée par : `f1_statut`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `public` | Public | Public | — |
| `prive` | Privé | Private | — |
| `confessionnel` | Confessionnel | Faith-based | — |

### `type_etab` — 6 modalités

Utilisée par : `f1_type_etab`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `porte_entree` | Porte d'entrée | Entry point | — |
| `entrepot_central` | Entrepôt central | Central warehouse | — |
| `cdr` | CDR | CDR | — |
| `evg` | EVG | EVG | — |
| `officine` | Officine | Pharmacy | — |
| `ess` | ESS | Health facility (ESS) | — |

### `type_etab_troncon` — 8 modalités

Utilisée par : `f1_source_type`, `f2_map_source_type`, `f6_origine_type`, `f6_destination_type`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `porte_entree` | Porte d'entrée | Entry point | — |
| `entrepot_central` | Entrepôt central | Central warehouse | — |
| `cdr` | CDR | CDR | — |
| `evg` | EVG | EVG | — |
| `officine` | Officine | Pharmacy | — |
| `bcz` | BCZ (Bureau de zone de santé) | Health Zone Office (BCZ) | — |
| `ess` | ESS | Health facility (ESS) | — |
| `autre` | Autre | Other | — |

### `mode_arrivee` — 3 modalités

Utilisée par : `f1_mode_arrivee`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `livres_fournisseur` | Livrés par le fournisseur | Delivered by supplier | — |
| `enleves_etab` | Enlevés par l'établissement / l'ESS | Collected by the facility | — |
| `les_deux` | Les deux | Both | — |

### `chaine_froid` — 4 modalités

Utilisée par : `f1_chaine_froid`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `chambre_froide` | Chambre froide fonctionnelle | Functional cold room | — |
| `refrigerateurs` | Réfrigérateurs fonctionnels | Functional refrigerators | — |
| `equipement_panne` | Équipement en panne | Equipment broken down | — |
| `aucun` | Aucun équipement | No equipment | — |

### `source_energie` — 4 modalités

Utilisée par : `f1_source_energie`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `reseau` | Réseau électrique | Power grid | — |
| `groupe` | Groupe électrogène | Generator | — |
| `solaire` | Solaire | Solar | — |
| `aucune` | Aucune | None | — |

### `zone_traj` — 3 modalités

Utilisée par : `f4_zone_prevue_echantillonnage`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `moins_2h` | Moins de 2 h | Less than 2 h | — |
| `2_5h` | 2 à 5 h | 2 to 5 h | — |
| `plus_5h` | Plus de 5 h | More than 5 h | — |

### `frequence` — 4 modalités

Utilisée par : `f3_frequence_livraison`, `f4_frequence`, `f2_frequence_plan`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `mensuelle` | Mensuelle | Monthly | — |
| `trimestrielle` | Trimestrielle | Quarterly | — |
| `a_la_demande` | À la demande | On demand | — |
| `autre` | Autre | Other | — |

### `acteur_transport` — 5 modalités

Utilisée par : `f2_qui_transporte_ess`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `dps` | DPS | DPS | — |
| `cdr_evg` | CDR ou EVG | CDR or EVG | — |
| `prestataire_prive` | Prestataire privé | Private provider | — |
| `ess_meme` | ESS elles-mêmes | Facilities themselves | — |
| `autre` | Autre | Other | — |

### `qui_transporte` — 4 modalités

Utilisée par : `f3_qui_transporte`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `etab_lui_meme` | L'établissement lui-même | The facility itself | — |
| `prestataire` | Prestataire | Provider | — |
| `client_cherche` | Le client vient chercher | Client collects | — |
| `autre` | Autre | Other | — |

### `mode_arrivee_zs` — 2 modalités

Utilisée par : `f2_map_mode`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `e_enleve` | E — Les ESS vont chercher | E — Facilities collect | — |
| `l_livre` | L — Les ESS sont livrées | L — Facilities are delivered to | — |

### `mode_troncon` — 4 modalités

Utilisée par : `f6_mode`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `route` | Route | Road | — |
| `piste` | Piste | Track | — |
| `voie_fluviale` | Voie fluviale | Riverway | — |
| `aerien` | Aérien | Air | — |

### `etat_troncon` — 4 modalités

Utilisée par : `f6_etat`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `bon` | Bon | Good | — |
| `moyen` | Moyen | Fair | — |
| `mauvais` | Mauvais | Poor | — |
| `impraticable` | Impraticable une partie de l'année | Impassable part of the year | — |

### `etat_route_cat` — 3 modalités

Utilisée par : `cat_etat_route`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `bon` | Bon | Good | — |
| `moyen` | Moyen | Fair | — |
| `mauvais` | Mauvais | Poor | — |

### `voie_entree` — 4 modalités

Utilisée par : `f7_voie_entree`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `port_matadi` | Port de Matadi | Port of Matadi | — |
| `frontiere_terrestre` | Frontière terrestre | Land border | — |
| `aeroport` | Aéroport | Airport | — |
| `autre` | Autre | Other | — |

### `categorie_entretien` — 6 modalités

Utilisée par : `f8_categorie`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `gestionnaire_dps` | Gestionnaire de DPS | DPS manager | — |
| `responsable_cdr` | Responsable de CDR | CDR manager | — |
| `pharmacien_evg` | Pharmacien ou responsable d'EVG | Pharmacist / EVG manager | — |
| `president_comite_sante` | Président de comité de santé | Health committee chair | — |
| `transporteur` | Transporteur | Transporter | — |
| `niveau_national` | Niveau national (PNSR, UNFPA, Secrétariat Général, direction de la pharmacie) | National level | — |

### `statut_visite` — 6 modalités

Utilisée par : `statut_visite`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `realisee` | Visite / entretien réalisé | Visit / interview completed | — |
| `etablissement_ferme` | Établissement fermé | Facility closed | — |
| `inaccessible` | Site inaccessible | Site inaccessible | — |
| `refus_repondant` | Refus du répondant | Respondent refusal | — |
| `repondant_absent` | Répondant absent | Respondent absent | — |
| `remplace` | Remplacé dans la même strate | Replaced within same stratum | — |

### `produits_traceurs` — 8 modalités

Utilisée par : `f1_produits_geres`, `f3_prod_produit`, `f4_prod_produit`, `f7_produit`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `contraceptifs_oraux` | Contraceptifs oraux | Oral contraceptives | — |
| `contraceptifs_injectables` | Contraceptifs injectables | Injectable contraceptives | — |
| `implants` | Implants | Implants | — |
| `diu` | DIU | IUD | — |
| `preservatifs` | Préservatifs | Condoms | — |
| `ocytocine` | Ocytocine | Oxytocin | — |
| `sulfate_magnesium` | Sulfate de magnésium | Magnesium sulfate | — |
| `misoprostol` | Misoprostol | Misoprostol | — |

### `facteurs_retard` — 8 modalités

Utilisée par : `f3_difficulte_rang1`, `f3_difficulte_rang2`, `f3_difficulte_rang3`, `f4_cause_rang1`, `f4_cause_rang2`, `f4_cause_rang3`, `f2_facteur_rang1`, `f2_facteur_rang2`, `f2_facteur_rang3`, `f5_obstacle_rang1`, `f5_obstacle_rang2`, `f5_obstacle_rang3`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `etat_routes` | État des routes | Road condition | — |
| `saison_pluies` | Saison des pluies | Rainy season | — |
| `enclavement` | Enclavement | Remoteness / enclavement | — |
| `manque_carburant_vehicules` | Manque de carburant ou de véhicules | Fuel / vehicle shortage | — |
| `insuffisance_budget` | Insuffisance de budget | Insufficient budget | — |
| `insecurite` | Insécurité | Insecurity | — |
| `pratiques_informelles` | Pratiques informelles (paiements non officiels) | Informal practices (unofficial payments) | — |
| `autre` | Autre | Other | — |

### `pistes_amelioration` — 7 modalités

Utilisée par : `f3_piste_rang1`, `f3_piste_rang2`, `f3_piste_rang3`, `f4_piste_rang1`, `f4_piste_rang2`, `f4_piste_rang3`, `f2_piste_rang1`, `f2_piste_rang2`, `f2_piste_rang3`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `rapprocher_stock` | Rapprocher le stock (nouvel entrepôt ou relais) | Bring stock closer (new warehouse/relay) | — |
| `regrouper_livraisons` | Regrouper les livraisons avec d'autres acteurs | Pool deliveries with others | — |
| `changer_mode` | Changer de mode de transport | Change transport mode | — |
| `livrer_plus_souvent` | Livrer plus souvent | Deliver more often | — |
| `augmenter_budget` | Augmenter le budget transport ou carburant | Increase transport/fuel budget | — |
| `mieux_planifier` | Mieux planifier les commandes | Better order planning | — |
| `autre` | Autre | Other | — |

### `modes_transport` — 10 modalités

Utilisée par : `f2_modes_transport`, `trans_moyens`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `camion` | Camion | Truck | — |
| `moto` | Moto | Motorbike | — |
| `vehicule_4x4` | Véhicule 4x4 | 4x4 vehicle | — |
| `velo` | Vélo | Bicycle | — |
| `pirogue` | Pirogue | Canoe | — |
| `bateau` | Bateau | Boat | — |
| `train` | Train | Train | — |
| `avion` | Avion | Plane | — |
| `portage` | Portage | Porterage | — |
| `autre` | Autre | Other | — |

### `obstacles_troncon` — 5 modalités

Utilisée par : `f6_obstacles`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `bac` | Bac | Ferry | — |
| `pont_defectueux` | Pont défectueux | Defective bridge | — |
| `barrieres` | Barrières | Barriers | — |
| `boue` | Boue | Mud | — |
| `autre` | Autre | Other | — |

### `origine_mesures` — 3 modalités

Utilisée par : `f6_origine_mesures`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `trace_gps` | Trace GPS | GPS track | — |
| `chauffeur_transporteur` | Chauffeur ou transporteur | Driver / transporter | — |
| `estimation_enqueteur` | Estimation de l'enquêteur | Enumerator estimate | — |

### `type_moyen_f5` — 6 modalités

Utilisée par : `f5_type_moyen`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `camion` | Camion | Truck | — |
| `moto` | Moto | Motorbike | — |
| `bateau` | Bateau | Boat | — |
| `pirogue` | Pirogue | Canoe | — |
| `avion` | Avion | Plane | — |
| `autre` | Autre | Other | — |

### `conditions_livraison` — 7 modalités

Utilisée par : `f5_conditions`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `meilleures_routes` | Meilleures routes | Better roads | — |
| `paiement_plus_rapide` | Paiement plus rapide | Faster payment | — |
| `charges_regroupees` | Charges plus grandes ou regroupées | Larger / pooled loads | — |
| `plus_securite` | Plus de sécurité | More security | — |
| `autre_mode` | Autre mode de transport | Another transport mode | — |
| `contrat_regulier` | Contrat régulier | Regular contract | — |
| `autre` | Autre | Other | — |

### `dps` — 10 modalités

Utilisée par : `dps`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `hk` | Haut-Katanga | Haut-Katanga | — |
| `mn` | Maniema | Maniema | — |
| `kr` | Kasaï Central | Kasaï Central | — |
| `ke` | Kasaï Oriental | Kasaï Oriental | — |
| `it` | Ituri | Ituri | — |
| `kc` | Kongo Central | Kongo Central | — |
| `tp` | Tshopo | Tshopo | — |
| `kn` | Kinshasa | Kinshasa | — |
| `kl` | Kwilu | Kwilu | — |
| `national` | Niveau national | National level | — |

### `causes_pertes` — 4 modalités

Utilisée par : `f3_perte_cause`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `peremption` | Péremption | Expiry | — |
| `chaleur_humidite` | Chaleur ou humidité | Heat or humidity | — |
| `vol_casse` | Vol ou casse | Theft or breakage | — |
| `autre` | Autre | Other | — |

### `modes_transport_f4` — 8 modalités

Utilisée par : `f4_moyen_transport`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `camion` | Camion | Truck | — |
| `moto` | Moto | Motorbike | — |
| `vehicule_4x4` | Véhicule 4x4 | 4x4 vehicle | — |
| `pirogue` | Pirogue | Canoe | — |
| `bateau` | Bateau | Boat | — |
| `avion` | Avion | Plane | — |
| `portage` | Portage | Porterage | — |
| `autre` | Autre | Other | — |

### `zone_sante` — 239 modalités

Utilisée par : `zone_sante`, `f2_map_zs`.

| Code | Libellé FR | Libellé EN | `dps` |
|---|---|---|---|
| `hk_kafubu` | Kafubu | Kafubu | hk |
| `hk_kamalondo` | Kamalondo | Kamalondo | hk |
| `hk_kambove` | Kambove | Kambove | hk |
| `hk_kampemba` | Kampemba | Kampemba | hk |
| `hk_kapolowe` | Kapolowe | Kapolowe | hk |
| `hk_kasenga` | Kasenga | Kasenga | hk |
| `hk_kashobwe` | Kashobwe | Kashobwe | hk |
| `hk_katuba` | Katuba | Katuba | hk |
| `hk_kenya` | Kenya | Kenya | hk |
| `hk_kikula` | Kikula | Kikula | hk |
| `hk_kilela_balanda` | Kilela Balanda | Kilela Balanda | hk |
| `hk_kilwa` | Kilwa | Kilwa | hk |
| `hk_kipushi` | Kipushi | Kipushi | hk |
| `hk_kisanga` | Kisanga | Kisanga | hk |
| `hk_kowe` | Kowe | Kowe | hk |
| `hk_likasi` | Likasi | Likasi | hk |
| `hk_lubumbashi` | Lubumbashi | Lubumbashi | hk |
| `hk_lukafu` | Lukafu | Lukafu | hk |
| `hk_mitwaba` | Mitwaba | Mitwaba | hk |
| `hk_mufunga_sampwe` | Mufunga Sampwe | Mufunga Sampwe | hk |
| `hk_mumbunda` | Mumbunda | Mumbunda | hk |
| `hk_panda` | Panda | Panda | hk |
| `hk_pweto` | Pweto | Pweto | hk |
| `hk_ruashi` | Ruashi | Ruashi | hk |
| `hk_sakania` | Sakania | Sakania | hk |
| `hk_tshamilemba` | Tshamilemba | Tshamilemba | hk |
| `hk_vangu` | Vangu | Vangu | hk |
| `it_adi` | Adi | Adi | it |
| `it_adja` | Adja | Adja | it |
| `it_angumu` | Angumu | Angumu | it |
| `it_ariwara` | Ariwara | Ariwara | it |
| `it_aru` | Aru | Aru | it |
| `it_aungba` | Aungba | Aungba | it |
| `it_bambu` | Bambu | Bambu | it |
| `it_biringi` | Biringi | Biringi | it |
| `it_boga` | Boga | Boga | it |
| `it_bunia` | Bunia | Bunia | it |
| `it_damas` | Damas | Damas | it |
| `it_drodro` | Drodro | Drodro | it |
| `it_fataki` | Fataki | Fataki | it |
| `it_gety` | Gety | Gety | it |
| `it_jiba` | Jiba | Jiba | it |
| `it_kambala` | Kambala | Kambala | it |
| `it_kilo` | Kilo | Kilo | it |
| `it_komanda` | Komanda | Komanda | it |
| `it_laybo` | Laybo | Laybo | it |
| `it_linga` | Linga | Linga | it |
| `it_lita` | Lita | Lita | it |
| `it_logo` | Logo | Logo | it |
| `it_lolwa` | Lolwa | Lolwa | it |
| `it_mahagi` | Mahagi | Mahagi | it |
| `it_mambasa` | Mambasa | Mambasa | it |
| `it_mandima` | Mandima | Mandima | it |
| `it_mangala` | Mangala | Mangala | it |
| `it_mongbwalu` | Mongbwalu | Mongbwalu | it |
| `it_nia_nia` | Nia Nia | Nia Nia | it |
| `it_nizi` | Nizi | Nizi | it |
| `it_nyankunde` | Nyankunde | Nyankunde | it |
| `it_nyarambe` | Nyarambe | Nyarambe | it |
| `it_rethy` | Rethy | Rethy | it |
| `it_rimba` | Rimba | Rimba | it |
| `it_rwampara` | Rwampara | Rwampara | it |
| `it_tchomia` | Tchomia | Tchomia | it |
| `kc_boko_kivulu` | Boko Kivulu | Boko Kivulu | kc |
| `kc_boma_bungu` | Boma Bungu | Boma Bungu | kc |
| `kc_boma` | Boma | Boma | kc |
| `kc_gombe_matadi` | Gombe Matadi | Gombe Matadi | kc |
| `kc_inga` | Inga | Inga | kc |
| `kc_kangu` | Kangu | Kangu | kc |
| `kc_kibunzi` | Kibunzi | Kibunzi | kc |
| `kc_kimpangu` | Kimpangu | Kimpangu | kc |
| `kc_kimpese` | Kimpese | Kimpese | kc |
| `kc_kimvula` | Kimvula | Kimvula | kc |
| `kc_kinkonzi` | Kinkonzi | Kinkonzi | kc |
| `kc_kisantu` | Kisantu | Kisantu | kc |
| `kc_kitona` | Kitona | Kitona | kc |
| `kc_kizu` | Kizu | Kizu | kc |
| `kc_kuimba` | Kuimba | Kuimba | kc |
| `kc_kwilu_ngongo` | Kwilu Ngongo | Kwilu Ngongo | kc |
| `kc_lukula` | Lukula | Lukula | kc |
| `kc_luozi` | Luozi | Luozi | kc |
| `kc_mangembo` | Mangembo | Mangembo | kc |
| `kc_massa` | Massa | Massa | kc |
| `kc_matadi` | Matadi | Matadi | kc |
| `kc_mbanza_ngungu` | Mbanza Ngungu | Mbanza Ngungu | kc |
| `kc_muanda` | Muanda | Muanda | kc |
| `kc_ngidinga` | Ngidinga | Ngidinga | kc |
| `kc_nselo` | Nselo | Nselo | kc |
| `kc_nsona_mpangu` | Nsona Mpangu | Nsona Mpangu | kc |
| `kc_nzanza` | Nzanza | Nzanza | kc |
| `kc_seke_banza` | Seke Banza | Seke Banza | kc |
| `kc_sona_bata` | Sona Bata | Sona Bata | kc |
| `kc_tshela` | Tshela | Tshela | kc |
| `kc_vaku` | Vaku | Vaku | kc |
| `ke_bibanga` | Bibanga | Bibanga | ke |
| `ke_bipemba` | Bipemba | Bipemba | ke |
| `ke_bonzola` | Bonzola | Bonzola | ke |
| `ke_cilundu` | Cilundu | Cilundu | ke |
| `ke_citenge` | Citenge | Citenge | ke |
| `ke_dibindi` | Dibindi | Dibindi | ke |
| `ke_diulu` | Diulu | Diulu | ke |
| `ke_kabeya_kamwanga` | Kabeya Kamwanga | Kabeya Kamwanga | ke |
| `ke_kansele` | Kansele | Kansele | ke |
| `ke_kasansa` | Kasansa | Kasansa | ke |
| `ke_lubilanji` | Lubilanji | Lubilanji | ke |
| `ke_lukelenge` | Lukelenge | Lukelenge | ke |
| `ke_miabi` | Miabi | Miabi | ke |
| `ke_mpokolo` | Mpokolo | Mpokolo | ke |
| `ke_mukumbi` | Mukumbi | Mukumbi | ke |
| `ke_muya` | Muya | Muya | ke |
| `ke_nzaba` | Nzaba | Nzaba | ke |
| `ke_tshilenge` | Tshilenge | Tshilenge | ke |
| `ke_tshishimbi` | Tshishimbi | Tshishimbi | ke |
| `kl_bagata` | Bagata | Bagata | kl |
| `kl_bandundu` | Bandundu | Bandundu | kl |
| `kl_bulungu` | Bulungu | Bulungu | kl |
| `kl_djuma` | Djuma | Djuma | kl |
| `kl_gungu` | Gungu | Gungu | kl |
| `kl_idiofa` | Idiofa | Idiofa | kl |
| `kl_ipamu` | Ipamu | Ipamu | kl |
| `kl_kikongo` | Kikongo | Kikongo | kl |
| `kl_kikwit_nord` | Kikwit Nord | Kikwit Nord | kl |
| `kl_kikwit_sud` | Kikwit Sud | Kikwit Sud | kl |
| `kl_kimputu` | Kimputu | Kimputu | kl |
| `kl_kingandu` | Kingandu | Kingandu | kl |
| `kl_koshibanda` | Koshibanda | Koshibanda | kl |
| `kl_lusanga` | Lusanga | Lusanga | kl |
| `kl_masi_manimba` | Masi Manimba | Masi Manimba | kl |
| `kl_moanza` | Moanza | Moanza | kl |
| `kl_mokala` | Mokala | Mokala | kl |
| `kl_mosango` | Mosango | Mosango | kl |
| `kl_mukedi` | Mukedi | Mukedi | kl |
| `kl_mungindu` | Mungindu | Mungindu | kl |
| `kl_pay_kongila` | Pay Kongila | Pay Kongila | kl |
| `kl_sia` | Sia | Sia | kl |
| `kl_vanga` | Vanga | Vanga | kl |
| `kl_yasa_bonga` | Yasa Bonga | Yasa Bonga | kl |
| `kn_bandalungwa` | Bandalungwa | Bandalungwa | kn |
| `kn_barumbu` | Barumbu | Barumbu | kn |
| `kn_binza_meteo` | Binza Meteo | Binza Meteo | kn |
| `kn_binza_ozone` | Binza Ozone | Binza Ozone | kn |
| `kn_biyela` | Biyela | Biyela | kn |
| `kn_bumbu` | Bumbu | Bumbu | kn |
| `kn_gombe` | Gombe | Gombe | kn |
| `kn_kalamu_1` | Kalamu 1 | Kalamu 1 | kn |
| `kn_kalamu_2` | Kalamu 2 | Kalamu 2 | kn |
| `kn_kasa_vubu` | Kasa Vubu | Kasa Vubu | kn |
| `kn_kikimi` | Kikimi | Kikimi | kn |
| `kn_kimbanseke` | Kimbanseke | Kimbanseke | kn |
| `kn_kingabwa` | Kingabwa | Kingabwa | kn |
| `kn_kingasani` | Kingasani | Kingasani | kn |
| `kn_kinshasa` | Kinshasa | Kinshasa | kn |
| `kn_kintambo` | Kintambo | Kintambo | kn |
| `kn_kisenso` | Kisenso | Kisenso | kn |
| `kn_kokolo` | Kokolo | Kokolo | kn |
| `kn_lemba` | Lemba | Lemba | kn |
| `kn_limete` | Limete | Limete | kn |
| `kn_lingwala` | Lingwala | Lingwala | kn |
| `kn_makala` | Makala | Makala | kn |
| `kn_maluku_1` | Maluku 1 | Maluku 1 | kn |
| `kn_maluku_2` | Maluku 2 | Maluku 2 | kn |
| `kn_masina_1` | Masina 1 | Masina 1 | kn |
| `kn_masina_2` | Masina 2 | Masina 2 | kn |
| `kn_matete` | Matete | Matete | kn |
| `kn_mont_ngafula_1` | Mont Ngafula 1 | Mont Ngafula 1 | kn |
| `kn_mont_ngafula_2` | Mont Ngafula 2 | Mont Ngafula 2 | kn |
| `kn_ndjili` | Ndjili | Ndjili | kn |
| `kn_ngaba` | Ngaba | Ngaba | kn |
| `kn_ngiri_ngiri` | Ngiri Ngiri | Ngiri Ngiri | kn |
| `kn_nsele` | Nsele | Nsele | kn |
| `kn_police` | Police | Police | kn |
| `kn_selembao` | Selembao | Selembao | kn |
| `kr_bena_leka` | Bena Leka | Bena Leka | kr |
| `kr_bena_tshadi` | Bena Tshadi | Bena Tshadi | kr |
| `kr_bilomba` | Bilomba | Bilomba | kr |
| `kr_bobozo` | Bobozo | Bobozo | kr |
| `kr_bunkonde` | Bunkonde | Bunkonde | kr |
| `kr_demba` | Demba | Demba | kr |
| `kr_dibaya` | Dibaya | Dibaya | kr |
| `kr_kalomba` | Kalomba | Kalomba | kr |
| `kr_kananga` | Kananga | Kananga | kr |
| `kr_katende` | Katende | Katende | kr |
| `kr_katoka` | Katoka | Katoka | kr |
| `kr_luambo` | Luambo | Luambo | kr |
| `kr_lubondaie` | Lubondaie | Lubondaie | kr |
| `kr_lubunga` | Lubunga | Lubunga | kr |
| `kr_luiza` | Luiza | Luiza | kr |
| `kr_lukonga` | Lukonga | Lukonga | kr |
| `kr_masuika` | Masuika | Masuika | kr |
| `kr_mikalayi` | Mikalayi | Mikalayi | kr |
| `kr_muetshi` | Muetshi | Muetshi | kr |
| `kr_mutoto` | Mutoto | Mutoto | kr |
| `kr_ndekesha` | Ndekesha | Ndekesha | kr |
| `kr_ndesha` | Ndesha | Ndesha | kr |
| `kr_tshibala` | Tshibala | Tshibala | kr |
| `kr_tshikaji` | Tshikaji | Tshikaji | kr |
| `kr_tshikula` | Tshikula | Tshikula | kr |
| `kr_yangala` | Yangala | Yangala | kr |
| `mn_alunguli` | Alunguli | Alunguli | mn |
| `mn_ferekeni` | Ferekeni | Ferekeni | mn |
| `mn_kabambare` | Kabambare | Kabambare | mn |
| `mn_kailo` | Kailo | Kailo | mn |
| `mn_kalima` | Kalima | Kalima | mn |
| `mn_kampene` | Kampene | Kampene | mn |
| `mn_kasongo` | Kasongo | Kasongo | mn |
| `mn_kibombo` | Kibombo | Kibombo | mn |
| `mn_kindu` | Kindu | Kindu | mn |
| `mn_kunda` | Kunda | Kunda | mn |
| `mn_lubutu` | Lubutu | Lubutu | mn |
| `mn_lusangi` | Lusangi | Lusangi | mn |
| `mn_obokote` | Obokote | Obokote | mn |
| `mn_pangi` | Pangi | Pangi | mn |
| `mn_punia` | Punia | Punia | mn |
| `mn_samba` | Samba | Samba | mn |
| `mn_saramabila` | Saramabila | Saramabila | mn |
| `mn_tunda` | Tunda | Tunda | mn |
| `tp_bafwagbogbo` | Bafwagbogbo | Bafwagbogbo | tp |
| `tp_bafwasende` | Bafwasende | Bafwasende | tp |
| `tp_banalia` | Banalia | Banalia | tp |
| `tp_basali` | Basali | Basali | tp |
| `tp_basoko` | Basoko | Basoko | tp |
| `tp_bengamisa` | Bengamisa | Bengamisa | tp |
| `tp_isangi` | Isangi | Isangi | tp |
| `tp_kabondo` | Kabondo | Kabondo | tp |
| `tp_lowa` | Lowa | Lowa | tp |
| `tp_lubunga` | Lubunga | Lubunga | tp |
| `tp_makiso_kisangani` | Makiso Kisangani | Makiso Kisangani | tp |
| `tp_mangobo` | Mangobo | Mangobo | tp |
| `tp_opala` | Opala | Opala | tp |
| `tp_opienge` | Opienge | Opienge | tp |
| `tp_tshopo` | Tshopo | Tshopo | tp |
| `tp_ubundu` | Ubundu | Ubundu | tp |
| `tp_wanierukula` | Wanierukula | Wanierukula | tp |
| `tp_yabaondo` | Yabaondo | Yabaondo | tp |
| `tp_yahisuli` | Yahisuli | Yahisuli | tp |
| `tp_yahuma` | Yahuma | Yahuma | tp |
| `tp_yakusu` | Yakusu | Yakusu | tp |
| `tp_yaleko` | Yaleko | Yaleko | tp |
| `tp_yalimbongo` | Yalimbongo | Yalimbongo | tp |

## 6. Langues et métadonnées

| Élément | Valeur |
|---|---|
| Langues des libellés | Français (fr), English (en) |
| Langue par défaut | Français (fr) |
| `instance_name` | `concat(${dps}, ' - ', ${type_visite}, ' - ', ${date_visite})` |
| `allow_gps_optional` | yes |

Champs d'identification saisis dans le formulaire (et non métadonnées automatiques) :

| Champ | Rôle |
|---|---|
| `type_visite` | Quelle fiche terrain allez-vous remplir ? |
| `date_visite` | Date de la visite / de l'entretien |
| `enqueteur_nom` | Nom de l'enquêteur |
| `enqueteur_code` | Code de l'enquêteur (si attribué) |
| `f1_code_etab` | Code de l'établissement |
| `f2_code_fiche` | Code de la fiche |
| `f5_code_fiche` | Code de la fiche |
| `f6_code_troncon` | Code du tronçon |
| `f7_code_fiche` | Code de la fiche |
| `f8_code_entretien` | Code de l'entretien |

Métadonnées ajoutées automatiquement par KoboToolbox à l'export (absentes de `survey`, à gérer à l'import) :

`start` · `end` · `today` · `deviceid` · `username` · `audit` · `instanceID` · `_id` · `_uuid` · `_submission_time` · `_validation_status` · `_notes` · `_status` · `_submitted_by` · `_tags`

Attention : Kobo ajoute `start`, `end`, `today`, `deviceid`, `username` et `instanceID` ; la durée d'entretien se calcule par `end − start`, pas par un champ du formulaire.

## 7. Incohérences et points à trancher (constats automatiques)

Ces constats sont produits par des contrôles sur le classeur. **Rien n'a été corrigé** : chaque correction touche le formulaire déployé et doit être décidée par vous.

| Niveau | Constat | Preuve / portée |
|---|---|---|
| Majeur | Aucune colonne `constraint_message` : les 82 contraintes s'affichent avec le message générique du moteur (souvent en anglais), pas une explication en français | 82 champs contraints |
| Mineur | Libellés de modalité identiques dans une même liste (codes différents, l'analyse doit les distinguer par le code) | zone_sante : « Lubunga » ×2 → `kr_lubunga` (Kasaï Central), `tp_lubunga` (Tshopo) |
| Informatif | Cascade `zone_sante` complète : 239 zones, 9 valeurs de `dps` | Chaque zone porte son `dps` ; le filtre `${dps}` du formulaire est cohérent |
| Majeur | Champs de score saisis en `text` : pas de contrôle numérique, total non recalculable automatiquement | `f3_score_note`, `f4_score_note` |
| Majeur | Seulement 16 champ(s) marqué(s) `required` sur 308 : sans contrôle à la saisie, les manquants ne seront détectés qu'à l'analyse (le contrôle de qualité devra s'appuyer sur `relevant`) | `type_visite`, `date_visite`, `enqueteur_nom`, `dps`, `f1_consentement`, `f1_type_etab`, `f1_nom_etab`, `f2_consentement`, `f5_consentement`, `f5_nom_prestataire`, `f6_code_troncon`, `f7_structure`, `f7_poids_kg`, `f8_consentement`, `f8_categorie`, `statut_visite` |
| Informatif | `allow_gps_optional = yes` : les 3 `geopoint` peuvent être vides sans blocage (cohérent avec le terrain, mais l'analyse doit compter les GPS absents) | survey/settings |

## 8. Couverture d'analyse (chaque champ sera traité ou justifié)

| Catégorie | Champs | Traitement prévu |
|---|---:|---|
| Questions analysées (select_one, select_multiple, nombres, dates, GPS, textes, médias) | 252 | Tableau, graphique et commentaire |
| Indicateurs calculés (`calculate`) | 18 | Cartes chiffres clés, pas des questions |
| Textes d'aide et illustrations (`note`) | 31 | Hors analyse : repris dans la méthodologie |
| Données personnelles nominatives | 7 | Masquées et exclues du rapport par défaut ; seul le taux de remplissage est publié |
| **Total des champs** | **308** | 252 + 18 + 31 + 7 = 308 ; avec les 30 lignes de conteneurs, `survey` compte 338 lignes |

Détail des champs exclus du rapport par défaut :

| Champ | Libellé | Raison |
|---|---|---|
| `enqueteur_nom` | Nom de l'enquêteur | Donnée personnelle |
| `f1_nom_repondant` | Nom du répondant (confidentiel — ne pas citer dans les rapports) | Donnée personnelle |
| `f2_nom_repondant` | Nom du répondant (confidentiel) | Donnée personnelle |
| `f5_nom_prestataire` | Nom du prestataire | Donnée personnelle |
| `f5_nom_repondant` | Nom du répondant (confidentiel) | Donnée personnelle |
| `f7_nom_fonction_repondant` | Nom et fonction du répondant | Donnée personnelle |
| `f8_nom_repondant` | Nom du répondant (confidentiel, si noté par l'enquêteur) | Donnée personnelle |

### Règles de confidentialité et décisions

| Donnée | Champs | Règle / décision |
|---|---|---|
| Noms de personnes (répondants, prestataire, enquêteur) | `enqueteur_nom`, `f1_nom_repondant`, `f2_nom_repondant`, `f5_nom_prestataire`, `f5_nom_repondant`, `f7_nom_fonction_repondant`, `f8_nom_repondant` | Masqués ; exclus du rapport ; seul le taux de remplissage est publié |
| Coordonnées GPS précises | `f1_gps`, `f6_origine_gps`, `f6_destination_gps` | **Décision du 2026-12-12 : coordonnées précises conservées et publiées** (demande explicite). La carte affiche les points réels ; un mode agrégé par province ou zone de santé reste disponible en option |
| Noms d'établissements ou de sites | `f1_source_nom`, `f1_nom_etab`, `f2_map_source_nom`, `f6_ess_desservie_nom`, `f6_origine_nom`, `f6_destination_nom`, `statut_site_nom` | Conservés car ils identifient l'unité étudiée ; option de les remplacer par un code dans le rapport |
| Photos prises sur le terrain | `f1_photo`, `f2_liste_ref_copie` | **Décision du 2026-12-12 : prises lorsque c'est nécessaire, jamais insérées dans le rapport** ; seul le taux de remplissage est publié. `f2_liste_ref_copie` peut photographier une liste de noms : à traiter comme une donnée sensible |
| Fonctions des répondants | `f1_fonction_repondant`, `f2_fonction_repondant`, `f8_fonction_repondant` | Conservées pour décrire le profil, jamais associées à un nom |

Autres décisions de cadrage du 2026-12-12 : pas de désagrégation par sexe ni par milieu urbain/rural (champs non collectés, non ajoutés) ; effectifs déterminés par les enquêteurs, sans cible imposée ; rapport complet avec annexes ; exports Word, Excel, PDF, PowerPoint et HTML. Détail et points en attente : `CADRAGE.md`.

## 9. Décisions actées et points encore ouverts

Le cadrage a été arrêté le 2026-12-12 (détail et justification : `CADRAGE.md`) : usage décision et plaidoyer, six indicateurs de tête, six croisements, rapport en français prêt pour l'anglais, rapport complet avec annexes, exports Word, Excel, PDF, PowerPoint et HTML, effectifs déterminés par les enquêteurs. Les questions de cadrage ne sont donc plus à rouvrir ici.

Ce qui reste à trancher tient uniquement au formulaire déployé, donc aux constats de la section 7 :

- **Majeur** — Aucune colonne `constraint_message` : les 82 contraintes s'affichent avec le message générique du moteur (souvent en anglais), pas une explication en français
- **Mineur** — Libellés de modalité identiques dans une même liste (codes différents, l'analyse doit les distinguer par le code)
- **Informatif** — Cascade `zone_sante` complète : 239 zones, 9 valeurs de `dps`
- **Majeur** — Champs de score saisis en `text` : pas de contrôle numérique, total non recalculable automatiquement
- **Majeur** — Seulement 16 champ(s) marqué(s) `required` sur 308 : sans contrôle à la saisie, les manquants ne seront détectés qu'à l'analyse (le contrôle de qualité devra s'appuyer sur `relevant`)
- **Informatif** — `allow_gps_optional = yes` : les 3 `geopoint` peuvent être vides sans blocage (cohérent avec le terrain, mais l'analyse doit compter les GPS absents)

Chaque correction de cette liste modifie le formulaire et impose un redéploiement ; aucune n'est appliquée sans votre accord.

