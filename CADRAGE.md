# CADRAGE — décisions de l'utilisateur

Ce fichier fixe les choix qui encadrent l'analyseur. Il est mis à jour à chaque réponse ; il ne remplace pas `INVENTAIRE.md`, qui décrit le formulaire.

Dernière mise à jour : 2026-12-12

## Réponses reçues

| N° | Question | Réponse | Conséquence sur l'outil | État |
|---|---|---|---|---|
| 1 | Usage des rapports | proposé : rapport de mission pour la décision et le plaidoyer (ANAMED, Ministère, UNFPA), avec une lecture opérationnelle par DPS — voir §1 | ordre des chapitres : résultats par objectif, puis lecture par DPS | **à valider** |
| 2 | Indicateurs en tête | proposé : 6 cartes adossées aux OS1–OS4 de la fiche 0 — voir §2 | 6 cartes chiffrées en ouverture, chacune avec son `n` | **à valider** |
| 3 | Croisements prioritaires | proposé : 6 croisements — voir §3 | ordre des tableaux croisés | **à valider** |
| 4 | Désagrégations sexe / urbain-rural | « on s'en passe » | aucun champ ajouté au formulaire ; le rapport ne produira jamais ces tableaux et l'écrira en méthodologie | **décidé** |
| 5 | Cibles d'échantillon | « le nombre sera déterminé par les enquêteurs » | aucune cible, aucun taux de réalisation, aucun écart cible/réalisé ; le rapport décrit les effectifs réels et signale les `n < 30` | **décidé** |
| 6 | Format du rapport | « complet avec annexe » | rapport complet, annexes incluses (méthodologie, formulaires, tableaux détaillés, liste des champs) ; pas de limite de pages | **décidé** |
| 6 bis | Langue du rapport | proposé : français seul, structure prête pour l'anglais — voir §4 | libellés du rapport en français, textes séparés du code pour traduction ultérieure | **à valider** |
| 7 | Exports | Word, Excel, PDF, PowerPoint et HTML | cinq sorties à produire depuis le même contenu, sans ressaisie | **décidé** |
| 8 | Données sensibles | « GPS doit être là précis, si nécessaire les enquêteurs prendront des photos » | GPS précis conservés et publiés sur la carte ; photos prises au besoin, jamais insérées dans le rapport (seul le taux de remplissage est publié) ; noms de personnes toujours masqués | **décidé** |

## 1. Usage : ce que les documents imposent

Les neuf documents de base tranchent la question de l'usage.

- Le TDR décrit une mission de cartographie logistique et d'analyse coût-efficacité dans 8 DPS, avec un rapport de mission, un atelier provincial de restitution, un rapport provisoire partagé au comité de suivi, puis un rapport final partagé à la hiérarchie, à l'UNFPA et à tous les Chefs de Division Provinciale de la Santé.
- Les résultats attendus du TDR sont des livrables de décision : circuit décrit et validé par les acteurs, cartographie d'accessibilité, postes de coûts et goulots d'étranglement documentés, recommandations validées en atelier.
- La fiche 0 relie chaque résultat attendu (OS1 à OS4) à des questions de recherche et à des indicateurs précis.

**Usage retenu (proposé)** : un rapport de mission destiné à la décision et au plaidoyer (ANAMED, Secrétariat Général à la Santé, UNFPA, bailleurs), doublé d'une lecture opérationnelle par DPS pour les équipes provinciales. Ce n'est pas un tableau de bord de suivi quotidien : le rapport se lit une fois, en appui à l'atelier de validation et à l'arbitrage budgétaire.

**Conséquence** : le rapport s'ouvre sur les messages clés et les 6 cartes, puis suit les quatre objectifs spécifiques (coûts d'acquisition, stockage et pertes, accessibilité et distribution, pistes d'optimisation), et se termine par une lecture DPS par DPS.

## 2. Indicateurs de tête (proposés)

Tous dérivent de champs existants du formulaire ; aucune valeur n'est saisie à la main. Chaque carte affiche son `n` et la source (fiche, champ).

| Carte | Calcul | Champ(s) source | Objectif |
|---|---|---|---|
| Coût rendu par tonne | médiane des coûts par tonne | `f7_cout_par_tonne_usd` (calculé : coût rendu ÷ kg × 1000) | OS1 |
| Part du prix d'achat | médiane de la part du prix d'achat dans le coût rendu | `f7_part_prix_achat_pct` (calculé) | OS1 |
| Part des ESS à plus de 5 h de leur source | % des ESS dont le temps sec est supérieur à 5 h | `f4_zone_trajet_calculee` (calculé : `<2h`, `2–5h`, `>5h`) | OS3 |
| Jours de rupture sur 3 mois | moyenne et médiane des jours de rupture par produit | `f4_prod_jours_rupture_3mois`, `f3_prod_jours_rupture_3mois` | OS2 / OS3 |
| Conformité du stockage | % des entrepôts avec au moins 6 « Oui » sur 8 | `f3_score_note` (0 à 8) | OS2 |
| Coût de distribution par tonne-kilomètre | coût de la tournée ÷ (charge en tonnes × distance) | `f5_cout_tournee_total_usd`, `f5_tournee_charge_kg`, `f5_tournee_distance_km` | OS3 |

Deux indicateurs sont **calculés par l'analyseur**, pas par le formulaire : le taux de pertes (valeur des pertes ÷ valeur moyenne du stock, même établissement, 12 mois) et le coût par tonne-kilomètre. Leur formule sera écrite noir sur blanc dans la méthodologie du rapport et dans le code, avec le nombre d'observations utilisées. Aucun taux ne sera publié si le dénominateur manque : la carte affichera « non calculable » plutôt qu'un chiffre inventé.

Le taux de pertes n'apparaît pas dans les 6 cartes pour cette raison : il figure dans la section stockage avec sa formule et son `n`, pas en ouverture.

## 3. Croisements prioritaires (proposés)

| Croisement | Ce qu'il montre | Objectif |
|---|---|---|
| `dps` × `f4_zone_trajet_calculee` | répartition des ESS par zone de trajet, province par province | OS3 |
| `dps` × `f6_etat` | état des tronçons par province | OS3 |
| `f7_produit` × `f7_voie_entree` × parts de coût | pourquoi le coût rendu varie selon le produit et la voie d'entrée | OS1 |
| `f1_type_etab` × `f4_prod_jours_rupture_3mois` | ruptures selon le type de structure | OS2 |
| `f5_type_moyen` × `f5_tarif_facture_usd` | coût facturé selon le mode de transport | OS3 |
| `f8_categorie` (thématique) | pistes et blocages par profil interrogé | OS4 |

Le croisement `dps` × `f1_type_etab` reste utile en description, mais il passe après les cinq premiers : il décrit l'échantillon, il ne répond pas à un objectif.

## 4. Langue du rapport (proposé)

Français seul pour la première version : c'est la langue du formulaire, du TDR et des neuf fiches, et celle des destinataires (Ministère, ANAMED, UNFPA RDC, DPS). Les textes du rapport seront séparés du code pour permettre une version anglaise plus tard sans réécrire l'outil. L'interface de l'application reste bilingue français/anglais comme prévu.

## 5. Écarts documentaires à trancher

Ces écarts existent entre les documents ; ils ne bloquent pas l'outil, qui lit le formulaire et les données, mais ils changent la façon de présenter la couverture.

| Point | Ce que disent les documents | Recommandation |
|---|---|---|
| Nombre de DPS | TDR : 8 DPS, Kinshasa incluse. Fiche 0 : 7 DPS. Formulaire : 10 modalités (9 DPS + « national »), Kwilu incluse | Ne rien corriger dans le formulaire ; le rapport compte les DPS réellement représentées dans les données et signale l'écart en note de méthode |
| Taille de l'échantillon ESS | TDR §4.2 : « un échantillon de 6 ESS par province ». Fiche 0 : environ 15 ESS par DPS (5 par zone de trajet), soit 105 | Sans cible (décision 5), le rapport publie les effectifs observés et n'affiche aucun taux de réalisation ; l'écart est mentionné en annexe méthodologique |
| Unités du montant Excel | `cat_montant` : A=5, B=20, C=30, unité non précisée dans le fichier source | Ne pas convertir ni additionner ce montant ; le publier tel quel avec la mention « unité non précisée » |

## Conséquences techniques déjà actées

- Aucun tableau de sexe ni de milieu urbain/rural : ces champs n'existent pas et ne seront pas ajoutés.
- Aucune notion de quota ou de cible dans les rapports : uniquement des effectifs observés, avec `n` affiché sous chaque pourcentage.
- Le rapport est complet : les annexes font partie du livrable, pas d'un fichier séparé facultatif.
- Cinq exports depuis le même contenu : `.docx`, `.xlsx`, `.pdf`, `.pptx`, `.html`.
- Confidentialité : noms de personnes masqués et exclus ; GPS précis publiés ; photos comptées mais jamais insérées.

## Risque à garder en tête

Un GPS précis associé à un nom d'établissement permet d'identifier le site, et parfois indirectement le répondant. C'est un choix assumé pour l'étude ; il sera écrit noir sur blanc dans la note de confidentialité du rapport, pour que le lecteur sache ce qui est publié.
