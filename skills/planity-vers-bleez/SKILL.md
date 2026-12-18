---
name: planity-vers-bleez
description: Transforme l'export Excel du logiciel de caisse Planity (salons de coiffure, instituts de beauté, barbiers, spas) en fichier d'écritures comptables au format FEC (18 colonnes) prêt à importer dans Bleez. À utiliser dès qu'un utilisateur fournit un export ou des statistiques Planity (.xlsx avec les onglets Synthèse, Tickets, Règlements) et veut l'intégrer, l'importer ou le comptabiliser dans Bleez, ou parle de « caisse Planity », « ventes Planity », « ticket Z Planity », « passer Planity en compta », même sans prononcer le mot import. Ne sert pas pour les autres logiciels de caisse ni pour les factures d'abonnement que Planity adresse au salon.
---

# Planity vers Bleez

Planity ne produit pas de fichier comptable : son export Excel est un classeur de statistiques
(une vingtaine d'onglets). Bleez, lui, n'importe que des écritures (journal, date, compte,
libellé, débit, crédit). Ce skill fait le pont : il lit l'export et produit un fichier au
format FEC (18 colonnes) d'écritures équilibrées, une par jour, que l'utilisateur importe
dans Bleez avec le modèle d'import FEC déjà fourni.

Les utilisateurs sont des clients de Bleez ou des collaborateurs de cabinets comptables.
Répondre en français, simplement, sans jargon technique (ne pas parler de script ni de JSON).

## Déroulé

### 1. Vérifier le fichier

Il faut le classeur `.xlsx` exporté de Planity, avec au minimum les onglets **Synthèse** et
**Tickets**. Un PDF, une capture d'écran ou un `.csv` d'un seul onglet ne suffisent pas :
demander l'export Excel complet de la période. Un fichier couvre en général un mois.

### 2. Convenir des comptes

Avant de générer, présenter en un court tableau les comptes qui seront utilisés et demander
s'ils conviennent ou s'il faut les remplacer par ceux du dossier. Ce sont des numéros
usuels, pas ceux du dossier de l'utilisateur : un compte inconnu de Bleez devra être mis en
correspondance pendant l'import, autant donner les bons dès le départ.

| Élément | Compte par défaut |
| --- | --- |
| Journal | CAI « Caisse Planity » |
| Prestations | 706 |
| Ventes de produits | 707 |
| Ventes diverses | 708 |
| TVA collectée (tous taux) | 44571 |
| Espèces | 53 |
| CB, CB Tap to Pay Stripe, Amex | 5115 |
| Paiement en ligne, paiement en plusieurs fois | 5116 |
| Chèque | 5112 |
| Virement | 511 |
| Carte cadeau à l'usage, cure | 4191 |
| Carte cadeau à la vente, autres | 471 |
| Pourboires | 467 |
| Remises et dépôts d'espèces (contrepartie) | 580 |
| Compte d'attente | 471 |

Les ventes et la TVA peuvent avoir un compte par taux (par exemple 445711 pour 5,5 % et
445712 pour 20 %). Si l'utilisateur dit « garde les comptes par défaut » ou ne sait pas,
continuer avec ceux-ci et le lui rappeler à la fin. Ne pas inventer les comptes de son
dossier.

Si des comptes diffèrent, les écrire dans un petit fichier de configuration sur le modèle de
`assets/comptes_exemple.json` : seules les clés à modifier sont nécessaires, le reste garde
sa valeur par défaut. Les noms des modes de paiement sont ceux des colonnes « Règlements … »
de l'onglet Synthèse. La clé `intitules` permet d'imposer l'intitulé d'un compte ; sinon le
script met un intitulé usuel (« Prestations de services », « Caisse »…).

### 3. Générer le fichier

```bash
python scripts/planity_vers_bleez.py "<export>.xlsx" -o "<sortie>.txt" [--config comptes.json]
```

Le script a besoin du module Python `openpyxl`, déjà présent dans Claude, Microsoft 365
Copilot et ChatGPT. Ne l'installer (`pip install openpyxl`) que s'il manque et que
l'environnement autorise les installations.

Nommer la sortie d'après la période, par exemple `Planity_2026-09_FEC.txt`.
Options utiles : `--garder-accents` (les libellés sont sans accent par défaut pour éviter
tout problème d'encodage à l'import), `--sans-operations` (ne pas générer les remises,
dépôts et retraits d'espèces, quand ils sont déjà comptabilisés par le relevé bancaire ou
la caisse Bleez).

Le fichier produit respecte la structure du FEC, celle qu'attend le modèle d'import de
Bleez : 18 colonnes séparées par des tabulations, une ligne d'en-tête, dates au format
`yyyyMMdd`, virgule décimale. Ne pas changer cette structure, même sur demande d'un autre
séparateur : le modèle Bleez ne la reconnaîtrait plus.

| Colonnes | Contenu |
| --- | --- |
| JournalCode, JournalLib | journal et son intitulé |
| EcritureNum | numéro propre à chaque écriture : Bleez contrôle l'équilibre par numéro d'écriture |
| EcritureDate | date de la journée |
| CompteNum, CompteLib | compte et son intitulé |
| CompAuxNum, CompAuxLib | vides (pas de compte auxiliaire) |
| PieceRef, PieceDate | `Z` + date pour la journée de caisse, `OP` + date pour un mouvement d'espèces |
| EcritureLib | libellé de la ligne |
| Debit, Credit | montants, `0,00` du côté non mouvementé |
| EcritureLet, DateLet, ValidDate, Montantdevise, Idevise | vides |

Ce fichier sert à l'import dans Bleez. Ce n'est pas le FEC légal du dossier, que seul le
logiciel comptable produit en fin d'exercice : le dire si l'utilisateur confond les deux.

### 4. Lire le rapport et le restituer

Le script affiche un rapport : période, nombre d'écritures, équilibre débit/crédit,
rapprochement du total TTC avec la Synthèse Planity, totaux par compte et « points
d'attention ». Ne pas livrer le fichier sans l'avoir lu.

- **DÉSÉQUILIBRÉ** ou **ÉCART** sur le total TTC : ne pas livrer comme bon. Ouvrir l'export,
  chercher la cause (onglet incomplet, période différente entre onglets) et l'expliquer.
- **Points d'attention** : les reprendre tous, en clair. Ce sont les montants que le script
  n'a pas pu classer avec certitude et qu'il a portés au compte d'attente, ou les modes de
  paiement dont le traitement dépend du dossier (cartes cadeaux, cures, virements). Ils
  demandent une décision de l'utilisateur ou de son comptable ; ne pas les trancher à sa place.

Envoyer le fichier, puis donner en quelques lignes : la période, le total TTC des
ventes, les totaux par compte, les points d'attention, et les étapes d'import ci-dessous.

### 5. Expliquer l'import dans Bleez

1. Se positionner sur l'exercice concerné.
2. Par prudence, faire une sauvegarde : **Comptabilité > Outils > Sauvegarde-Restauration**,
   bouton **« Sauvegarder »**.
3. Aller dans **Comptabilité > Outils > Import comptable**, onglet **« Import personnalisable »**,
   puis **« Nouveau »**.
4. **« Parcourir »** pour choisir le fichier, puis choisir le modèle
   **« 01 - FEC (18 colonnes) à utiliser par défaut »**. Il n'y a aucune colonne à paramétrer :
   le fichier a déjà la structure de ce modèle.
5. **« Suivant »** à chaque étape de contrôle (données manquantes, journaux, transformation et
   correspondance des comptes, écritures déséquilibrées, dates incohérentes), puis
   **« Importer »**. Le journal ou les comptes absents du dossier se créent ou se mettent en
   correspondance à ces étapes.

Ne pas forcer la date à l'import : si l'exercice du fichier n'existe pas dans le dossier,
toutes les écritures partiraient à la date de début de l'exercice suivant.

L'import ajoute les écritures à celles du dossier, il ne remplace rien. Si un mois est
importé deux fois, vider le journal sur la période (**Comptabilité > Paramétrage > Journaux**,
bouton **« Vider les journaux »**) puis réimporter. Les mois suivants, l'import précédent
peut être relancé depuis la liste de l'écran **Import comptable**.

## Ce que fait le script, pour répondre aux questions

- **Ventes** : chaque ligne de l'onglet Tickets est classée en prestation ou en produit à
  partir des onglets « Stats prestas » et « Stats produits », puis cumulée par jour et par
  taux de TVA. Une ligne inconnue des deux part en « ventes diverses » et est signalée.
- **TVA** : somme des TVA des tickets, par taux. Les totaux retombent sur ceux de la Synthèse.
- **Règlements** : colonnes « Règlements … » de l'onglet Synthèse, au débit du compte de
  chaque mode de paiement. Un mode sans compte prévu va au compte d'attente et est signalé.
- **Remboursements** (colonne Débit TTC des tickets) : passés en sens inverse.
- **Pourboires** : crédités au compte de pourboires quand ils expliquent exactement l'écart
  entre règlements et ventes du jour ; sinon signalés et non comptabilisés.
- **Écart entre règlements et ventes** (carte cadeau ou cure vendue, acompte) : porté au
  compte d'attente et signalé.
- **Espèces** : remise en banque (débit 580, crédit caisse), dépôt en caisse (l'inverse),
  retrait exceptionnel (compte d'attente, à reclasser).

## Limites à dire franchement

- Les encaissements CB, chèques et paiements en ligne arrivent sur des comptes « à
  encaisser » : c'est le relevé bancaire qui les solde ensuite, pas ce fichier.
- Les ventes de cartes cadeaux et de cures ont plusieurs traitements comptables possibles ;
  le script les isole et les signale sans décider.
- Planity peut faire évoluer son export. Si un onglet ou une colonne manque, le script le dit ;
  ne pas reconstituer les montants à la main, demander un nouvel export.
- Le skill prépare le fichier, il n'importe rien dans Bleez et ne remplace pas le contrôle
  du comptable sur le choix des comptes.
