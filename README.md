# Planity vers Bleez

Un skill pour Claude, Microsoft 365 Copilot et ChatGPT qui transforme l'export Excel du logiciel de caisse **Planity** en fichier
d'écritures comptables au **format FEC (18 colonnes)**, prêt à importer dans **Bleez**.

## Ce qu'il fait

- Lit le classeur `.xlsx` exporté de Planity (onglets Synthèse, Tickets, Stats prestas, Stats produits).
- Génère une écriture par jour : prestations et ventes de produits HT par taux de TVA, TVA
  collectée, règlements par mode de paiement, remises d'espèces en banque.
- Contrôle l'équilibre des écritures et le total TTC par rapport à la synthèse Planity.
- Signale ce qui demande une décision (cartes cadeaux, cures, pourboires, modes de paiement
  inconnus) au lieu de trancher à votre place.

Les comptes utilisés par défaut (706, 707, 44571, 53, 5112, 5115…) sont proposés avant la
génération et peuvent être remplacés par ceux de votre dossier.

## Installation dans Claude

### En téléchargeant le fichier

1. Téléchargez [`dist/planity-vers-bleez.skill`](dist/planity-vers-bleez.skill).
2. Dans Claude, ouvrez la page **Plugins**, cliquez sur **Add** puis **Upload plugin**, et
   choisissez le fichier.

### En ajoutant ce dépôt comme marketplace

1. Dans Claude, ouvrez la page **Plugins** et cliquez sur **Add marketplace**.
2. Saisissez l'adresse de ce dépôt : `https://github.com/Bleez-com/planity-vers-fec`
3. Installez le plugin **Planity vers Bleez**.

Dans Claude Code, une seule commande suffit :

```
/plugin install planity-vers-bleez --marketplace Bleez-com/planity-vers-fec
```

Dans une organisation Team ou Enterprise, l'ajout d'une marketplace peut être réservé aux
administrateurs.

## Installation dans Microsoft 365 Copilot

Les skills de Copilot Chat sont réservés aux utilisateurs de Microsoft Copilot (Premium).

1. Téléchargez [`dist/planity-vers-bleez-copilot.zip`](dist/planity-vers-bleez-copilot.zip).
2. Dans Microsoft 365 Copilot, ouvrez **Plugins**, cliquez sur **Add** puis **Upload**, et
   choisissez le fichier.

## Installation dans ChatGPT

Les skills de ChatGPT dépendent de votre offre ; ils sont notamment proposés aux offres
professionnelles (Business, Enterprise, Edu).

1. Téléchargez [`dist/planity-vers-bleez-chatgpt.zip`](dist/planity-vers-bleez-chatgpt.zip).
2. Dans ChatGPT, ouvrez **Plugins**, onglet **Skills**, cliquez sur **Add** puis
   **Upload from your computer**, et choisissez le fichier.

## Utilisation

Dans une conversation Claude, Copilot ou ChatGPT, joignez l'export Excel de Planity et demandez par exemple :

> Transforme cet export Planity pour l'importer dans Bleez.

L'assistant vous propose les comptes, génère le fichier FEC et vous indique les points à vérifier.

Dans Bleez : **Comptabilité > Outils > Import comptable**, onglet **Import personnalisable**,
**Nouveau**, puis le modèle **« 01 - FEC (18 colonnes) à utiliser par défaut »**.

## À savoir

- Le fichier produit sert à l'import dans Bleez. Ce n'est pas le FEC légal du dossier.
- Le choix des comptes reste à valider par votre comptable.
- Votre export Planity contient des noms de clients : il est traité dans votre conversation
  et n'est pas envoyé ailleurs par ce skill.
