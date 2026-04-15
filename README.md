# Plomberie Pro — Outil de réponse aux appels d'offre

## Déploiement sur Vercel (gratuit, 10 minutes)

### Étape 1 — Créer un compte GitHub (si pas déjà fait)
1. Aller sur https://github.com
2. Créer un compte gratuit

### Étape 2 — Mettre le projet sur GitHub
1. Aller sur https://github.com/new
2. Nom du repo : `plomberie-pro`
3. Cliquer "Create repository"
4. Uploader tous les fichiers de ce dossier

### Étape 3 — Créer un compte Vercel
1. Aller sur https://vercel.com
2. Cliquer "Sign up" → se connecter avec GitHub
3. Cliquer "Add New Project"
4. Sélectionner le repo `plomberie-pro`
5. Cliquer "Deploy" (Vercel détecte Next.js automatiquement)

### Étape 4 — Ajouter la clé API Anthropic (OBLIGATOIRE)
1. Sur Vercel, aller dans votre projet → Settings → Environment Variables
2. Ajouter :
   - Name : `ANTHROPIC_API_KEY`
   - Value : votre clé (obtenir sur https://console.anthropic.com)
3. Cliquer "Save"
4. Aller dans Deployments → cliquer les 3 points → "Redeploy"

### Étape 5 — Accéder à l'outil
Vercel vous donne une URL du type : `https://plomberie-pro-xyz.vercel.app`
C'est votre outil, accessible depuis n'importe où !

## Développement local

```bash
npm install
cp .env.example .env.local
# Éditer .env.local avec votre vraie clé API
npm run dev
# Ouvrir http://localhost:3000
```

## Format import Organilog
Le fichier Excel doit avoir une ligne d'en-tête avec au moins :
- Une colonne "Libellé" (désignation de l'article)
- Une colonne "Prix unitaire" ou "Prix d'achat"
- Optionnel : "Unité", "Type d'activité"
