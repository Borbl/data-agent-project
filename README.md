# Data Agent - Recherche d'informations sur les entreprises

Agent intelligent qui utilise ChatGPT et Claude pour rechercher et analyser des informations sur des entreprises, puis exporte les résultats dans Excel.

## Fonctionnalités

- 🤖 Recherche automatisée via OpenAI (ChatGPT) et Anthropic (Claude)
- 📊 Export automatique vers Excel avec formatage
- ⚡ Traitement parallèle pour des performances optimales
- 🔍 Analyse de 16 attributs clés par entreprise

## Attributs analysés

Pour chaque entreprise, l'agent recherche :

1. Problème adressé
2. Client cible
3. Industrie
4. Taille des clients
5. Modèle d'affaire
6. Stade de maturité
7. Revenus
8. Nombre de clients
9. Taux de rétention
10. Expansion
11. Marge
12. Technologie
13. Différentiation
14. Stratégie de go-to-market
15. Région
16. Pouvoir d'achat dans la région

## Installation

1. Cloner le repository :
```bash
git clone <votre-repo-url>
cd data-agent-project
```

2. Créer un environnement virtuel :
```bash
python -m venv venv
source venv/bin/activate  # Sur macOS/Linux
# ou
venv\Scripts\activate  # Sur Windows
```

3. Installer les dépendances :
```bash
pip install -r requirements.txt
```

4. Configurer les clés API :
```bash
cp .env.example .env
# Éditer .env et ajouter vos clés API
```

## Configuration

Créez un fichier `.env` à la racine du projet avec vos clés API :

```env
OPENAI_API_KEY=votre_clé_openai
ANTHROPIC_API_KEY=votre_clé_anthropic  # Optionnel
```

## Utilisation

### Utilisation de base

```python
from agent import DataAgent
import os

# Initialiser l'agent
agent = DataAgent(
    openai_api_key=os.getenv("OPENAI_API_KEY"),
    anthropic_api_key=os.getenv("ANTHROPIC_API_KEY")  # Optionnel
)

# Rechercher des entreprises
companies = ["Entreprise A", "Entreprise B", "Entreprise C"]
results = agent.research_companies(companies)

# Exporter vers Excel
agent.export_to_excel(results, "resultats.xlsx")
```

### Exemple complet

Voir le code d'exemple dans `agent.py` (section `if __name__ == "__main__"`).

Pour exécuter l'exemple :
```bash
python agent.py
```

## Structure du projet

```
data-agent-project/
├── agent.py              # Code principal de l'agent
├── requirements.txt      # Dépendances Python
├── .env.example         # Template de configuration
├── .gitignore           # Fichiers à ignorer par Git
└── README.md            # Documentation
```

## Dépendances

- `anthropic` - Client API Anthropic (Claude)
- `openai` - Client API OpenAI (ChatGPT)
- `pandas` - Manipulation de données et export Excel
- `python-dotenv` - Gestion des variables d'environnement
- `openpyxl` - Support Excel pour pandas

## Développement

### Ajouter de nouveaux attributs

Pour ajouter de nouveaux attributs à rechercher :

1. Modifier la classe `CompanyAttributes` dans `agent.py`
2. Mettre à jour la méthode `_create_prompt()`
3. Ajuster le mapping dans `export_to_excel()`

### Tests

```bash
# TODO: Ajouter les tests unitaires
```

## Licence

MIT

## Auteur

Simon Boivin
