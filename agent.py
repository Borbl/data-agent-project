import os
import json
from typing import List, Dict, Optional
from dataclasses import dataclass, asdict
from datetime import datetime
from dotenv import load_dotenv
import anthropic
import openai
import pandas as pd
from concurrent.futures import ThreadPoolExecutor, as_completed

# Charger les variables d'environnement
load_dotenv()

@dataclass
class CompanyAttributes:
    company_name: str
    probleme_adresse: Optional[str] = None
    client_cible: Optional[str] = None
    industrie: Optional[str] = None
    taille_clients: Optional[str] = None
    modele_affaire: Optional[str] = None
    stade_maturite: Optional[str] = None
    revenues: Optional[str] = None
    nombre_clients: Optional[str] = None
    taux_retention: Optional[str] = None
    expansion: Optional[str] = None
    marge: Optional[str] = None
    technologie: Optional[str] = None
    differentiation: Optional[str] = None
    strategie_gtm: Optional[str] = None
    region: Optional[str] = None
    pouvoir_achat_region: Optional[str] = None


class DataAgent:
    def __init__(self, openai_api_key: str, anthropic_api_key: Optional[str] = None):
        self.openai_client = openai.OpenAI(api_key=openai_api_key)
        self.anthropic_client = anthropic.Anthropic(api_key=anthropic_api_key) if anthropic_api_key else None
    
    def _create_prompt(self, company_name: str) -> str:
        return f"""Analyse la compagnie suivante et fournis les informations demandées au format JSON.

Compagnie: {company_name}

Informations à rechercher:
1. Problème adressé: peux-tu décrire en 10 mots clés la problématique que cette compagnie tente de résoudre ?
2. Client cible: qui sont les clients cibles de cette compagnie ?
3. Industrie: dans quelle industrie opère cette compagnie ?
4. Taille des clients: quelle est la taille typique des clients (PME, grande entreprise, etc.) ?
5. Modèle d'affaire: quel est le modèle d'affaire de cette compagnie ?
6. Stade de maturité: quel est le stade de maturité de cette compagnie (startup, croissance, mature, etc.) ?
7. Revenus: quels sont les revenus annuels approximatifs de cette compagnie ?
8. Nombre de clients: combien de clients cette compagnie possède-t-elle ?
9. Taux de rétention: quel est le taux de rétention des clients de cette compagnie ?
10. Expansion: quels sont les plans d'expansion de cette compagnie ?
11. Marge: quelle est la marge bénéficiaire de cette compagnie ?
12. Technologie: quelles technologies cette compagnie utilise-t-elle ?
13. Différentiation: qu'est-ce qui différencie cette compagnie de ses concurrents ?
14. Stratégie de go-to-market: quelle est la stratégie de go-to-market de cette compagnie ?
15. Région: dans quelle région cette compagnie opère-t-elle principalement ?
16. Pouvoir d'achat dans la région: quel est le pouvoir d'achat moyen dans la région où cette compagnie opère ?

Réponds uniquement avec un objet JSON contenant ces clés (utilise null si l'information n'est pas disponible)."""

    def query_chatgpt(self, company_name: str) -> Dict:
        """Recherche les attributs via ChatGPT"""
        try:
            print(f"\n[DEBUG] Envoi de la requête à ChatGPT pour: {company_name}")
            prompt = self._create_prompt(company_name)
            print(f"[DEBUG] Prompt envoyé:\n{prompt}\n")
            
            response = self.openai_client.chat.completions.create(
                model="gpt-4o-mini",
                messages=[
                    {"role": "system", "content": "Tu es un assistant de recherche d'entreprises qui retourne uniquement du JSON."},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.3
            )
            
            response_content = response.choices[0].message.content
            print(f"[DEBUG] Réponse brute de ChatGPT:\n{response_content}\n")
            
            return {"source": "ChatGPT", "data": response_content}
        except Exception as e:
            print(f"[ERROR] Erreur lors de l'appel ChatGPT: {e}")
            return {"source": "ChatGPT", "error": str(e)}

    def query_claude(self, company_name: str) -> Dict:
        """Recherche les attributs via Claude"""
        try:
            message = self.anthropic_client.messages.create(
                model="claude-3-5-haiku-20241022",
                max_tokens=2000,
                messages=[
                    {"role": "user", "content": self._create_prompt(company_name)}
                ]
            )
            return {"source": "Claude", "data": message.content[0].text}
        except Exception as e:
            return {"source": "Claude", "error": str(e)}

    def research_company(self, company_name: str) -> Dict:
        """Recherche une compagnie via ChatGPT et Claude en parallèle"""
        with ThreadPoolExecutor(max_workers=2) as executor:
            futures_dict = {
                executor.submit(self.query_chatgpt, company_name): "ChatGPT"
            }
            
            # Ajouter Claude uniquement si disponible
            if self.anthropic_client:
                futures_dict[executor.submit(self.query_claude, company_name)] = "Claude"
            
            results = {}
            for future in as_completed(futures_dict):
                result = future.result()
                results[result["source"]] = result
        
        return {
            "company": company_name,
            "results": results
        }

    def research_companies(self, company_list: List[str]) -> List[Dict]:
        """Recherche une liste de compagnies"""
        all_results = []
        
        for company in company_list:
            print(f"Recherche en cours pour: {company}")
            result = self.research_company(company)
            all_results.append(result)
        
        return all_results

    def _parse_json_response(self, response_text: str) -> Dict:
        """Parse la réponse JSON d'un LLM"""
        try:
            # Nettoyer le texte pour extraire le JSON
            start = response_text.find('{')
            end = response_text.rfind('}') + 1
            if start != -1 and end > start:
                json_str = response_text[start:end]
                return json.loads(json_str)
            return {}
        except Exception as e:
            print(f"Erreur lors du parsing JSON: {e}")
            return {}

    def export_to_excel(self, results: List[Dict], filename: Optional[str] = None) -> str:
        """
        Exporte les résultats de recherche dans un fichier Excel
        
        Args:
            results: Liste des résultats de research_companies()
            filename: Nom du fichier Excel (généré automatiquement si non fourni)
        
        Returns:
            Chemin du fichier Excel créé
        """
        if filename is None:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"company_research_{timestamp}.xlsx"
        
        # Préparer les données pour le DataFrame
        data_rows = []
        
        for result in results:
            company_name = result.get('company', 'Unknown')
            
            # Créer une ligne de base
            row = {'Compagnie': company_name}
            
            # Extraire les données de ChatGPT et Claude
            chatgpt_data = {}
            claude_data = {}
            
            if 'results' in result:
                # ChatGPT
                if 'ChatGPT' in result['results']:
                    chatgpt_result = result['results']['ChatGPT']
                    if 'data' in chatgpt_result and not chatgpt_result.get('error'):
                        chatgpt_data = self._parse_json_response(chatgpt_result['data'])
                
                # Claude
                if 'Claude' in result['results']:
                    claude_result = result['results']['Claude']
                    if 'data' in claude_result and not claude_result.get('error'):
                        claude_data = self._parse_json_response(claude_result['data'])
            
            # Fusionner les données (préférence pour Claude, fallback sur ChatGPT)
            merged_data = {**chatgpt_data, **claude_data}
            
            # Mapping des clés JSON vers les colonnes Excel
            # ChatGPT retourne les clés avec des majuscules et espaces
            key_mapping = {
                'Problème adressé': 'Problème adressé',
                'Client cible': 'Client cible',
                'Industrie': 'Industrie',
                'Taille des clients': 'Taille des clients',
                'Modèle d\'affaire': "Modèle d'affaire",
                'Stade de maturité': 'Stade de maturité',
                'Revenus': 'Revenus',
                'Nombre de clients': 'Nombre de clients',
                'Taux de rétention': 'Taux de rétention',
                'Expansion': 'Expansion',
                'Marge': 'Marge',
                'Technologie': 'Technologie',
                'Différentiation': 'Différentiation',
                'Stratégie de go-to-market': 'Stratégie GTM',
                'Région': 'Région',
                'Pouvoir d\'achat dans la région': 'Pouvoir d\'achat région'
            }
            
            # Ajouter les valeurs à la ligne
            for json_key, excel_col in key_mapping.items():
                row[excel_col] = merged_data.get(json_key, '')
            
            data_rows.append(row)
        
        # Créer le DataFrame
        df = pd.DataFrame(data_rows)
        
        # Réorganiser les colonnes dans l'ordre souhaité
        column_order = ['Compagnie', 'Problème adressé', 'Client cible', 'Industrie', 
                       'Taille des clients', "Modèle d'affaire", 'Stade de maturité',
                       'Revenus', 'Nombre de clients', 'Taux de rétention', 'Expansion',
                       'Marge', 'Technologie', 'Différentiation', 'Stratégie GTM',
                       'Région', 'Pouvoir d\'achat région']
        
        df = df[column_order]
        
        # Sauvegarder dans Excel
        df.to_excel(filename, index=False, engine='openpyxl')
        
        print(f"\n✅ Données exportées vers: {filename}")
        return filename


# Exemple d'utilisation
if __name__ == "__main__":
    # Configurer les clés API
    OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")
    ANTHROPIC_API_KEY = os.getenv("ANTHROPIC_API_KEY")
    
    # Créer l'agent (uniquement avec ChatGPT)
    agent = DataAgent(OPENAI_API_KEY)
    
    # Liste de compagnies à analyser
    companies = [
        "1 Stop Landscape Supply & Yard Waste Recycling Facility",
        "374Water (NAS: SCWO)",
        "5280 Waste Solutions",
        "7124 Grade Lane",
        "7200 Grade Lane",
        "Advanced Chemical Transport",
        "AFI Hydro",
        "All Scrap Recycling",
        "All Star Metals",
        "Alliance Energy Solutions",
        "Allied Recycling",
        "Ambrosia",
        "American Battery Technology Company (NAS: ABAT)",
        "American Recycling of South Carolina",
        "AquaSurTech OEM",
        "Bare Metals Recycling",
        "BioEnergy Applied Technologies",
        "Blue River Resources (Delaware)",
        "Cameron-Cole",
        "Captain Hook",
        "Carbon Rx",
        "Carbon Upcycling",
        "Cedar Poly",
        "CES Synergies (PINX: CESX)",
        "ChemTrace",
        "City Wide Recycling",
        "Compology",
        "Compost Crew",
        "Corbett Aggregates Companies",
        "Custom Carbon Processing",
        "DC Foam Recycle",
        "Deep Isolation",
        "Delta-Energy",
        "Disposal Pro",
        "DTG Recycle",
        "Eco Waste and Recycling",
        "Eco-Pan",
        "Electronics Partners Corporation",
        "Ellice Recycle",
        "Encore Recycling",
        "Energy Edge Technologies",
        "Ensco Caribe",
        "Enviro-Viridis",
        "EnviroMetal Technologies (CNQ: ETI)",
        "Environmental Restoration",
        "Envirosolids",
        "ESMI Companies",
        "Evans Recycling",
        "Evergreen Industries (Solid Waste Operations in Vancouver)",
        "Evergreen Recycling (Las Vegas)",
        "Frontier Water Systems",
        "Getting Green Solutions",
        "Global Thermostat",
        "Go Green America Recycling",
        "Gold Trail Recycling",
        "Green Bridge Industries",
        "Green Earth Technologies",
        "Green Energy Renewable Solutions",
        "Green Parts International",
        "Green-Go Recycling",
        "Greenlight Biofuels (Virginia)",
        "Heartland Recycling",
        "Hugo Neu Recycling",
        "IESI Central Texas Shredding and Recycling",
        "Industrial Resin Recycling",
        "Interfacial Consultants",
        "JFD Associates",
        "Jules AI",
        "KT Recycling & Container",
        "Li-Cycle",
        "Lonestar Ecology",
        "Matlow Company",
        "Midstate Environmental Services",
        "Monitex",
        "National Recovery Systems",
        "National Waste Services",
        "Natron Resources",
        "Nature's Choice (Environmental Services)",
        "Nitride Global",
        "Northstar Clean Technologies (TSX: ROOF)",
        "Northwest Recycling",
        "NuZinc",
        "NxEdge",
        "O'Leary Enterprise",
        "Office Products Recycling Associates",
        "Padnos Bay City",
        "Paper and Dust Pros",
        "Pat Fore Truck Lines (Mississippi Operations)",
        "Pine Table Partners",
        "Planet Clean Recycle Industries (CYS: ROFOL)",
        "Planet Recycling",
        "Plastiques VPC",
        "PolyCera",
        "PolymerCycle",
        "Pontotoc Aluminum Recycling",
        "PRI Group",
        "Proshred Atlanta",
        "Proterra (Road)",
        "RCI Environnement",
        "RD Weis",
        "RDX Technologies (PINX: RGDEF)",
        "ReCollect Systems",
        "ReCommunity",
        "Regen Aluminum",
        "ReGNR",
        "ReSource Group US",
        "Resource Management Group",
        "Reused Plastic",
        "RiverRoad Waste Solutions",
        "RMG Recycling",
        "RSI Environnement",
        "Sable Polymer Solutions",
        "SafeGuard Destruction",
        "Saint Pete Recycling Solutions",
        "Sav-Tech Solvent",
        "Save That Stuff",
        "Scaletta Group",
        "Scrap China",
        "SCS Logistics",
        "Service Sanitaire de La Lièvre",
        "Services Matrec",
        "Silicon Resourcing Solutions",
        "Sims Metal Management (Metals Recycling Facilities)",
        "SolarFeeds",
        "Sonic Environmental Solutions",
        "Sonoco Recycling (Canada Operations)",
        "Sorinco",
        "Source Recycling",
        "Spiers New Technologies",
        "Sprint Environmental Services",
        "Standstone Enviro-Waste Services",
        "Stony Mountain",
        "Strong Environmental",
        "Stutzman Refuse Disposal (Document Shredding Operations)",
        "Sustainable Recycling",
        "Targeted Microwave Solutions (TSX: TMS.H)",
        "Tarm",
        "Terra Renewal Services",
        "The KNG Group",
        "The Turtle Island Recycling",
        "Tomra Pacific",
        "Trinity Environmental Services",
        "Trius Investments (Subsidiaries 2)",
        "TruSeal Technologies",
        "United Recycling & Container",
        "United Recycling Industries",
        "Urban Waste Recycling",
        "US Ecology (Material Processing Facility)",
        "Vican Trading",
        "Waste Eliminator",
        "West Coast Marine Cleaning",
        "Wholesale automotive (recycling business)",
        "Worldwide Equities",
        "WrEn Homes"
    ]
    
    # Rechercher les informations
    results = agent.research_companies(companies)
    
    # Afficher les résultats
    for result in results:
        print(f"\n{'='*50}")
        print(f"Compagnie: {result['company']}")
        print(f"{'='*50}")
        for source, data in result['results'].items():
            print(f"\n{source}:")
            print(data.get('data', data.get('error')))
    
    # Sauvegarder dans Excel
    agent.export_to_excel(results)
