#!/usr/bin/env python3
"""
Google Maps Scraper - Version SIMPLE (1 métier à la fois)
Extrait : Nom, Téléphone, Adresse des artisans/commerces
FILTRE : Ne garde QUE les entreprises SANS site web
Export : Fichier Excel prêt pour la prospection

🎯 UTILISATION SIMPLE:
1. Change le METIER ci-dessous
2. Lance le script: python3 scraper_simple.py
3. Attends d'avoir tes 100 prospects
4. Recommence avec un autre métier
"""

# ========================================
# 🎯 CHANGE ICI LE MÉTIER À CHERCHER
# ========================================
METIER = "plombier"  # Options: "plombier", "electricien", "institut de beauté"
# ========================================

import asyncio
import random
import csv
import sys
from datetime import datetime
from playwright.async_api import async_playwright
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

class GoogleMapsScraper:
    def __init__(self):
        self.results = []
        
    async def scrape(self, search_term, location, max_results=50):
        """
        Scrappe Google Maps de manière discrète
        Garde uniquement les entreprises SANS site web
        
        max_results = nombre MAX d'entreprises à VÉRIFIER (pas à trouver)
        """
        print(f"🔍 Recherche: '{search_term}' à '{location}'")
        print(f"📊 Limite: {max_results} entreprises à vérifier maximum\n")
        
        async with async_playwright() as p:
            browser = await p.chromium.launch(
                headless=False,
                args=['--disable-blink-features=AutomationControlled']
            )
            
            context = await browser.new_context(
                user_agent='Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
                viewport={'width': 1920, 'height': 1080},
                locale='fr-FR'
            )
            
            page = await context.new_page()
            
            try:
                query = f"{search_term} {location}"
                maps_url = f"https://www.google.fr/maps/search/{query.replace(' ', '+')}"
                
                print("🌐 Chargement de Google Maps...")
                await page.goto(maps_url, wait_until='networkidle')
                await asyncio.sleep(random.uniform(3, 5))
                
                # Accepter les cookies
                try:
                    cookie_button = page.locator('button:has-text("Tout accepter"), button:has-text("Accept all")')
                    if await cookie_button.count() > 0:
                        await cookie_button.first.click()
                        await asyncio.sleep(1)
                except:
                    pass
                
                results_panel = page.locator('[role="feed"]').first
                print("📋 Extraction des résultats (filtre: sans site web)...\n")
                
                previous_count = 0
                scroll_attempts = 0
                max_scroll_attempts = 200
                businesses_checked = 0
                
                while businesses_checked < max_results and scroll_attempts < max_scroll_attempts:
                    business_elements = await page.locator('div[role="article"]').all()
                    
                    if len(business_elements) == previous_count:
                        if await results_panel.count() > 0:
                            await results_panel.evaluate('element => element.scrollBy(0, 1000)')
                            await asyncio.sleep(random.uniform(2, 4))
                            scroll_attempts += 1
                        else:
                            break
                        continue
                    
                    previous_count = len(business_elements)
                    
                    for element in business_elements:
                        if businesses_checked >= max_results:
                            print(f"\n⏹️  Limite de vérifications atteinte: {businesses_checked} entreprises vérifiées")
                            break
                        
                        try:
                            await element.click(timeout=3000)
                            await asyncio.sleep(random.uniform(1.5, 3))
                            
                            business_data = await self.extract_business_info(page)
                            businesses_checked += 1
                            
                            if business_data and business_data not in self.results:
                                if business_data['site_web'] in ("N/A", ""):
                                    self.results.append(business_data)
                                    print(f"✅ [{len(self.results)} trouvés | {businesses_checked}/{max_results} vérifiés] {business_data['nom']}")
                                else:
                                    print(f"⏭️  [{len(self.results)} trouvés | {businesses_checked}/{max_results} vérifiés] {business_data['nom']} (a un site)")
                                
                                await asyncio.sleep(random.uniform(1, 2))
                        except:
                            continue
                    
                    if businesses_checked < max_results:
                        if await results_panel.count() > 0:
                            await results_panel.evaluate('element => element.scrollBy(0, 1000)')
                            await asyncio.sleep(random.uniform(2, 3))
                            scroll_attempts += 1
                        else:
                            break
                
                print(f"\n✨ Extraction terminée: {len(self.results)} entreprises SANS site trouvées (sur {businesses_checked} vérifiées)")
                
            except Exception as e:
                print(f"❌ Erreur: {e}")
            finally:
                await browser.close()
    
    async def extract_business_info(self, page):
        """Extrait nom, téléphone, site web et adresse"""
        try:
            # Nom
            nom = "N/A"
            try:
                nom_element = page.locator('h1.DUwDvf').first
                if await nom_element.count() > 0:
                    nom = await nom_element.inner_text(timeout=2000)
                else:
                    nom_element = page.locator('h1').first
                    nom = await nom_element.inner_text(timeout=2000)
            except:
                pass
            
            # Téléphone
            telephone = "N/A"
            try:
                phone_button = page.locator('button[data-item-id*="phone"]').first
                if await phone_button.count() > 0:
                    phone_text = await phone_button.get_attribute('data-item-id')
                    if phone_text:
                        telephone = phone_text.split(':')[-1] if ':' in phone_text else "N/A"
                
                if telephone == "N/A":
                    tel_links = page.locator('a[href^="tel:"]')
                    if await tel_links.count() > 0:
                        tel_href = await tel_links.first.get_attribute('href')
                        telephone = tel_href.replace('tel:', '').strip()
                
                if telephone != "N/A":
                    telephone = telephone.replace(' ', '').replace('-', '').replace('.', '').replace('(', '').replace(')', '')
                    if telephone and not telephone.startswith('0') and not telephone.startswith('+'):
                        if len(telephone) == 9:
                            telephone = '0' + telephone
                    if telephone.startswith('+33'):
                        telephone = '0' + telephone[3:]
            except:
                pass
            
            # Site web
            site_web = ""
            try:
                website_link = page.locator('a[data-item-id*="authority"]').first
                if await website_link.count() > 0:
                    site_web = await website_link.get_attribute('href')
                    if 'google.com' in site_web and 'url?q=' in site_web:
                        site_web = site_web.split('url?q=')[1].split('&')[0]
            except:
                pass
            
            # Adresse et ville
            ville = "N/A"
            adresse_complete = "N/A"
            try:
                import re
                address_button = page.locator('button[data-item-id*="address"]').first
                if await address_button.count() > 0:
                    adresse_complete = await address_button.inner_text(timeout=2000)
                    adresse_complete = adresse_complete.strip()
                    
                    match = re.search(r'\d{5}\s+(.+?)(?:,|$)', adresse_complete)
                    if match:
                        ville = match.group(1).strip()
                    
                    if ville == "N/A":
                        parts = adresse_complete.split(',')
                        for part in reversed(parts):
                            part = part.strip()
                            if part.lower() != 'france' and len(part) > 2:
                                ville = re.sub(r'^\d{5}\s*', '', part).strip()
                                break
            except:
                pass
            
            return {
                'nom': nom.strip(),
                'telephone': telephone.strip(),
                'site_web': site_web.strip(),
                'ville': ville.strip(),
                'adresse': adresse_complete.strip()
            }
        except:
            return None
    
    def save_to_excel(self, filename=None):
        """Sauvegarde en Excel avec mise en forme"""
        if not self.results:
            print("⚠️ Aucun résultat à sauvegarder")
            return
        
        if not filename:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"prospects_sans_site_{timestamp}.xlsx"
        
        wb = Workbook()
        ws = wb.active
        ws.title = "Prospects sans site"
        
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=12)
        header_alignment = Alignment(horizontal="center", vertical="center")
        
        headers = ['Nom', 'Téléphone', 'Adresse', 'Ville', 'Statut']
        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_num)
            cell.value = header
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_alignment
        
        ws.column_dimensions['A'].width = 40
        ws.column_dimensions['B'].width = 18
        ws.column_dimensions['C'].width = 50
        ws.column_dimensions['D'].width = 20
        ws.column_dimensions['E'].width = 20
        
        for row_num, business in enumerate(self.results, 2):
            ws.cell(row=row_num, column=1, value=business['nom'])
            ws.cell(row=row_num, column=2, value=business['telephone'])
            ws.cell(row=row_num, column=3, value=business['adresse'])
            ws.cell(row=row_num, column=4, value=business['ville'])
            ws.cell(row=row_num, column=5, value="À contacter")
            
            for col_num in range(1, 6):
                cell = ws.cell(row=row_num, column=col_num)
                cell.alignment = Alignment(vertical="center", wrap_text=True)
        
        ws.freeze_panes = "A2"
        wb.save(filename)
        
        print(f"\n💾 Fichier Excel sauvegardé: {filename}")
        print(f"📊 {len(self.results)} entreprises SANS site exportées")

# --- FONCTION PRINCIPALE SIMPLE ---
async def main_simple():
    """
    Scraping simplifié: 1 métier à la fois, 100 prospects
    """
    
    # Liste des villes du 92 (toutes les 36 communes)
    villes_92 = [
        'Boulogne-Billancourt', 'Nanterre', 'Asnières-sur-Seine', 'Colombes', 
        'Courbevoie', 'Rueil-Malmaison', 'Levallois-Perret', 'Issy-les-Moulineaux', 
        'Clichy', 'Antony', 'Neuilly-sur-Seine', 'Clamart', 'Gennevilliers', 
        'Suresnes', 'Meudon', 'Montrouge', 'Puteaux', 'Bagneux', 'Châtillon', 
        'Châtenay-Malabry', 'Malakoff', 'Sceaux', 'Bois-Colombes', 'Saint-Cloud', 
        'Fontenay-aux-Roses', 'Vanves', 'Le Plessis-Robinson', 'La Garenne-Colombes', 
        'Bourg-la-Reine', 'Villeneuve-la-Garenne', 'Chaville', 'Sèvres', 'Garches', 
        'Ville-d\'Avray', 'Vaucresson', 'Marnes-la-Coquette'
    ]
    
    all_results = []
    seen_businesses = set()
    villes_utilisees = []
    
    TARGET = 100  # Objectif: 100 prospects sans site
    found_count = 0
    
    print("=" * 80)
    print(f"🚀 SCRAPER SIMPLE - MÉTIER: {METIER.upper()}")
    print("=" * 80)
    print(f"🎯 Objectif: {TARGET} prospects SANS site")
    print("=" * 80)
    print()
    
    # Parcourir les villes jusqu'à atteindre l'objectif
    for ville in villes_92:
        # Vérifier si objectif atteint
        if found_count >= TARGET:
            print(f"\n✅ OBJECTIF ATTEINT: {found_count}/{TARGET} {METIER}s trouvés!")
            break
        
        restant = TARGET - found_count
        
        print(f"\n{'─' * 80}")
        print(f"📍 Ville: {ville} | Métier: {METIER} | Progression: {found_count}/{TARGET}")
        print(f"🎯 Cherche encore {restant} {METIER}(s) sans site")
        print(f"{'─' * 80}")
        
        search_term = METIER
        location = f"{ville} 92"
        # Limite à 100 entreprises vérifiées par ville
        max_per_query = min(100, restant * 3)
        
        scraper = GoogleMapsScraper()
        await scraper.scrape(search_term, location, max_per_query)
        
        # Compter nouveaux résultats uniques
        new_results_this_city = 0
        
        for business in scraper.results:
            identifier = (business['nom'].lower().strip(), business['telephone'])
            
            if identifier not in seen_businesses:
                seen_businesses.add(identifier)
                all_results.append(business)
                found_count += 1
                new_results_this_city += 1
                
                if found_count >= TARGET:
                    break
        
        # Enregistrer ville si résultats trouvés
        if new_results_this_city > 0:
            villes_utilisees.append(ville)
            print(f"✅ {new_results_this_city} nouveau(x) {METIER}(s) trouvé(s) à {ville}")
        else:
            print(f"⚠️ Aucun {METIER} sans site trouvé à {ville}")
        
        print(f"📊 Total {METIER}s: {found_count}/{TARGET}")
        
        # Pause entre les villes
        if found_count < TARGET:
            print("⏳ Pause de 5 secondes...")
            await asyncio.sleep(5)
    
    # Rapport final
    print(f"\n{'=' * 80}")
    print(f"🎉 EXTRACTION TERMINÉE - {METIER.upper()}")
    print(f"{'=' * 80}")
    print(f"📊 Total prospects sans site: {found_count}/{TARGET}")
    print(f"🏙️  Villes utilisées ({len(villes_utilisees)}): {', '.join(villes_utilisees[:10])}")
    if len(villes_utilisees) > 10:
        print(f"     + {len(villes_utilisees) - 10} autres villes...")
    print()
    
    # Sauvegarde
    if all_results:
        final_scraper = GoogleMapsScraper()
        final_scraper.results = all_results
        
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        metier_clean = METIER.replace(' ', '_').replace('é', 'e')
        filename = f"PROSPECTS_92_{metier_clean.upper()}_{timestamp}.xlsx"
        final_scraper.save_to_excel(filename=filename)
        
        # Fichier récap villes
        recap_filename = f"RECAP_{metier_clean.upper()}_{timestamp}.txt"
        with open(recap_filename, 'w', encoding='utf-8') as f:
            f.write("=" * 80 + "\n")
            f.write(f"RÉCAPITULATIF - {METIER.upper()}\n")
            f.write("=" * 80 + "\n\n")
            f.write(f"Résultats: {found_count}/{TARGET}\n\n")
            f.write("Villes utilisées:\n")
            f.write("-" * 80 + "\n")
            for ville in villes_utilisees:
                f.write(f"  ✓ {ville}\n")
        
        print(f"📝 Récapitulatif sauvegardé: {recap_filename}")
    else:
        print("⚠️ Aucun résultat")
    
    print(f"\n{'=' * 80}")
    print("✅ SCRIPT TERMINÉ")
    print(f"{'=' * 80}")

if __name__ == "__main__":
    try:
        asyncio.run(main_simple())
    except KeyboardInterrupt:
        print("\n⚠️ Arrêt manuel")
    except Exception as e:
        print(f"❌ Erreur: {e}")