from bs4 import BeautifulSoup
import requests
import ftfy  # pip install ftfy
from urllib.parse import urljoin, urlparse
import os


url = "https://luseogroup.com/index-fr.html"

base_folder = "c:/Users/Yahya/Luseo_IA/prompt"
os.makedirs(base_folder, exist_ok=True)
liens_file = "c:/Users/Yahya/Luseo_IA/liens.txt"

def sanitize_filename(href):
    # Utilise le chemin relatif pour nommer le fichier, remplace les / par _
    parsed = urlparse(href)
    if parsed.scheme in ("mailto", "tel"):  # skip mailto/tel
        return None
    path = parsed.path.lstrip("/")
    if not path:
        path = "index"
    filename = path.replace("/", "_")
    if filename.endswith(('.html', '.php')):
        filename = filename.rsplit('.', 1)[0]
    if not filename:
        filename = "index"
    return filename

def process_page(page_url, rel_href):
    # Filtre les extensions non HTML
    parsed_url = urlparse(page_url)
    ext = os.path.splitext(parsed_url.path)[1].lower()
    if ext and ext not in (".html", ".php", ""):
        print(f"Lien ignoré (non HTML) : {page_url}")
        return []
    try:
        html = requests.get(page_url, timeout=10).text
    except Exception as e:
        print(f"Erreur lors du téléchargement de {page_url}: {e}")
        return []
    try:
        soup = BeautifulSoup(html, "html.parser")
    except Exception as e:
        print(f"Erreur BeautifulSoup sur {page_url}: {e}")
        return []
    text = soup.get_text(separator="\n", strip=True)
    fixed_text = ftfy.fix_text(text)
    lines = [line.strip() for line in fixed_text.splitlines() if len(line.strip()) > 3]
    cleaned_text = "\n".join(lines)
    # Extraction des liens (href) en absolu
    links = []
    for a in soup.find_all('a', href=True):
        href = a['href']
        abs_url = urljoin(page_url, href)
        # Exclut mailto, tel, ancres, liens non HTML, et hors domaine
        if href.startswith('#') or href.startswith('mailto:') or href.startswith('tel:'):
            continue
        parsed_link = urlparse(abs_url)
        ext_link = os.path.splitext(parsed_link.path)[1].lower()
        if ext_link and ext_link not in (".html", ".php", ""):
            continue
        # Filtre domaine
        if parsed_link.netloc not in ("luseogroup.com", "www.luseogroup.com", ""):
            continue
        links.append(abs_url)
    # Sauvegarde texte
    filename = sanitize_filename(rel_href)
    if not filename:
        return links
    text_path = os.path.join(base_folder, f"{filename}.txt")
    with open(text_path, "w", encoding="utf-8") as f:
        f.write(cleaned_text)
    print(f"Page sauvegardée : {filename}")
    return links


# Initialisation du fichier de liens si besoin
if not os.path.exists(liens_file):
    # Scrape la page de départ et extrait les liens
    html = requests.get(url).text
    soup = BeautifulSoup(html, "html.parser")
    links = []
    rel_links = []
    for a in soup.find_all('a', href=True):
        href = a['href']
        abs_url = urljoin(url, href)
        parsed_link = urlparse(abs_url)
        if href.startswith('#') or href.startswith('mailto:') or href.startswith('tel:'):
            continue
        if parsed_link.netloc not in ("luseogroup.com", "www.luseogroup.com", ""):
            continue
        if abs_url not in links:
            links.append(abs_url)
            rel_links.append(href)
    # Ajoute la page de départ en premier
    with open(liens_file, "w", encoding="utf-8") as f:
        f.write(url + "\n")
        for l in links:
            f.write(l + "\n")

# Boucle principale de scraping
scraped = set()
while True:
    # Lis tous les liens connus
    with open(liens_file, "r", encoding="utf-8") as f:
        all_links = [line.strip() for line in f if line.strip()]
    # Cherche le premier lien non scrapé
    to_scrape = None
    for l in all_links:
        if l not in scraped:
            to_scrape = l
            break
    if not to_scrape:
        print("Tous les liens ont été scrapés.")
        break
    # Détermine le href relatif pour le nommage
    if to_scrape == url:
        rel_href = urlparse(url).path
    else:
        rel_href = urlparse(to_scrape).path
    # Scrape la page et récupère les nouveaux liens
    new_links = process_page(to_scrape, rel_href)
    scraped.add(to_scrape)
    # Ajoute les nouveaux liens au fichier s'ils ne sont pas déjà connus
    if new_links:
        with open(liens_file, "a", encoding="utf-8") as f:
            for l in new_links:
                if l not in all_links:
                    f.write(l + "\n")
