#!/usr/bin/env python3
"""
Crawler de fichiers en arrière-plan
Surveille les répertoires et indexe automatiquement les nouveaux fichiers
"""

import os
import sqlite3
import hashlib
import mimetypes
import json
import time
import signal
import sys
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Set
import logging
from threading import Thread, Event
import argparse
import yaml

# Imports pour l'extraction (même que avant)
try:
    import magic
    HAS_MAGIC = True
except ImportError:
    HAS_MAGIC = False

try:
    from docx import Document
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    import PyPDF2
    HAS_PYPDF2 = True
except ImportError:
    HAS_PYPDF2 = False

try:
    import ezdxf
    HAS_EZDXF = True
except ImportError:
    HAS_EZDXF = False

try:
    from watchdog.observers import Observer
    from watchdog.events import FileSystemEventHandler
    HAS_WATCHDOG = True
except ImportError:
    HAS_WATCHDOG = False
    print("Warning: watchdog not installed. Real-time monitoring disabled.")

# Configuration du logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('crawler.log'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

class FileExtractor:
    """Extracteur de contenu multi-formats (même que avant)"""
    
    def __init__(self):
        self.magic_mime = magic.Magic(mime=True) if HAS_MAGIC else None
    
    def get_file_type(self, filepath: str) -> str:
        if HAS_MAGIC:
            return self.magic_mime.from_file(filepath)
        else:
            return mimetypes.guess_type(filepath)[0] or 'unknown'
    
    def extract_text_docx(self, filepath: str) -> str:
        if not HAS_DOCX:
            return "docx library not available"
        
        try:
            doc = Document(filepath)
            text = []
            for paragraph in doc.paragraphs:
                text.append(paragraph.text)
            return '\n'.join(text)
        except Exception as e:
            logger.error(f"Error extracting DOCX {filepath}: {e}")
            return f"Error: {str(e)}"
    
    def extract_text_xlsx(self, filepath: str) -> str:
        if not HAS_OPENPYXL:
            return "openpyxl library not available"
        
        try:
            wb = openpyxl.load_workbook(filepath, data_only=True)
            text = []
            for sheet_name in wb.sheetnames:
                sheet = wb[sheet_name]
                text.append(f"Sheet: {sheet_name}")
                for row in sheet.iter_rows(values_only=True):
                    row_text = [str(cell) if cell is not None else "" for cell in row]
                    if any(row_text):
                        text.append(" | ".join(row_text))
            return '\n'.join(text)
        except Exception as e:
            logger.error(f"Error extracting XLSX {filepath}: {e}")
            return f"Error: {str(e)}"
    
    def extract_text_pdf(self, filepath: str) -> str:
        if not HAS_PYPDF2:
            return "PyPDF2 library not available"
        
        try:
            with open(filepath, 'rb') as file:
                pdf_reader = PyPDF2.PdfReader(file)
                text = []
                for page in pdf_reader.pages:
                    text.append(page.extract_text())
                return '\n'.join(text)
        except Exception as e:
            logger.error(f"Error extracting PDF {filepath}: {e}")
            return f"Error: {str(e)}"
    
    def extract_text_dwg(self, filepath: str) -> str:
        if not HAS_EZDXF:
            return "ezdxf library not available"
        
        try:
            doc = ezdxf.readfile(filepath)
            info = []
            info.append(f"Version: {doc.dxfversion}")
            info.append(f"Units: {doc.units}")
            
            layers = list(doc.layers)
            info.append(f"Layers: {len(layers)}")
            for layer in layers[:10]:
                info.append(f"  - {layer.dxf.name}")
            
            msp = doc.modelspace()
            entities = list(msp)
            info.append(f"Entities: {len(entities)}")
            
            return '\n'.join(info)
        except Exception as e:
            logger.error(f"Error extracting DWG {filepath}: {e}")
            return f"Error: {str(e)}"
    
    def extract_text_plain(self, filepath: str) -> str:
        try:
            encodings = ['utf-8', 'latin-1', 'cp1252', 'iso-8859-1']
            for encoding in encodings:
                try:
                    with open(filepath, 'r', encoding=encoding) as f:
                        content = f.read()
                        return content[:10000] + ("..." if len(content) > 10000 else "")
                except UnicodeDecodeError:
                    continue
            return "Unable to decode file"
        except Exception as e:
            logger.error(f"Error extracting text {filepath}: {e}")
            return f"Error: {str(e)}"
    
    def extract_content(self, filepath: str) -> str:
        file_type = self.get_file_type(filepath)
        extension = Path(filepath).suffix.lower()
        
        if 'word' in file_type or extension in ['.docx', '.doc']:
            return self.extract_text_docx(filepath)
        elif 'excel' in file_type or 'spreadsheet' in file_type or extension in ['.xlsx', '.xls']:
            return self.extract_text_xlsx(filepath)
        elif 'pdf' in file_type or extension == '.pdf':
            return self.extract_text_pdf(filepath)
        elif extension in ['.dwg', '.dxf']:
            return self.extract_text_dwg(filepath)
        elif 'text' in file_type or extension in ['.txt', '.py', '.js', '.html', '.css', '.json', '.xml']:
            return self.extract_text_plain(filepath)
        else:
            return f"Unsupported file type: {file_type}"

class FileChangeHandler(FileSystemEventHandler):
    """Handler pour surveiller les changements de fichiers"""
    
    def __init__(self, crawler):
        self.crawler = crawler
        self.processed_files = set()
        
    def on_created(self, event):
        if not event.is_directory:
            self.process_file(event.src_path, "created")
    
    def on_modified(self, event):
        if not event.is_directory:
            self.process_file(event.src_path, "modified")
    
    def on_moved(self, event):
        if not event.is_directory:
            # Supprimer l'ancienne entrée
            self.crawler.remove_file_from_index(event.src_path)
            # Ajouter la nouvelle
            self.process_file(event.dest_path, "moved")
    
    def on_deleted(self, event):
        if not event.is_directory:
            self.crawler.remove_file_from_index(event.src_path)
    
    def process_file(self, filepath: str, action: str):
        """Process a file change"""
        # Éviter les doublons rapides
        if filepath in self.processed_files:
            return
        
        self.processed_files.add(filepath)
        
        # Attendre un peu pour éviter les fichiers en cours d'écriture
        time.sleep(1)
        
        if self.crawler.should_index_file(filepath):
            logger.info(f"File {action}: {filepath}")
            self.crawler.index_file(filepath)
        
        # Nettoyer le set après un délai
        Thread(target=self.cleanup_processed, args=(filepath,)).start()
    
    def cleanup_processed(self, filepath: str):
        time.sleep(30)  # Attendre 30 secondes
        self.processed_files.discard(filepath)

class BackgroundCrawler:
    """Crawler en arrière-plan avec surveillance temps réel"""
    
    def __init__(self, config_path: str = "crawler_config.yaml"):
        self.config = self.load_config(config_path)
        self.db_path = self.config.get('database', 'file_index.db')
        self.extractor = FileExtractor()
        self.stop_event = Event()
        self.observers = []
        self.ignore_rules = {}  # Cache des règles d'exclusion par répertoire
        
        self.init_database()
        self.setup_signal_handlers()
        
    def load_config(self, config_path: str) -> Dict:
        """Charge la configuration depuis un fichier YAML"""
        default_config = {
            'database': 'file_index.db',
            'watch_directories': [],
            'extensions': ['.docx', '.doc', '.xlsx', '.xls', '.pdf', '.dwg', '.dxf', '.txt'],
            'scan_interval': 3600,  # 1 heure
            'max_file_size': 100 * 1024 * 1024,  # 100MB
            'ignore_patterns': ['.*', '~*', '__pycache__', '*.tmp'],
            'crawlerignore_file': '.crawlerignore',  # Nom du fichier d'exclusion
            'respect_gitignore': True  # Respecter aussi .gitignore
        }
        
        if os.path.exists(config_path):
            try:
                with open(config_path, 'r') as f:
                    user_config = yaml.safe_load(f)
                    default_config.update(user_config)
            except Exception as e:
                logger.error(f"Error loading config: {e}")
        else:
            # Créer le fichier de config par défaut
            with open(config_path, 'w') as f:
                yaml.dump(default_config, f, default_flow_style=False)
            logger.info(f"Created default config file: {config_path}")
        
        return default_config
    
    def setup_signal_handlers(self):
        """Configure les gestionnaires de signaux pour arrêt propre"""
        signal.signal(signal.SIGINT, self.signal_handler)
        signal.signal(signal.SIGTERM, self.signal_handler)
    
    def signal_handler(self, signum, frame):
        """Gestionnaire d'arrêt propre"""
        logger.info(f"Received signal {signum}, shutting down...")
        self.stop()
    
    def init_database(self):
        """Initialise la base de données"""
        conn = sqlite3.connect(self.db_path)
        cursor = conn.cursor()
        
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS files (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                filepath TEXT UNIQUE NOT NULL,
                filename TEXT NOT NULL,
                file_size INTEGER,
                file_type TEXT,
                hash_md5 TEXT,
                content TEXT,
                created_date TEXT,
                modified_date TEXT,
                indexed_date TEXT
            )
        """)
        
        # Index pour améliorer les performances de recherche
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_filename ON files(filename)")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_file_type ON files(file_type)")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_modified_date ON files(modified_date)")
        
        conn.commit()
        conn.close()
    
    def load_ignore_rules(self, directory: str) -> List[str]:
        """Charge les règles d'exclusion pour un répertoire donné"""
        ignore_rules = []
        
        # Charger .crawlerignore
        crawlerignore_path = os.path.join(directory, self.config.get('crawlerignore_file', '.crawlerignore'))
        if os.path.exists(crawlerignore_path):
            try:
                with open(crawlerignore_path, 'r', encoding='utf-8') as f:
                    for line in f:
                        line = line.strip()
                        # Ignorer les commentaires et lignes vides
                        if line and not line.startswith('#'):
                            ignore_rules.append(line)
                logger.info(f"Loaded {len(ignore_rules)} rules from {crawlerignore_path}")
            except Exception as e:
                logger.error(f"Error reading {crawlerignore_path}: {e}")
        
        # Charger .gitignore si activé
        if self.config.get('respect_gitignore', True):
            gitignore_path = os.path.join(directory, '.gitignore')
            if os.path.exists(gitignore_path):
                try:
                    with open(gitignore_path, 'r', encoding='utf-8') as f:
                        gitignore_rules = []
                        for line in f:
                            line = line.strip()
                            if line and not line.startswith('#'):
                                gitignore_rules.append(line)
                        ignore_rules.extend(gitignore_rules)
                        logger.info(f"Loaded {len(gitignore_rules)} additional rules from {gitignore_path}")
                except Exception as e:
                    logger.error(f"Error reading {gitignore_path}: {e}")
        
        # Cache les règles pour ce répertoire
        self.ignore_rules[directory] = ignore_rules
        return ignore_rules
    
    def is_path_ignored(self, filepath: str) -> bool:
        """Vérifie si un chemin doit être ignoré selon les règles"""
        import fnmatch
        
        # Trouver le répertoire parent le plus proche avec des règles
        current_dir = os.path.dirname(filepath)
        relative_path = None
        applicable_rules = []
        
        # Remonter dans l'arborescence pour trouver les fichiers d'exclusion
        while current_dir and current_dir != os.path.dirname(current_dir):
            if current_dir not in self.ignore_rules:
                self.load_ignore_rules(current_dir)
            
            rules = self.ignore_rules.get(current_dir, [])
            if rules:
                # Calculer le chemin relatif depuis ce répertoire
                try:
                    relative_path = os.path.relpath(filepath, current_dir)
                    applicable_rules.extend(rules)
                except ValueError:
                    # Peut arriver avec des chemins sur des lecteurs différents
                    pass
            
            current_dir = os.path.dirname(current_dir)
        
        if not applicable_rules or not relative_path:
            return False
    
    def should_index_file(self, filepath: str) -> bool:
        """Détermine si un fichier doit être indexé"""
        # Vérifier les règles d'exclusion (.crawlerignore / .gitignore)
        if self.is_path_ignored(filepath):
            return False
        
        # Vérifier l'extension
        extension = Path(filepath).suffix.lower()
        if extension not in self.config['extensions']:
            return False
        
        # Vérifier la taille
        try:
            file_size = os.path.getsize(filepath)
            if file_size > self.config['max_file_size']:
                return False
        except OSError:
            return False
        
        # Vérifier les patterns à ignorer (config globale)
        filename = os.path.basename(filepath)
        for pattern in self.config['ignore_patterns']:
            if filename.startswith(pattern.replace('*', '')):
                return False
        
        return True
        
        # Normaliser le chemin relatif (utiliser / pour la compatibilité)
        relative_path = relative_path.replace(os.sep, '/')
        filename = os.path.basename(filepath)
        
        # Tester chaque règle
        for rule in applicable_rules:
            if not rule:
                continue
            
            # Normaliser la règle
            rule = rule.replace(os.sep, '/')
            
            # Règle de négation (commence par !)
            is_negation = rule.startswith('!')
            if is_negation:
                rule = rule[1:]
            
            matched = False
            
            # Test avec le chemin complet
            if fnmatch.fnmatch(relative_path, rule):
                matched = True
            # Test avec juste le nom de fichier
            elif fnmatch.fnmatch(filename, rule):
                matched = True
            # Test si c'est un répertoire (règle se termine par /)
            elif rule.endswith('/') and os.path.isdir(filepath):
                dir_rule = rule[:-1]
                if fnmatch.fnmatch(relative_path, dir_rule) or fnmatch.fnmatch(filename, dir_rule):
                    matched = True
            # Test pour les patterns de répertoire
            elif '/' not in rule and relative_path.split('/')[0] == rule:
                matched = True
            
            if matched:
                if is_negation:
                    return False  # Règle de négation : ne pas ignorer
                else:
                    logger.debug(f"Ignored by rule '{rule}': {filepath}")
                    return True   # Ignorer ce fichier/répertoire
        
        return False
        """Détermine si un fichier doit être indexé"""
        # Vérifier l'extension
        extension = Path(filepath).suffix.lower()
        if extension not in self.config['extensions']:
            return False
        
        # Vérifier la taille
        try:
            file_size = os.path.getsize(filepath)
            if file_size > self.config['max_file_size']:
                return False
        except OSError:
            return False
        
        # Vérifier les patterns à ignorer
        filename = os.path.basename(filepath)
        for pattern in self.config['ignore_patterns']:
            if filename.startswith(pattern.replace('*', '')):
                return False
        
        return True
    
    def calculate_file_hash(self, filepath: str) -> str:
        """Calcule le hash MD5 du fichier"""
        try:
            hash_md5 = hashlib.md5()
            with open(filepath, "rb") as f:
                for chunk in iter(lambda: f.read(4096), b""):
                    hash_md5.update(chunk)
            return hash_md5.hexdigest()
        except Exception as e:
            logger.error(f"Error calculating hash for {filepath}: {e}")
            return "error"
    
    def index_file(self, filepath: str) -> bool:
        """Indexe un fichier"""
        try:
            if not os.path.exists(filepath):
                return False
            
            # Vérifier si le fichier a changé
            stat = os.stat(filepath)
            new_hash = self.calculate_file_hash(filepath)
            
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            
            # Vérifier si le fichier existe déjà
            cursor.execute("SELECT hash_md5 FROM files WHERE filepath = ?", (filepath,))
            result = cursor.fetchone()
            
            if result and result[0] == new_hash:
                conn.close()
                return False  # Fichier inchangé
            
            # Extraire le contenu
            content = self.extractor.extract_content(filepath)
            
            # Métadonnées
            metadata = {
                'filepath': filepath,
                'filename': os.path.basename(filepath),
                'file_size': stat.st_size,
                'file_type': self.extractor.get_file_type(filepath),
                'hash_md5': new_hash,
                'content': content,
                'created_date': datetime.fromtimestamp(stat.st_ctime).isoformat(),
                'modified_date': datetime.fromtimestamp(stat.st_mtime).isoformat(),
                'indexed_date': datetime.now().isoformat()
            }
            
            # Sauvegarder
            cursor.execute("""
                INSERT OR REPLACE INTO files 
                (filepath, filename, file_size, file_type, hash_md5, content, 
                 created_date, modified_date, indexed_date)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                metadata['filepath'], metadata['filename'], metadata['file_size'],
                metadata['file_type'], metadata['hash_md5'], metadata['content'],
                metadata['created_date'], metadata['modified_date'], metadata['indexed_date']
            ))
            
            conn.commit()
            conn.close()
            
            logger.info(f"Indexed: {filepath}")
            return True
            
        except Exception as e:
            logger.error(f"Error indexing {filepath}: {e}")
            return False
    
    def remove_file_from_index(self, filepath: str):
        """Supprime un fichier de l'index"""
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            cursor.execute("DELETE FROM files WHERE filepath = ?", (filepath,))
            conn.commit()
            conn.close()
            logger.info(f"Removed from index: {filepath}")
        except Exception as e:
            logger.error(f"Error removing {filepath} from index: {e}")
    
    def initial_scan(self):
        """Scan initial de tous les répertoires"""
        logger.info("Starting initial scan...")
        
        for directory in self.config['watch_directories']:
            if os.path.exists(directory):
                logger.info(f"Scanning directory: {directory}")
                self.scan_directory(directory)
            else:
                logger.warning(f"Directory not found: {directory}")
        
        logger.info("Initial scan completed")
    
    def scan_directory(self, directory: str):
        """Scan un répertoire"""
        for root, dirs, files in os.walk(directory):
            if self.stop_event.is_set():
                break
            
            # Filtrer les répertoires à ignorer
            dirs[:] = [d for d in dirs if not self.is_path_ignored(os.path.join(root, d))]
                
            for file in files:
                filepath = os.path.join(root, file)
                
                if self.should_index_file(filepath):
                    self.index_file(filepath)
    
    def start_watching(self):
        """Démarre la surveillance temps réel"""
        if not HAS_WATCHDOG:
            logger.warning("Watchdog not available, real-time monitoring disabled")
            return
        
        logger.info("Starting real-time file monitoring...")
        
        for directory in self.config['watch_directories']:
            if os.path.exists(directory):
                observer = Observer()
                handler = FileChangeHandler(self)
                observer.schedule(handler, directory, recursive=True)
                observer.start()
                self.observers.append(observer)
                logger.info(f"Watching directory: {directory}")
    
    def periodic_scan(self):
        """Scan périodique pour attraper les changements manqués"""
        while not self.stop_event.is_set():
            try:
                self.stop_event.wait(self.config['scan_interval'])
                if not self.stop_event.is_set():
                    logger.info("Starting periodic scan...")
                    self.initial_scan()
            except Exception as e:
                logger.error(f"Error in periodic scan: {e}")
    
    def run(self):
        """Démarre le crawler en arrière-plan"""
        logger.info("Starting background crawler...")
        
        # Scan initial
        self.initial_scan()
        
        # Démarrer la surveillance temps réel
        self.start_watching()
        
        # Démarrer le scan périodique dans un thread séparé
        periodic_thread = Thread(target=self.periodic_scan)
        periodic_thread.daemon = True
        periodic_thread.start()
        
        logger.info("Background crawler running. Press Ctrl+C to stop.")
        
        try:
            while not self.stop_event.is_set():
                time.sleep(1)
        except KeyboardInterrupt:
            self.stop()
    
    def stop(self):
        """Arrête le crawler"""
        logger.info("Stopping background crawler...")
        self.stop_event.set()
        
        # Arrêter les observateurs
        for observer in self.observers:
            observer.stop()
            observer.join()
        
        logger.info("Background crawler stopped")

def main():
    """Point d'entrée principal"""
    parser = argparse.ArgumentParser(description="Background File Crawler")
    parser.add_argument('--config', '-c', default='crawler_config.yaml',
                       help='Configuration file path')
    parser.add_argument('--scan-only', action='store_true',
                       help='Run initial scan only (no continuous monitoring)')
    
    args = parser.parse_args()
    
    crawler = BackgroundCrawler(args.config)
    
    if args.scan_only:
        crawler.initial_scan()
    else:
        crawler.run()

if __name__ == "__main__":
    main()

ignore_path = ".crawlerignore"
if os.path.exists(ignore_path):
    with open(ignore_path, "r", encoding="utf-8") as f:
        ignore_patterns = [line.strip() for line in f if line.strip() and not line.startswith("#")]
    print(f"[DEBUG] Patterns d'exclusion chargés: {ignore_patterns}")
else:
    print("[DEBUG] Aucun fichier .crawlerignore trouvé")