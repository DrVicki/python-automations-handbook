# Python Automation Practitioner's Handbook

## Table of Contents
1. [Introduction](#introduction)
2. [Setting Up Your Environment](#setting-up-your-environment)
3. [File System Automation](#file-system-automation)
4. [Web Scraping & Data Collection](#web-scraping--data-collection)
5. [Email Automation](#email-automation)
6. [Excel & CSV Processing](#excel--csv-processing)
7. [PDF Manipulation](#pdf-manipulation)
8. [Task Scheduling](#task-scheduling)
9. [Database Operations](#database-operations)
10. [API Integration](#api-integration)
11. [System Monitoring](#system-monitoring)
12. [Best Practices](#best-practices)

---

## Introduction

This handbook provides practical Python automation solutions for everyday tasks. Each section includes working code examples that you can adapt to your needs.

### Key Libraries We'll Use:
- **os, shutil**: File operations
- **requests**: HTTP requests
- **beautifulsoup4**: Web scraping
- **pandas**: Data manipulation
- **openpyxl**: Excel operations
- **PyPDF2**: PDF processing
- **schedule**: Task scheduling
- **smtplib**: Email sending
- **sqlite3**: Database operations

---

## Setting Up Your Environment

### 1. Create a Virtual Environment
```bash
python -m venv automation_env
source automation_env/bin/activate  # On Windows: automation_env\Scripts\activate
```

### 2. Install Required Packages
```bash
pip install pandas openpyxl beautifulsoup4 requests schedule PyPDF2 python-dotenv
```

### 3. Project Structure
```
automation_project/
├── scripts/
│   ├── file_automation.py
│   ├── web_scraper.py
│   └── email_sender.py
├── data/
│   ├── input/
│   └── output/
├── logs/
├── config/
│   └── settings.py
└── requirements.txt
```

---

## File System Automation

### 1. File Organizer
Automatically organize files by type into folders.

```python
import os
import shutil
from pathlib import Path
from datetime import datetime

class FileOrganizer:
    def __init__(self, source_dir):
        self.source_dir = Path(source_dir)
        self.file_mappings = {
            'images': ['.jpg', '.jpeg', '.png', '.gif', '.bmp', '.svg'],
            'documents': ['.pdf', '.doc', '.docx', '.txt', '.odt'],
            'spreadsheets': ['.xls', '.xlsx', '.csv'],
            'videos': ['.mp4', '.avi', '.mkv', '.mov'],
            'audio': ['.mp3', '.wav', '.flac', '.aac'],
            'archives': ['.zip', '.rar', '.7z', '.tar', '.gz']
        }

    def organize(self):
        """Organize files into categorized folders"""
        for file_path in self.source_dir.iterdir():
            if file_path.is_file():
                file_category = self._get_category(file_path.suffix.lower())
                if file_category:
                    self._move_file(file_path, file_category)

    def _get_category(self, extension):
        """Determine file category based on extension"""
        for category, extensions in self.file_mappings.items():
            if extension in extensions:
                return category
        return 'others'

    def _move_file(self, file_path, category):
        """Move file to appropriate category folder"""
        dest_dir = self.source_dir / category
        dest_dir.mkdir(exist_ok=True)

        dest_path = dest_dir / file_path.name
        if dest_path.exists():
            # Add timestamp if file already exists
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
            dest_path = dest_dir / f"{file_path.stem}_{timestamp}{file_path.suffix}"

        shutil.move(str(file_path), str(dest_path))
        print(f"Moved: {file_path.name} -> {category}/")

# Usage
organizer = FileOrganizer('/path/to/downloads')
organizer.organize()
```

### 2. Bulk File Renamer
Rename multiple files with patterns.

```python
import os
import re
from pathlib import Path

class BulkRenamer:
    def __init__(self, directory):
        self.directory = Path(directory)

    def rename_with_pattern(self, pattern, replacement, file_extension=None):
        """Rename files matching a pattern"""
        for file_path in self.directory.iterdir():
            if file_path.is_file():
                if file_extension and not file_path.suffix == file_extension:
                    continue

                new_name = re.sub(pattern, replacement, file_path.name)
                if new_name != file_path.name:
                    new_path = self.directory / new_name
                    file_path.rename(new_path)
                    print(f"Renamed: {file_path.name} -> {new_name}")

    def add_prefix(self, prefix, file_extension=None):
        """Add prefix to file names"""
        for file_path in self.directory.iterdir():
            if file_path.is_file():
                if file_extension and not file_path.suffix == file_extension:
                    continue

                new_name = f"{prefix}{file_path.name}"
                new_path = self.directory / new_name
                file_path.rename(new_path)
                print(f"Renamed: {file_path.name} -> {new_name}")

    def sequential_rename(self, base_name, start_num=1, file_extension=None):
        """Rename files sequentially"""
        counter = start_num
        for file_path in sorted(self.directory.iterdir()):
            if file_path.is_file():
                if file_extension and not file_path.suffix == file_extension:
                    continue

                new_name = f"{base_name}_{counter:03d}{file_path.suffix}"
                new_path = self.directory / new_name
                file_path.rename(new_path)
                print(f"Renamed: {file_path.name} -> {new_name}")
                counter += 1

# Usage examples
renamer = BulkRenamer('/path/to/files')
renamer.rename_with_pattern(r'IMG_', 'Photo_', '.jpg')
renamer.add_prefix('2024_', '.pdf')
renamer.sequential_rename('Document', start_num=1, file_extension='.txt')
```

### 3. Directory Watcher
Monitor directory for changes and trigger actions.

```python
import time
from pathlib import Path
from datetime import datetime
import json

class DirectoryWatcher:
    def __init__(self, watch_dir, interval=1):
        self.watch_dir = Path(watch_dir)
        self.interval = interval
        self.file_states = {}
        self.callbacks = {
            'created': [],
            'modified': [],
            'deleted': []
        }

    def on_created(self, callback):
        """Register callback for file creation"""
        self.callbacks['created'].append(callback)

    def on_modified(self, callback):
        """Register callback for file modification"""
        self.callbacks['modified'].append(callback)

    def on_deleted(self, callback):
        """Register callback for file deletion"""
        self.callbacks['deleted'].append(callback)

    def _get_file_state(self, file_path):
        """Get current state of a file"""
        try:
            stat = file_path.stat()
            return {
                'exists': True,
                'size': stat.st_size,
                'modified': stat.st_mtime
            }
        except FileNotFoundError:
            return {'exists': False}

    def _check_changes(self):
        """Check for changes in directory"""
        current_files = set()

        # Check existing and new files
        for file_path in self.watch_dir.rglob('*'):
            if file_path.is_file():
                current_files.add(str(file_path))
                current_state = self._get_file_state(file_path)

                if str(file_path) not in self.file_states:
                    # New file created
                    self.file_states[str(file_path)] = current_state
                    self._trigger_callbacks('created', file_path)
                else:
                    # Check if modified
                    old_state = self.file_states[str(file_path)]
                    if (current_state['size'] != old_state['size'] or 
                        current_state['modified'] != old_state['modified']):
                        self.file_states[str(file_path)] = current_state
                        self._trigger_callbacks('modified', file_path)

        # Check for deleted files
        for file_path in list(self.file_states.keys()):
            if file_path not in current_files:
                del self.file_states[file_path]
                self._trigger_callbacks('deleted', Path(file_path))

    def _trigger_callbacks(self, event_type, file_path):
        """Trigger registered callbacks"""
        for callback in self.callbacks[event_type]:
            try:
                callback(file_path)
            except Exception as e:
                print(f"Error in callback: {e}")

    def start(self, duration=None):
        """Start watching directory"""
        print(f"Watching directory: {self.watch_dir}")
        start_time = time.time()

        try:
            while True:
                self._check_changes()
                time.sleep(self.interval)

                if duration and (time.time() - start_time) > duration:
                    break
        except KeyboardInterrupt:
            print("\nStopping directory watcher")

# Usage example
def on_file_created(file_path):
    print(f"New file created: {file_path}")
    # Add your automation logic here

def on_file_modified(file_path):
    print(f"File modified: {file_path}")
    # Add your automation logic here

def on_file_deleted(file_path):
    print(f"File deleted: {file_path}")
    # Add your automation logic here

watcher = DirectoryWatcher('/path/to/watch')
watcher.on_created(on_file_created)
watcher.on_modified(on_file_modified)
watcher.on_deleted(on_file_deleted)

# Start watching (runs indefinitely unless duration specified)
watcher.start(duration=60)  # Watch for 60 seconds
```

---

## Web Scraping & Data Collection

### 1. Web Scraper with Error Handling
Robust web scraper for collecting data.

```python
import requests
from bs4 import BeautifulSoup
import pandas as pd
import time
from urllib.parse import urljoin, urlparse
import logging

class WebScraper:
    def __init__(self, base_url, delay=1):
        self.base_url = base_url
        self.delay = delay
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        })

        # Setup logging
        logging.basicConfig(level=logging.INFO)
        self.logger = logging.getLogger(__name__)

    def fetch_page(self, url):
        """Fetch a web page with retry logic"""
        max_retries = 3
        for attempt in range(max_retries):
            try:
                response = self.session.get(url, timeout=10)
                response.raise_for_status()
                time.sleep(self.delay)  # Be respectful
                return response
            except requests.RequestException as e:
                self.logger.warning(f"Attempt {attempt + 1} failed: {e}")
                if attempt == max_retries - 1:
                    raise
                time.sleep(2 ** attempt)  # Exponential backoff

    def parse_table_data(self, url, table_class=None):
        """Extract table data from a webpage"""
        response = self.fetch_page(url)
        soup = BeautifulSoup(response.content, 'html.parser')

        # Find table
        if table_class:
            table = soup.find('table', class_=table_class)
        else:
            table = soup.find('table')

        if not table:
            raise ValueError("No table found on the page")

        # Extract headers
        headers = []
        for th in table.find_all('th'):
            headers.append(th.text.strip())

        # Extract rows
        rows = []
        for tr in table.find_all('tr')[1:]:  # Skip header row
            row_data = []
            for td in tr.find_all('td'):
                row_data.append(td.text.strip())
            if row_data:
                rows.append(row_data)

        # Create DataFrame
        df = pd.DataFrame(rows, columns=headers if headers else None)
        return df

    def scrape_multiple_pages(self, url_pattern, start_page=1, end_page=5):
        """Scrape data from multiple pages"""
        all_data = []

        for page in range(start_page, end_page + 1):
            url = url_pattern.format(page=page)
            self.logger.info(f"Scraping page {page}: {url}")

            try:
                df = self.parse_table_data(url)
                df['page'] = page
                all_data.append(df)
            except Exception as e:
                self.logger.error(f"Failed to scrape page {page}: {e}")
                continue

        if all_data:
            return pd.concat(all_data, ignore_index=True)
        return pd.DataFrame()

    def extract_links(self, url, link_pattern=None):
        """Extract all links from a page"""
        response = self.fetch_page(url)
        soup = BeautifulSoup(response.content, 'html.parser')

        links = []
        for link in soup.find_all('a', href=True):
            href = link['href']
            absolute_url = urljoin(url, href)

            if link_pattern and not re.search(link_pattern, absolute_url):
                continue

            links.append({
                'text': link.text.strip(),
                'url': absolute_url
            })

        return pd.DataFrame(links)

# Usage example
scraper = WebScraper('https://example.com')

# Scrape a single table
df = scraper.parse_table_data('https://example.com/data')
df.to_csv('scraped_data.csv', index=False)

# Scrape multiple pages
all_data = scraper.scrape_multiple_pages(
    'https://example.com/data?page={page}',
    start_page=1,
    end_page=10
)
all_data.to_excel('all_pages_data.xlsx', index=False)
```
