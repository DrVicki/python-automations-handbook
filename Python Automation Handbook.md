# Python Automation Practitioner's Handbook
By: Dr. Vicki Bealman | 2026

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

### 2. API Data Collector
Collect data from REST APIs with authentication and error handling.

```python
import requests
import json
import pandas as pd
from datetime import datetime
import time

class APICollector:
    def __init__(self, base_url, api_key=None):
        self.base_url = base_url
        self.session = requests.Session()
        if api_key:
            self.session.headers.update({'Authorization': f'Bearer {api_key}'})

    def get_data(self, endpoint, params=None):
        """Fetch data from API endpoint"""
        url = f"{self.base_url}/{endpoint}"

        try:
            response = self.session.get(url, params=params)
            response.raise_for_status()
            return response.json()
        except requests.RequestException as e:
            print(f"API request failed: {e}")
            return None

    def paginated_request(self, endpoint, page_param='page', per_page=100, max_pages=None):
        """Handle paginated API responses"""
        all_data = []
        page = 1

        while True:
            params = {page_param: page, 'per_page': per_page}
            data = self.get_data(endpoint, params)

            if not data or not isinstance(data, list) or len(data) == 0:
                break

            all_data.extend(data)

            if max_pages and page >= max_pages:
                break

            page += 1
            time.sleep(0.5)  # Rate limiting

        return all_data

    def save_to_file(self, data, filename, format='json'):
        """Save collected data to file"""
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')

        if format == 'json':
            filepath = f"{filename}_{timestamp}.json"
            with open(filepath, 'w') as f:
                json.dump(data, f, indent=2)
        elif format == 'csv':
            filepath = f"{filename}_{timestamp}.csv"
            df = pd.DataFrame(data)
            df.to_csv(filepath, index=False)
        elif format == 'excel':
            filepath = f"{filename}_{timestamp}.xlsx"
            df = pd.DataFrame(data)
            df.to_excel(filepath, index=False)

        print(f"Data saved to: {filepath}")
        return filepath

# Usage example
collector = APICollector('https://api.example.com', api_key='your_api_key')

# Single request
data = collector.get_data('users/profile')

# Paginated request
all_users = collector.paginated_request('users', max_pages=10)

# Save data
collector.save_to_file(all_users, 'users_data', format='excel')
```

---

## Email Automation

### 1. Email Sender with Attachments
Send emails programmatically with attachments.

```python
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders
import os
from datetime import datetime
import ssl

class EmailAutomation:
    def __init__(self, smtp_server, smtp_port, email, password):
        self.smtp_server = smtp_server
        self.smtp_port = smtp_port
        self.email = email
        self.password = password

    def send_email(self, recipient, subject, body, attachments=None, cc=None, bcc=None):
        """Send email with optional attachments"""
        msg = MIMEMultipart()
        msg['From'] = self.email
        msg['To'] = recipient
        msg['Subject'] = subject

        if cc:
            msg['Cc'] = ', '.join(cc) if isinstance(cc, list) else cc

        # Add body
        msg.attach(MIMEText(body, 'plain'))

        # Add attachments
        if attachments:
            for file_path in attachments:
                self._attach_file(msg, file_path)

        # Send email
        try:
            context = ssl.create_default_context()
            with smtplib.SMTP(self.smtp_server, self.smtp_port) as server:
                server.starttls(context=context)
                server.login(self.email, self.password)

                recipients = [recipient]
                if cc:
                    recipients.extend(cc if isinstance(cc, list) else [cc])
                if bcc:
                    recipients.extend(bcc if isinstance(bcc, list) else [bcc])

                server.send_message(msg, to_addrs=recipients)
                print(f"Email sent successfully to {recipient}")
                return True
        except Exception as e:
            print(f"Failed to send email: {e}")
            return False

    def _attach_file(self, msg, file_path):
        """Attach a file to email"""
        if not os.path.isfile(file_path):
            print(f"File not found: {file_path}")
            return

        with open(file_path, 'rb') as file:
            part = MIMEBase('application', 'octet-stream')
            part.set_payload(file.read())
            encoders.encode_base64(part)
            part.add_header(
                'Content-Disposition',
                f'attachment; filename= {os.path.basename(file_path)}'
            )
            msg.attach(part)

    def send_bulk_emails(self, recipients_data, template):
        """Send personalized bulk emails"""
        results = []

        for recipient in recipients_data:
            # Personalize template
            personalized_body = template.format(**recipient)

            success = self.send_email(
                recipient['email'],
                recipient.get('subject', 'Newsletter'),
                personalized_body,
                attachments=recipient.get('attachments')
            )

            results.append({
                'recipient': recipient['email'],
                'success': success,
                'timestamp': datetime.now()
            })

        return results

    def send_html_email(self, recipient, subject, html_body, plain_body=None):
        """Send HTML formatted email"""
        msg = MIMEMultipart('alternative')
        msg['From'] = self.email
        msg['To'] = recipient
        msg['Subject'] = subject

        # Add plain text part
        if plain_body:
            msg.attach(MIMEText(plain_body, 'plain'))

        # Add HTML part
        msg.attach(MIMEText(html_body, 'html'))

        try:
            context = ssl.create_default_context()
            with smtplib.SMTP(self.smtp_server, self.smtp_port) as server:
                server.starttls(context=context)
                server.login(self.email, self.password)
                server.send_message(msg)
                print(f"HTML email sent successfully to {recipient}")
                return True
        except Exception as e:
            print(f"Failed to send HTML email: {e}")
            return False

# Usage example
email_sender = EmailAutomation(
    smtp_server='smtp.gmail.com',
    smtp_port=587,
    email='your_email@gmail.com',
    password='your_app_password'
)

# Send simple email
email_sender.send_email(
    recipient='recipient@example.com',
    subject='Automated Report',
    body='Please find the attached report.',
    attachments=['report.pdf', 'data.xlsx']
)

# Send bulk personalized emails
recipients = [
    {'email': 'user1@example.com', 'name': 'John', 'company': 'ABC Corp'},
    {'email': 'user2@example.com', 'name': 'Jane', 'company': 'XYZ Inc'}
]

template = """
Dear {name},

Thank you for your interest in our services at {company}.

Best regards,
Automation Team
"""

results = email_sender.send_bulk_emails(recipients, template)
```

---

## Excel & CSV Processing

### 1. Excel Automation
Advanced Excel operations and reporting.

```python
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference, LineChart
from openpyxl.utils.dataframe import dataframe_to_rows
import numpy as np

class ExcelAutomation:
    def __init__(self):
        self.workbook = None
        self.filename = None

    def create_formatted_report(self, data, filename='report.xlsx'):
        """Create a formatted Excel report with styling"""
        self.filename = filename
        self.workbook = Workbook()

        # Remove default sheet
        self.workbook.remove(self.workbook.active)

        # Create summary sheet
        summary_sheet = self.workbook.create_sheet('Summary')
        self._create_summary(summary_sheet, data)

        # Create detailed data sheet
        data_sheet = self.workbook.create_sheet('Detailed Data')
        self._add_data_with_formatting(data_sheet, data)

        # Create charts sheet
        charts_sheet = self.workbook.create_sheet('Charts')
        self._create_charts(charts_sheet, data)

        # Save workbook
        self.workbook.save(filename)
        print(f"Report saved as: {filename}")

    def _create_summary(self, sheet, data):
        """Create summary statistics"""
        # Title
        sheet['A1'] = 'Executive Summary'
        sheet['A1'].font = Font(size=16, bold=True)
        sheet.merge_cells('A1:D1')

        # Summary stats
        df = pd.DataFrame(data)
        summary_data = [
            ['Metric', 'Value'],
            ['Total Records', len(df)],
            ['Date Range', f"{df['date'].min()} to {df['date'].max()}"],
            ['Total Revenue', f"${df['revenue'].sum():,.2f}"],
            ['Average Revenue', f"${df['revenue'].mean():,.2f}"],
            ['Top Product', df.groupby('product')['revenue'].sum().idxmax()]
        ]

        for row_idx, row_data in enumerate(summary_data, start=3):
            for col_idx, value in enumerate(row_data, start=1):
                cell = sheet.cell(row=row_idx, column=col_idx, value=value)
                if row_idx == 3:  # Header row
                    cell.font = Font(bold=True)
                    cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                    cell.font = Font(color="FFFFFF", bold=True)

    def merge_excel_files(self, file_list, output_filename='merged.xlsx'):
        """Merge multiple Excel files into one"""
        with pd.ExcelWriter(output_filename, engine='openpyxl') as writer:
            for idx, file in enumerate(file_list):
                df = pd.read_excel(file)
                sheet_name = f'Sheet_{idx+1}'
                df.to_excel(writer, sheet_name=sheet_name, index=False)

        print(f"Merged {len(file_list)} files into {output_filename}")

    def split_excel_by_column(self, input_file, column_name, output_dir='split_files'):
        """Split Excel file based on unique values in a column"""
        import os
        os.makedirs(output_dir, exist_ok=True)

        df = pd.read_excel(input_file)
        unique_values = df[column_name].unique()

        for value in unique_values:
            filtered_df = df[df[column_name] == value]
            output_file = os.path.join(output_dir, f'{column_name}_{value}.xlsx')
            filtered_df.to_excel(output_file, index=False)
            print(f"Created: {output_file}")

# Usage example
excel_auto = ExcelAutomation()

# Sample data
data = [
    {'date': '2024-01-01', 'product': 'Product A', 'revenue': 1500, 'quantity': 10},
    {'date': '2024-01-02', 'product': 'Product B', 'revenue': 2300, 'quantity': 15},
    {'date': '2024-01-03', 'product': 'Product A', 'revenue': 1800, 'quantity': 12},
]

# Create formatted report
excel_auto.create_formatted_report(data, 'sales_report.xlsx')
```

### 2. CSV Processing Pipeline
Process large CSV files efficiently.

```python
import pandas as pd
import numpy as np
from pathlib import Path
import logging
from datetime import datetime

class CSVProcessor:
    def __init__(self, chunk_size=10000):
        self.chunk_size = chunk_size
        self.logger = self._setup_logger()

    def _setup_logger(self):
        """Setup logging configuration"""
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s'
        )
        return logging.getLogger(__name__)

    def process_large_csv(self, input_file, output_file, processing_func):
        """Process large CSV files in chunks"""
        self.logger.info(f"Processing {input_file}")

        # Process in chunks
        processed_chunks = []
        for chunk_num, chunk in enumerate(pd.read_csv(input_file, chunksize=self.chunk_size)):
            self.logger.info(f"Processing chunk {chunk_num + 1}")
            processed_chunk = processing_func(chunk)
            processed_chunks.append(processed_chunk)

        # Combine and save
        result = pd.concat(processed_chunks, ignore_index=True)
        result.to_csv(output_file, index=False)
        self.logger.info(f"Saved processed data to {output_file}")

        return result

    def clean_data(self, df):
        """Clean and standardize data"""
        # Remove duplicates
        initial_rows = len(df)
        df = df.drop_duplicates()
        self.logger.info(f"Removed {initial_rows - len(df)} duplicate rows")

        # Handle missing values
        numeric_columns = df.select_dtypes(include=[np.number]).columns
        df[numeric_columns] = df[numeric_columns].fillna(df[numeric_columns].mean())

        # Standardize text columns
        text_columns = df.select_dtypes(include=['object']).columns
        for col in text_columns:
            df[col] = df[col].str.strip().str.title()

        return df

    def validate_data(self, df, rules):
        """Validate data against rules"""
        validation_results = []

        for column, rule in rules.items():
            if column not in df.columns:
                validation_results.append({
                    'column': column,
                    'rule': 'exists',
                    'passed': False,
                    'message': f"Column '{column}' not found"
                })
                continue

            # Check data type
            if 'dtype' in rule:
                expected_dtype = rule['dtype']
                actual_dtype = df[column].dtype
                passed = str(actual_dtype) == expected_dtype
                validation_results.append({
                    'column': column,
                    'rule': 'dtype',
                    'passed': passed,
                    'message': f"Expected {expected_dtype}, got {actual_dtype}"
                })

            # Check for nulls
            if 'required' in rule and rule['required']:
                null_count = df[column].isnull().sum()
                passed = null_count == 0
                validation_results.append({
                    'column': column,
                    'rule': 'required',
                    'passed': passed,
                    'message': f"Found {null_count} null values"
                })

            # Check value range
            if 'min' in rule or 'max' in rule:
                if pd.api.types.is_numeric_dtype(df[column]):
                    if 'min' in rule:
                        below_min = (df[column] < rule['min']).sum()
                        passed = below_min == 0
                        validation_results.append({
                            'column': column,
                            'rule': 'min_value',
                            'passed': passed,
                            'message': f"{below_min} values below minimum {rule['min']}"
                        })

                    if 'max' in rule:
                        above_max = (df[column] > rule['max']).sum()
                        passed = above_max == 0
                        validation_results.append({
                            'column': column,
                            'rule': 'max_value',
                            'passed': passed,
                            'message': f"{above_max} values above maximum {rule['max']}"
                        })

        return validation_results

    def generate_report(self, df, output_file='data_report.html'):
        """Generate HTML report with data statistics"""
        html_content = f"""
        <html>
        <head>
            <title>Data Report</title>
            <style>
                body {{ font-family: Arial, sans-serif; margin: 20px; }}
                table {{ border-collapse: collapse; width: 100%; }}
                th, td {{ border: 1px solid #ddd; padding: 8px; text-align: left; }}
                th {{ background-color: #4CAF50; color: white; }}
                tr:nth-child(even) {{ background-color: #f2f2f2; }}
            </style>
        </head>
        <body>
            <h1>Data Analysis Report</h1>
            <h2>Dataset Overview</h2>
            <p>Total Rows: {len(df)}</p>
            <p>Total Columns: {len(df.columns)}</p>

            <h2>Column Information</h2>
            <table>
                <tr>
                    <th>Column</th>
                    <th>Data Type</th>
                    <th>Non-Null Count</th>
                    <th>Null Count</th>
                    <th>Unique Values</th>
                </tr>
        """

        for col in df.columns:
            html_content += f"""
                <tr>
                    <td>{col}</td>
                    <td>{df[col].dtype}</td>
                    <td>{df[col].count()}</td>
                    <td>{df[col].isnull().sum()}</td>
                    <td>{df[col].nunique()}</td>
                </tr>
            """

        html_content += """
            </table>

            <h2>Numeric Column Statistics</h2>
        """

        numeric_stats = df.describe().to_html()
        html_content += numeric_stats

        html_content += """
        </body>
        </html>
        """

        with open(output_file, 'w') as f:
            f.write(html_content)

        self.logger.info(f"Report generated: {output_file}")

# Usage example
processor = CSVProcessor(chunk_size=5000)

# Define validation rules
validation_rules = {
    'age': {'dtype': 'int64', 'required': True, 'min': 0, 'max': 120},
    'email': {'dtype': 'object', 'required': True},
    'salary': {'dtype': 'float64', 'min': 0}
}

# Process large CSV
def custom_processing(chunk):
    # Your custom processing logic here
    chunk['processed_date'] = datetime.now()
    return chunk

result = processor.process_large_csv(
    'large_data.csv',
    'processed_data.csv',
    custom_processing
)

# Validate data
validation_results = processor.validate_data(result, validation_rules)

# Generate report
processor.generate_report(result, 'data_analysis_report.html')
```

---

## PDF Manipulation

### 1. PDF Processor
Extract, merge, split, and manipulate PDF files.

```python
import PyPDF2
from PyPDF2 import PdfReader, PdfWriter
import os
from pathlib import Path

class PDFProcessor:
    def __init__(self):
        self.writer = None

    def extract_text(self, pdf_path, page_numbers=None):
        """Extract text from PDF pages"""
        text_content = []

        with open(pdf_path, 'rb') as file:
            reader = PdfReader(file)

            if page_numbers is None:
                page_numbers = range(len(reader.pages))

            for page_num in page_numbers:
                if page_num < len(reader.pages):
                    page = reader.pages[page_num]
                    text = page.extract_text()
                    text_content.append({
                        'page': page_num + 1,
                        'text': text
                    })

        return text_content

    def merge_pdfs(self, pdf_list, output_path):
        """Merge multiple PDF files into one"""
        writer = PdfWriter()

        for pdf_path in pdf_list:
            with open(pdf_path, 'rb') as file:
                reader = PdfReader(file)
                for page in reader.pages:
                    writer.add_page(page)

        with open(output_path, 'wb') as output_file:
            writer.write(output_file)

        print(f"Merged {len(pdf_list)} PDFs into {output_path}")

    def split_pdf(self, pdf_path, output_dir, pages_per_file=1):
        """Split PDF into multiple files"""
        os.makedirs(output_dir, exist_ok=True)

        with open(pdf_path, 'rb') as file:
            reader = PdfReader(file)
            total_pages = len(reader.pages)

            for start_page in range(0, total_pages, pages_per_file):
                writer = PdfWriter()
                end_page = min(start_page + pages_per_file, total_pages)

                for page_num in range(start_page, end_page):
                    writer.add_page(reader.pages[page_num])

                output_filename = f"pages_{start_page + 1}_to_{end_page}.pdf"
                output_path = os.path.join(output_dir, output_filename)

                with open(output_path, 'wb') as output_file:
                    writer.write(output_file)

                print(f"Created: {output_path}")

    def rotate_pages(self, pdf_path, output_path, rotation_angle=90, page_numbers=None):
        """Rotate specific pages in a PDF"""
        with open(pdf_path, 'rb') as file:
            reader = PdfReader(file)
            writer = PdfWriter()

            for i, page in enumerate(reader.pages):
                if page_numbers is None or i in page_numbers:
                    page.rotate(rotation_angle)
                writer.add_page(page)

            with open(output_path, 'wb') as output_file:
                writer.write(output_file)

        print(f"Rotated pages saved to: {output_path}")

    def extract_images(self, pdf_path, output_dir):
        """Extract images from PDF (basic implementation)"""
        # Note: This is a simplified version. For better image extraction,
        # consider using libraries like pdf2image or pdfplumber
        os.makedirs(output_dir, exist_ok=True)

        with open(pdf_path, 'rb') as file:
            reader = PdfReader(file)

            for page_num, page in enumerate(reader.pages):
                if '/XObject' in page['/Resources']:
                    xObject = page['/Resources']['/XObject'].get_object()

                    for obj in xObject:
                        if xObject[obj]['/Subtype'] == '/Image':
                            # This is a simplified extraction
                            # Real implementation would need proper image handling
                            print(f"Found image on page {page_num + 1}")

    def add_watermark(self, pdf_path, watermark_pdf, output_path):
        """Add watermark to all pages of a PDF"""
        with open(pdf_path, 'rb') as pdf_file:
            pdf_reader = PdfReader(pdf_file)

            with open(watermark_pdf, 'rb') as watermark_file:
                watermark_reader = PdfReader(watermark_file)
                watermark_page = watermark_reader.pages[0]

                writer = PdfWriter()

                for page in pdf_reader.pages:
                    page.merge_page(watermark_page)
                    writer.add_page(page)

                with open(output_path, 'wb') as output_file:
                    writer.write(output_file)

        print(f"Watermarked PDF saved to: {output_path}")

# Usage example
pdf_processor = PDFProcessor()

# Extract text
text_data = pdf_processor.extract_text('document.pdf', page_numbers=[0, 1, 2])
for page_data in text_data:
    print(f"Page {page_data['page']}: {page_data['text'][:100]}...")

# Merge PDFs
pdf_processor.merge_pdfs(
    ['doc1.pdf', 'doc2.pdf', 'doc3.pdf'],
    'merged_document.pdf'
)

# Split PDF
pdf_processor.split_pdf('large_document.pdf', 'split_pages/', pages_per_file=5)

# Rotate pages
pdf_processor.rotate_pages(
    'document.pdf',
    'rotated_document.pdf',
    rotation_angle=90,
    page_numbers=[0, 2, 4]
)

# Add watermark
pdf_processor.add_watermark(
    'document.pdf',
    'watermark.pdf',
    'watermarked_document.pdf'
)
```

## Task Scheduling

### 1. Task Scheduler
Schedule and run tasks at specific times or intervals.

```python
import schedule
import time
import threading
from datetime import datetime
import logging

class TaskScheduler:
    def __init__(self):
        self.jobs = []
        self.running = False
        self.logger = self._setup_logger()

    def _setup_logger(self):
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
        )
        return logging.getLogger(__name__)

    def add_job(self, func, schedule_time, *args, **kwargs):
        """Add a job to the scheduler"""
        job = {
            'function': func,
            'schedule': schedule_time,
            'args': args,
            'kwargs': kwargs
        }
        self.jobs.append(job)
        self.logger.info(f"Added job: {func.__name__} scheduled at {schedule_time}")

    def run_daily(self, func, time_str, *args, **kwargs):
        """Schedule a job to run daily at specific time"""
        schedule.every().day.at(time_str).do(func, *args, **kwargs)
        self.logger.info(f"Scheduled {func.__name__} to run daily at {time_str}")

    def run_hourly(self, func, *args, **kwargs):
        """Schedule a job to run every hour"""
        schedule.every().hour.do(func, *args, **kwargs)
        self.logger.info(f"Scheduled {func.__name__} to run hourly")

    def run_every_n_minutes(self, func, minutes, *args, **kwargs):
        """Schedule a job to run every n minutes"""
        schedule.every(minutes).minutes.do(func, *args, **kwargs)
        self.logger.info(f"Scheduled {func.__name__} to run every {minutes} minutes")

    def run_on_weekday(self, func, day, time_str, *args, **kwargs):
        """Schedule a job to run on specific weekday"""
        getattr(schedule.every(), day.lower()).at(time_str).do(func, *args, **kwargs)
        self.logger.info(f"Scheduled {func.__name__} to run every {day} at {time_str}")

    def start(self):
        """Start the scheduler in a separate thread"""
        self.running = True
        scheduler_thread = threading.Thread(target=self._run_scheduler)
        scheduler_thread.daemon = True
        scheduler_thread.start()
        self.logger.info("Scheduler started")

    def _run_scheduler(self):
        """Run the scheduler loop"""
        while self.running:
            schedule.run_pending()
            time.sleep(1)

    def stop(self):
        """Stop the scheduler"""
        self.running = False
        self.logger.info("Scheduler stopped")

    def list_jobs(self):
        """List all scheduled jobs"""
        return schedule.get_jobs()

# Example tasks
def backup_database():
    print(f"Running database backup at {datetime.now()}")
    # Your backup logic here

def send_daily_report():
    print(f"Sending daily report at {datetime.now()}")
    # Your report logic here

def clean_temp_files():
    print(f"Cleaning temporary files at {datetime.now()}")
    # Your cleanup logic here

# Usage example
scheduler = TaskScheduler()

# Schedule different tasks
scheduler.run_daily(backup_database, "02:00")
scheduler.run_daily(send_daily_report, "09:00")
scheduler.run_hourly(clean_temp_files)
scheduler.run_every_n_minutes(lambda: print("Health check"), 30)
scheduler.run_on_weekday(lambda: print("Weekly report"), "monday", "10:00")

# Start scheduler
scheduler.start()

# Keep the main thread alive
try:
    while True:
        time.sleep(1)
except KeyboardInterrupt:
    scheduler.stop()
    print("Scheduler stopped")
```

---

## Database Operations

### 1. Database Manager
Manage SQLite database operations with context managers.

```python
import sqlite3
from contextlib import contextmanager
import pandas as pd
from datetime import datetime
import json

class DatabaseManager:
    def __init__(self, db_path):
        self.db_path = db_path
        self.init_database()

    @contextmanager
    def get_connection(self):
        """Context manager for database connections"""
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        try:
            yield conn
        finally:
            conn.close()

    def init_database(self):
        """Initialize database with tables"""
        with self.get_connection() as conn:
            cursor = conn.cursor()

            # Create users table
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS users (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    username TEXT UNIQUE NOT NULL,
                    email TEXT UNIQUE NOT NULL,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            ''')

            # Create logs table
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS logs (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    user_id INTEGER,
                    action TEXT NOT NULL,
                    details TEXT,
                    timestamp TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (user_id) REFERENCES users (id)
                )
            ''')

            # Create settings table
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS settings (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL,
                    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            ''')

            conn.commit()

    def insert_user(self, username, email):
        """Insert a new user"""
        with self.get_connection() as conn:
            cursor = conn.cursor()
            try:
                cursor.execute(
                    'INSERT INTO users (username, email) VALUES (?, ?)',
                    (username, email)
                )
                conn.commit()
                return cursor.lastrowid
            except sqlite3.IntegrityError as e:
                raise ValueError(f"User already exists: {e}")

    def get_user(self, user_id=None, username=None, email=None):
        """Get user by ID, username, or email"""
        with self.get_connection() as conn:
            cursor = conn.cursor()

            if user_id:
                cursor.execute('SELECT * FROM users WHERE id = ?', (user_id,))
            elif username:
                cursor.execute('SELECT * FROM users WHERE username = ?', (username,))
            elif email:
                cursor.execute('SELECT * FROM users WHERE email = ?', (email,))
            else:
                return None

            row = cursor.fetchone()
            return dict(row) if row else None

    def update_user(self, user_id, **kwargs):
        """Update user information"""
        allowed_fields = ['username', 'email']
        updates = {k: v for k, v in kwargs.items() if k in allowed_fields}

        if not updates:
            return False

        with self.get_connection() as conn:
            cursor = conn.cursor()

            set_clause = ', '.join([f"{k} = ?" for k in updates.keys()])
            values = list(updates.values()) + [user_id]

            cursor.execute(
                f'UPDATE users SET {set_clause} WHERE id = ?',
                values
            )
            conn.commit()

            return cursor.rowcount > 0

    def log_action(self, user_id, action, details=None):
        """Log user action"""
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(
                'INSERT INTO logs (user_id, action, details) VALUES (?, ?, ?)',
                (user_id, action, json.dumps(details) if details else None)
            )
            conn.commit()

    def get_user_logs(self, user_id, limit=100):
        """Get user activity logs"""
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(
                '''SELECT * FROM logs 
                   WHERE user_id = ? 
                   ORDER BY timestamp DESC 
                   LIMIT ?''',
                (user_id, limit)
            )
            return [dict(row) for row in cursor.fetchall()]

    def export_to_csv(self, table_name, output_file):
        """Export table to CSV"""
        with self.get_connection() as conn:
            df = pd.read_sql_query(f"SELECT * FROM {table_name}", conn)
            df.to_csv(output_file, index=False)
            print(f"Exported {table_name} to {output_file}")

    def backup_database(self, backup_path):
        """Create a backup of the database"""
        with self.get_connection() as conn:
            backup_conn = sqlite3.connect(backup_path)
            conn.backup(backup_conn)
            backup_conn.close()
            print(f"Database backed up to {backup_path}")

# Usage example
db = DatabaseManager('automation.db')

# Create users
user_id = db.insert_user('john_doe', 'john@example.com')
print(f"Created user with ID: {user_id}")

# Get user
user = db.get_user(username='john_doe')
print(f"User: {user}")

# Update user
db.update_user(user_id, email='john.doe@example.com')

# Log actions
db.log_action(user_id, 'login', {'ip': '192.168.1.1', 'device': 'desktop'})
db.log_action(user_id, 'update_profile', {'fields': ['email']})

# Get logs
logs = db.get_user_logs(user_id)
for log in logs[:5]:
    print(f"{log['timestamp']}: {log['action']}")

# Export/Backup
db.export_to_csv('users', 'users_backup.csv')
db.backup_database('automation_backup.db')
```

---

## API Integration

### 1. REST API Client
Build a robust REST API client with authentication and error handling.

```python
import requests
from urllib.parse import urljoin
import json
from datetime import datetime, timedelta
import time

class APIClient:
    def __init__(self, base_url, auth_type='bearer', timeout=30):
        self.base_url = base_url
        self.auth_type = auth_type
        self.timeout = timeout
        self.session = requests.Session()
        self.token = None
        self.token_expiry = None
        self.rate_limit_remaining = None
        self.rate_limit_reset = None

    def set_auth(self, token=None, username=None, password=None):
        """Set authentication credentials"""
        if self.auth_type == 'bearer' and token:
            self.token = token
            self.session.headers.update({'Authorization': f'Bearer {token}'})
        elif self.auth_type == 'basic' and username and password:
            self.session.auth = (username, password)
        elif self.auth_type == 'api_key' and token:
            self.session.headers.update({'X-API-Key': token})

    def _make_request(self, method, endpoint, **kwargs):
        """Make HTTP request with error handling"""
        url = urljoin(self.base_url, endpoint)

        # Check rate limiting
        if self.rate_limit_remaining is not None and self.rate_limit_remaining <= 0:
            wait_time = self.rate_limit_reset - time.time()
            if wait_time > 0:
                print(f"Rate limit reached. Waiting {wait_time:.0f} seconds...")
                time.sleep(wait_time)

        try:
            response = self.session.request(
                method, 
                url, 
                timeout=self.timeout,
                **kwargs
            )

            # Update rate limit info
            if 'X-RateLimit-Remaining' in response.headers:
                self.rate_limit_remaining = int(response.headers['X-RateLimit-Remaining'])
            if 'X-RateLimit-Reset' in response.headers:
                self.rate_limit_reset = int(response.headers['X-RateLimit-Reset'])

            response.raise_for_status()

            # Return JSON if possible
            try:
                return response.json()
            except json.JSONDecodeError:
                return response.text

        except requests.exceptions.Timeout:
            raise Exception(f"Request timed out after {self.timeout} seconds")
        except requests.exceptions.ConnectionError:
            raise Exception("Connection error. Check your internet connection.")
        except requests.exceptions.HTTPError as e:
            if response.status_code == 401:
                raise Exception("Authentication failed. Check your credentials.")
            elif response.status_code == 403:
                raise Exception("Access forbidden. Check your permissions.")
            elif response.status_code == 404:
                raise Exception(f"Endpoint not found: {endpoint}")
            elif response.status_code == 429:
                raise Exception("Rate limit exceeded. Please try again later.")
            else:
                raise Exception(f"HTTP {response.status_code}: {response.text}")

    def get(self, endpoint, params=None):
        """Make GET request"""
        return self._make_request('GET', endpoint, params=params)

    def post(self, endpoint, data=None, json=None):
        """Make POST request"""
        return self._make_request('POST', endpoint, data=data, json=json)

    def put(self, endpoint, data=None, json=None):
        """Make PUT request"""
        return self._make_request('PUT', endpoint, data=data, json=json)

    def delete(self, endpoint):
        """Make DELETE request"""
        return self._make_request('DELETE', endpoint)

    def paginate(self, endpoint, page_param='page', per_page=100, max_pages=None):
        """Handle paginated endpoints"""
        all_items = []
        page = 1

        while True:
            params = {page_param: page, 'per_page': per_page}
            response = self.get(endpoint, params=params)

            # Handle different pagination response formats
            if isinstance(response, dict):
                items = response.get('data', response.get('items', []))
                total_pages = response.get('total_pages', response.get('pages', 1))
            else:
                items = response
                total_pages = None

            if not items:
                break

            all_items.extend(items)

            if max_pages and page >= max_pages:
                break

            if total_pages and page >= total_pages:
                break

            page += 1

        return all_items

# Usage example
api = APIClient('https://api.example.com', auth_type='bearer')
api.set_auth(token='your_api_token')

# Simple GET request
users = api.get('/users')

# POST request with JSON data
new_user = api.post('/users', json={
    'name': 'John Doe',
    'email': 'john@example.com'
})

# Paginated request
all_products = api.paginate('/products', per_page=50, max_pages=10)

# Error handling
try:
    data = api.get('/protected-resource')
except Exception as e:
    print(f"API Error: {e}")
```

---

## Best Practices

### 1. Error Handling and Logging
Implement robust error handling and logging.

```python
import logging
import traceback
from functools import wraps
from datetime import datetime
import json

class AutomationLogger:
    def __init__(self, name, log_file='automation.log'):
        self.logger = logging.getLogger(name)
        self.logger.setLevel(logging.DEBUG)

        # File handler
        file_handler = logging.FileHandler(log_file)
        file_handler.setLevel(logging.DEBUG)

        # Console handler
        console_handler = logging.StreamHandler()
        console_handler.setLevel(logging.INFO)

        # Formatter
        formatter = logging.Formatter(
            '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
        )
        file_handler.setFormatter(formatter)
        console_handler.setFormatter(formatter)

        self.logger.addHandler(file_handler)
        self.logger.addHandler(console_handler)

    def log_error(self, error, context=None):
        """Log error with context"""
        error_info = {
            'error_type': type(error).__name__,
            'error_message': str(error),
            'traceback': traceback.format_exc(),
            'timestamp': datetime.now().isoformat(),
            'context': context
        }
        self.logger.error(json.dumps(error_info, indent=2))

def retry_on_failure(max_retries=3, delay=1, backoff=2):
    """Decorator to retry function on failure"""
    def decorator(func):
        @wraps(func)
        def wrapper(*args, **kwargs):
            retries = 0
            current_delay = delay

            while retries < max_retries:
                try:
                    return func(*args, **kwargs)
                except Exception as e:
                    retries += 1
                    if retries >= max_retries:
                        raise

                    print(f"Attempt {retries} failed: {e}")
                    print(f"Retrying in {current_delay} seconds...")
                    time.sleep(current_delay)
                    current_delay *= backoff

        return wrapper
    return decorator

def validate_input(validation_rules):
    """Decorator to validate function inputs"""
    def decorator(func):
        @wraps(func)
        def wrapper(*args, **kwargs):
            # Validate arguments
            for arg_name, rule in validation_rules.items():
                if arg_name in kwargs:
                    value = kwargs[arg_name]

                    # Check type
                    if 'type' in rule and not isinstance(value, rule['type']):
                        raise TypeError(
                            f"{arg_name} must be of type {rule['type'].__name__}"
                        )

                    # Check required
                    if 'required' in rule and rule['required'] and value is None:
                        raise ValueError(f"{arg_name} is required")

                    # Check min/max
                    if 'min' in rule and value < rule['min']:
                        raise ValueError(
                            f"{arg_name} must be at least {rule['min']}"
                        )
                    if 'max' in rule and value > rule['max']:
                        raise ValueError(
                            f"{arg_name} must be at most {rule['max']}"
                        )

            return func(*args, **kwargs)
        return wrapper
    return decorator

# Usage example
logger = AutomationLogger('MyAutomation')

@retry_on_failure(max_retries=3, delay=2)
def unreliable_api_call():
    # Simulated API call that might fail
    import random
    if random.random() < 0.7:
        raise Exception("API temporarily unavailable")
    return "Success!"

@validate_input({
    'age': {'type': int, 'required': True, 'min': 0, 'max': 150},
    'email': {'type': str, 'required': True}
})
def create_user(name, age, email):
    print(f"Creating user: {name}, {age}, {email}")
    return True

# Error handling example
try:
    result = unreliable_api_call()
    print(f"Result: {result}")
except Exception as e:
    logger.log_error(e, context={'function': 'unreliable_api_call'})

# Input validation example
try:
    create_user("John", age=25, email="john@example.com")
except (TypeError, ValueError) as e:
    logger.log_error(e, context={'function': 'create_user'})
```

### 2. Configuration Management
Manage configuration settings effectively.

```python
import os
import json
import yaml
from pathlib import Path
from typing import Any, Dict

class ConfigManager:
    def __init__(self, config_file='config.yaml', env_prefix='APP_'):
        self.config_file = config_file
        self.env_prefix = env_prefix
        self.config = {}
        self.load_config()

    def load_config(self):
        """Load configuration from file and environment variables"""
        # Load from file
        if Path(self.config_file).exists():
            with open(self.config_file, 'r') as f:
                if self.config_file.endswith('.yaml') or self.config_file.endswith('.yml'):
                    self.config = yaml.safe_load(f)
                elif self.config_file.endswith('.json'):
                    self.config = json.load(f)

        # Override with environment variables
        self._load_env_vars()

    def _load_env_vars(self):
        """Load configuration from environment variables"""
        for key, value in os.environ.items():
            if key.startswith(self.env_prefix):
                config_key = key[len(self.env_prefix):].lower()
                self._set_nested_value(config_key, value)

    def _set_nested_value(self, key: str, value: Any):
        """Set nested configuration value using dot notation"""
        keys = key.split('_')
        current = self.config

        for k in keys[:-1]:
            if k not in current:
                current[k] = {}
            current = current[k]

        # Try to parse value
        try:
            current[keys[-1]] = json.loads(value)
        except json.JSONDecodeError:
            current[keys[-1]] = value

    def get(self, key: str, default: Any = None) -> Any:
        """Get configuration value using dot notation"""
        keys = key.split('.')
        current = self.config

        for k in keys:
            if isinstance(current, dict) and k in current:
                current = current[k]
            else:
                return default

        return current

    def set(self, key: str, value: Any):
        """Set configuration value"""
        keys = key.split('.')
        current = self.config

        for k in keys[:-1]:
            if k not in current:
                current[k] = {}
            current = current[k]

        current[keys[-1]] = value

    def save(self):
        """Save configuration to file"""
        with open(self.config_file, 'w') as f:
            if self.config_file.endswith('.yaml') or self.config_file.endswith('.yml'):
                yaml.dump(self.config, f, default_flow_style=False)
            elif self.config_file.endswith('.json'):
                json.dump(self.config, f, indent=2)

# Example configuration file (config.yaml)
example_config = """
database:
  host: localhost
  port: 5432
  name: automation_db
  user: admin

api:
  base_url: https://api.example.com
  timeout: 30
  retry_attempts: 3

email:
  smtp_server: smtp.gmail.com
  smtp_port: 587
  sender: automation@example.com

logging:
  level: INFO
  file: automation.log
"""

# Usage example
config = ConfigManager()

# Get configuration values
db_host = config.get('database.host', 'localhost')
api_timeout = config.get('api.timeout', 30)
log_level = config.get('logging.level', 'INFO')

print(f"Database host: {db_host}")
print(f"API timeout: {api_timeout}")
print(f"Log level: {log_level}")

# Set configuration value
config.set('api.new_endpoint', 'https://new.api.com')
config.save()
```

### 3. Performance Optimization
Optimize automation scripts for better performance.

```python
import time
import asyncio
import aiohttp
from concurrent.futures import ThreadPoolExecutor, ProcessPoolExecutor
from functools import lru_cache
import multiprocessing

class PerformanceOptimizer:
    def __init__(self):
        self.thread_pool = ThreadPoolExecutor(max_workers=10)
        self.process_pool = ProcessPoolExecutor(max_workers=multiprocessing.cpu_count())

    @staticmethod
    def measure_time(func):
        """Decorator to measure function execution time"""
        @wraps(func)
        def wrapper(*args, **kwargs):
            start_time = time.time()
            result = func(*args, **kwargs)
            end_time = time.time()
            print(f"{func.__name__} took {end_time - start_time:.2f} seconds")
            return result
        return wrapper

    @staticmethod
    @lru_cache(maxsize=128)
    def expensive_calculation(n):
        """Cached expensive calculation"""
        print(f"Calculating for {n}...")
        time.sleep(1)  # Simulate expensive operation
        return n ** 2

    async def fetch_url_async(self, session, url):
        """Asynchronously fetch URL"""
        async with session.get(url) as response:
            return await response.text()

    async def fetch_multiple_urls(self, urls):
        """Fetch multiple URLs concurrently"""
        async with aiohttp.ClientSession() as session:
            tasks = [self.fetch_url_async(session, url) for url in urls]
            return await asyncio.gather(*tasks)

    def parallel_process(self, func, items, use_processes=False):
        """Process items in parallel"""
        executor = self.process_pool if use_processes else self.thread_pool

        with executor as pool:
            results = list(pool.map(func, items))

        return results

    def batch_process(self, items, batch_size=100, process_func=None):
        """Process items in batches"""
        results = []

        for i in range(0, len(items), batch_size):
            batch = items[i:i + batch_size]
            if process_func:
                batch_results = process_func(batch)
                results.extend(batch_results)
            else:
                results.extend(batch)

            print(f"Processed batch {i//batch_size + 1}")

        return results

# Usage examples
optimizer = PerformanceOptimizer()

# Measure execution time
@optimizer.measure_time
def slow_function():
    time.sleep(2)
    return "Done"

result = slow_function()

# Use caching
print(optimizer.expensive_calculation(5))  # First call - slow
print(optimizer.expensive_calculation(5))  # Second call - cached, fast

# Async URL fetching
urls = [
    'https://api.example.com/data1',
    'https://api.example.com/data2',
    'https://api.example.com/data3'
]

# Run async function
# asyncio.run(optimizer.fetch_multiple_urls(urls))

# Parallel processing
def process_item(item):
    return item ** 2

items = list(range(100))
results = optimizer.parallel_process(process_item, items, use_processes=False)

# Batch processing
large_dataset = list(range(10000))
batch_results = optimizer.batch_process(
    large_dataset, 
    batch_size=500,
    process_func=lambda batch: [x * 2 for x in batch]
)
```

---

## Conclusion

This handbook provides a comprehensive foundation for Python automation. Key takeaways:

1. **Start Simple**: Begin with basic file operations and gradually move to complex integrations
2. **Error Handling**: Always implement proper error handling and logging
3. **Configuration**: Use configuration files for flexibility
4. **Performance**: Optimize for performance when dealing with large datasets
5. **Security**: Never hardcode credentials; use environment variables
6. **Documentation**: Document your automation scripts thoroughly
7. **Testing**: Test your automations in a safe environment first

Remember to:
- Keep your code modular and reusable
- Use virtual environments for dependency management
- Version control your automation scripts
- Monitor and maintain your automated processes
- Stay updated with library changes and security patches

Happy automating!


