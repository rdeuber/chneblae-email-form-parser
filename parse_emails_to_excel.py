import os
import email
from email import policy
import re
import pandas as pd
from openpyxl import load_workbook
from datetime import datetime

EMAILS_DIR = 'emails'
OUTPUT_FILE = 'registrations.xlsx'

# Definition of the fields to extract (German column names)
FIELDS = [
    'Gruppenname',
    'Kategorie',
    'E-Mail Teamcaptain',
    'Natelnr. Teamcaptain',
    'Name Spieler 1 (Captain)',
    'Name Spieler 2',
    'Name Spieler 3',
    'Wir bestätigen Kenntnis davon zu haben, dass die Versicherung Sache des Teilnehmers ist.',
    'Bemerkung',
    'Nutzer hat die Datenschutzerklärung akzeptiert. Datum/Uhrzeit',
    'E-Mail Dateiname'
]

# Regex patterns for each field
PATTERNS = {
    'Gruppenname': r'Gruppenname: (.*)',
    'Kategorie': r'Kategorie: (.*)',
    'E-Mail Teamcaptain': r'E-Mail Teamcaptain: (.*)',
    'Natelnr. Teamcaptain': r'Natelnr\. Teamcaptain: (.*)',
    'Name Spieler 1 (Captain)': r'Name Spieler 1 \(Captain\): (.*)',
    'Name Spieler 2': r'Name Spieler 2: (.*)',
    'Name Spieler 3': r'Name Spieler 3: (.*)',
    'Wir bestätigen Kenntnis davon zu haben, dass die Versicherung Sache des Teilnehmers ist.': r'Versicherung Sache des Teilnehmers ist\.: (.*)',
    'Bemerkung': r'Bemerkung: (.*)',
    'Nutzer hat die Datenschutzerklärung akzeptiert. Datum/Uhrzeit': r'Nutzer hat die Datenschutzerklärung akzeptiert\. Datum/Uhrzeit: (.*)'
}

def extract_fields_from_body(body, filename):
    data = {}
    for field, pattern in PATTERNS.items():
        match = re.search(pattern, body)
        data[field] = match.group(1).strip() if match else ''
    data['E-Mail Dateiname'] = filename
    return data

def parse_datetime_from_datenschutz(datenschutz_str):
    """Extract datetime from the Datenschutzerklärung field"""
    if not datenschutz_str:
        return None
    
    # Pattern: "2025-07-12 10:41:08 CEST"
    pattern = r'(\d{4}-\d{1,2}-\d{1,2}\s+\d{1,2}:\d{1,2}:\d{1,2}\s+CEST)'
    
    match = re.search(pattern, datenschutz_str)
    if match:
        try:
            datetime_str = match.group(1)
            # Remove CEST and parse the datetime part
            datetime_part = datetime_str.replace(' CEST', '')
            return datetime.strptime(datetime_part, '%Y-%m-%d %H:%M:%S')
        except ValueError:
            return None
    
    return None

def parse_eml_file(filepath):
    with open(filepath, 'r', encoding='utf-8') as f:
        msg = email.message_from_file(f, policy=policy.default)
    # Get the plain text body
    if msg.is_multipart():
        for part in msg.walk():
            if part.get_content_type() == 'text/plain':
                body = part.get_content()
                break
        else:
            body = ''
    else:
        body = msg.get_content()
    return extract_fields_from_body(body, os.path.basename(filepath))

def main():
    records = []
    for filename in os.listdir(EMAILS_DIR):
        if filename.endswith('.eml'):
            filepath = os.path.join(EMAILS_DIR, filename)
            record = parse_eml_file(filepath)
            records.append(record)
    
    df = pd.DataFrame(records, columns=FIELDS)
    
    # Add a datetime column for sorting
    df['Datenschutz_Datetime'] = df['Nutzer hat die Datenschutzerklärung akzeptiert. Datum/Uhrzeit'].apply(parse_datetime_from_datenschutz)
    
    # Sort by Kategorie first, then by Datenschutz datetime
    df_sorted = df.sort_values(['Kategorie', 'Datenschutz_Datetime'], na_position='last')
    
    # Remove the temporary datetime column before saving
    df_sorted = df_sorted.drop('Datenschutz_Datetime', axis=1)
    
    df_sorted.to_excel(OUTPUT_FILE, index=False)
    
    # Adjust column widths
    wb = load_workbook(OUTPUT_FILE)
    ws = wb.active
    
    # Set column widths - adjust these values as needed
    column_widths = {
        'A': 40,  # Gruppenname
        'B': 30,  # Kategorie
        'C': 30,  # E-Mail Teamcaptain
        'D': 20,  # Natelnr. Teamcaptain
        'E': 20,  # Name Spieler 1 (Captain)
        'F': 20,  # Name Spieler 2
        'G': 20,  # Name Spieler 3
        'H': 10,  # Versicherung
        'I': 40,  # Bemerkung
        'J': 25,  # Datenschutzerklärung
        'K': 40,  # E-Mail Dateiname
    }
    
    for column, width in column_widths.items():
        ws.column_dimensions[column].width = width
    
    wb.save(OUTPUT_FILE)
    print(f"Exported {len(records)} registrations to {OUTPUT_FILE}")

if __name__ == '__main__':
    main() 