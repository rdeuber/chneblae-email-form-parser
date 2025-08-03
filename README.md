# Email Form Parser

Parses email registration forms and exports them to Excel with sorting and formatting.

## Setup

1. Install dependencies:
```bash
pip install -r requirements.txt
```

2. Place `.eml` files in the `emails/` directory

3. Run the parser:
```bash
python parse_emails_to_excel.py
```

## Output

Creates `registrations.xlsx` with:
- Data sorted by category, then by registration timestamp
- Formatted column widths
- German field names

## Fields Extracted

- Gruppenname (Team name)
- Kategorie (Category)
- E-Mail Teamcaptain
- Natelnr. Teamcaptain (Phone number)
- Player names (3 players)
- Insurance confirmation
- Remarks
- Privacy policy acceptance timestamp
- Email filename 