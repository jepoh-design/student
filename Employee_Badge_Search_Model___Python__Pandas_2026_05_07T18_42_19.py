
# ============================================================
# AUTOMATED EMPLOYEE BADGE SEARCH MODEL
# Built with Python & Pandas
# Data Sources:
#   1. 5.7.2026 All Hands.xlsx - Badge attendance records
#   2. Access Level Assignments to Cardholders 04142026.xlsx
#      - LAX39, LAX43, LAX88 site access data
# ============================================================

import pandas as pd
import numpy as np
import re
import zipfile
from datetime import datetime

# ============================================================
# SECTION 1: DATA LOADING & PREPARATION
# ============================================================

def load_allhands_data(filepath):
    """Load All Hands attendance badge scan data."""
    df = pd.read_excel(filepath)
    df.columns = ['Badge_UID']
    df['Badge_UID'] = df['Badge_UID'].astype(str)
    df['Attended_AllHands'] = True
    return df


def fix_and_load_access_file(filepath):
    """Fix XML styling issues and load Access Level file."""
    fixed_path = '/tmp/fixed_access.xlsx'
    with zipfile.ZipFile(filepath, 'r') as zin:
        with zipfile.ZipFile(fixed_path, 'w') as zout:
            for item in zin.namelist():
                data = zin.read(item)
                if item == 'xl/styles.xml':
                    content = data.decode('utf-8')
                    content = re.sub(
                        r'<family val="(\d+)"',
                        lambda m: f'<family val="{min(int(m.group(1)), 14)}"',
                        content
                    )
                    data = content.encode('utf-8')
                zout.writestr(item, data)
    return pd.read_excel(fixed_path, sheet_name=None)


def parse_access_sheet(df, site_name):
    """Parse raw access sheet into structured employee records."""
    records = []
    for idx, row in df.iterrows():
        col0 = str(row.iloc[0]) if pd.notna(row.iloc[0]) else ''
        if any(skip in col0 for skip in [
            'OnGuard', 'Access Level', 'Name (Last', 'Report Date',
            'badges for', 'Assignments to'
        ]) or col0 in ('nan', ''):
            continue

        name = col0.strip()
        badge_id_raw = str(row.iloc[7]) if pd.notna(row.iloc[7]) else ''
        badge_match = re.match(r'(\d+)', badge_id_raw)
        badge_id = badge_match.group(1) if badge_match else badge_id_raw
        badge_type = str(row.iloc[9]) if pd.notna(row.iloc[9]) else ''
        badge_active = str(row.iloc[12]) if pd.notna(row.iloc[12]) else ''
        badge_deactive = str(row.iloc[15]) if pd.notna(row.iloc[15]) else ''

        if name and badge_id and badge_id != 'nan':
            records.append({
                'Name': name,
                'Badge_ID': badge_id,
                'Badge_Type': badge_type.replace(' (pic)', '').replace('(pic)', '').strip(),
                'Badge_Active': badge_active,
                'Badge_Deactive': badge_deactive,
                'Site': site_name
            })
    return pd.DataFrame(records)


def build_employee_registry(access_sheets, allhands_df):
    """Build master employee registry with all attributes."""
    parsed_frames = []
    for sheet_name, df in access_sheets.items():
        parsed = parse_access_sheet(df, sheet_name)
        parsed_frames.append(parsed)

    df_access = pd.concat(parsed_frames, ignore_index=True)

    # Deduplicate by Badge_ID, aggregate sites
    df_employees = df_access.groupby('Badge_ID').agg({
        'Name': 'first',
        'Badge_Type': 'first',
        'Badge_Active': 'first',
        'Badge_Deactive': 'first',
        'Site': lambda x: ', '.join(sorted(set(x)))
    }).reset_index()

    # Merge All Hands attendance
    df_employees['Attended_AllHands'] = df_employees['Badge_ID'].isin(
        allhands_df['Badge_UID']
    )

    # Categorize badge type
    df_employees['Category'] = df_employees['Badge_Type'].apply(
        lambda x: 'Contractor' if 'Contractor' in str(x)
        else ('Employee' if 'Employee' in str(x)
              else ('STeam' if 'STeam' in str(x) else 'Other'))
    )

    # Tenure indicator
    def parse_tenure(bt):
        if '10yr' in str(bt): return '10+ Years'
        elif '5yr' in str(bt): return '5+ Years'
        elif 'BRI' in str(bt): return 'BRI'
        elif 'IFMB' in str(bt): return 'IFMB (Temp)'
        else: return 'Standard'

    df_employees['Tenure_Indicator'] = df_employees['Badge_Type'].apply(parse_tenure)

    # Parse last name and first name for easier searching
    df_employees['Last_Name'] = df_employees['Name'].apply(
        lambda x: x.split(',')[0].strip() if ',' in str(x) else str(x)
    )
    df_employees['First_Name'] = df_employees['Name'].apply(
        lambda x: x.split(',')[1].strip() if ',' in str(x) else ''
    )

    return df_employees


# ============================================================
# SECTION 2: SEARCH FUNCTIONS
# ============================================================

def search_by_badge(df, badge_id):
    """Search employee by exact or partial badge number."""
    badge_id = str(badge_id).strip()
    # Exact match first
    result = df[df['Badge_ID'] == badge_id]
    if result.empty:
        # Partial match (contains)
        result = df[df['Badge_ID'].str.contains(badge_id)]
    if result.empty:
        print(f"
❌ No employee found with Badge ID containing: {badge_id}")
    else:
        print(f"
✅ Found {len(result)} result(s) for Badge ID: {badge_id}")
        print("=" * 70)
        for _, row in result.iterrows():
            print(f"  👤 Name:            {row['Name']}")
            print(f"  🏷️  Badge ID:        {row['Badge_ID']}")
            print(f"  📋 Badge Type:       {row['Badge_Type']}")
            print(f"  🏢 Site(s):          {row['Site']}")
            print(f"  📅 Badge Active:     {row['Badge_Active']}")
            print(f"  📅 Badge Deactive:   {row['Badge_Deactive']}")
            print(f"  👥 Category:         {row['Category']}")
            print(f"  ⏳ Tenure:           {row['Tenure_Indicator']}")
            print(f"  🎤 All Hands (5/7):  {'✅ Attended' if row['Attended_AllHands'] else '❌ Did Not Attend'}")
            print("-" * 70)
    return result


def search_by_name(df, name_query):
    """Search employee by name (partial match, case-insensitive)."""
    name_query = str(name_query).strip().lower()
    result = df[df['Name'].str.lower().str.contains(name_query, na=False)]
    if result.empty:
        print(f"
❌ No employee found matching name: '{name_query}'")
    else:
        print(f"
✅ Found {len(result)} result(s) matching: '{name_query}'")
        print("=" * 70)
        for _, row in result.iterrows():
            print(f"  👤 {row['Name']} | Badge: {row['Badge_ID']} | "
                  f"Site: {row['Site']} | "
                  f"All Hands: {'✅' if row['Attended_AllHands'] else '❌'}")
    return result


def search_by_site(df, site):
    """Get all employees assigned to a specific site."""
    site = site.upper()
    result = df[df['Site'].str.contains(site)]
    print(f"
🏢 {len(result)} employees assigned to {site}")
    return result


def search_by_category(df, category):
    """Filter by Employee/Contractor/STeam."""
    result = df[df['Category'].str.lower() == category.lower()]
    print(f"
📋 {len(result)} {category}(s) found")
    return result


def get_allhands_attendees(df):
    """Get all employees who attended the All Hands meeting."""
    result = df[df['Attended_AllHands'] == True]
    print(f"
🎤 {len(result)} employees attended the 5/7/2026 All Hands")
    return result


def get_allhands_absentees(df):
    """Get all employees who did NOT attend the All Hands meeting."""
    result = df[df['Attended_AllHands'] == False]
    print(f"
🚫 {len(result)} employees did NOT attend the 5/7/2026 All Hands")
    return result


# ============================================================
# SECTION 3: ANALYTICS & INSIGHTS
# ============================================================

def generate_summary_stats(df, allhands_df):
    """Generate comprehensive summary statistics."""
    print("
" + "=" * 70)
    print("       📊 EMPLOYEE BADGE DATABASE - SUMMARY DASHBOARD")
    print("=" * 70)

    print(f"
  Total Unique Cardholders:  {len(df)}")
    print(f"  All Hands Badge Scans:     {len(allhands_df)}")
    print(f"  All Hands Match Rate:      {df['Attended_AllHands'].sum()}/{len(df)} "
          f"({df['Attended_AllHands'].mean()*100:.1f}%)")

    print("
  ── Category Breakdown ──")
    for cat, count in df['Category'].value_counts().items():
        pct = count / len(df) * 100
        bar = '█' * int(pct / 2)
        print(f"    {cat:<12} {count:>4}  ({pct:>5.1f}%)  {bar}")

    print("
  ── Site Coverage ──")
    for site in ['LAX39', 'LAX43', 'LAX88']:
        count = df['Site'].str.contains(site).sum()
        pct = count / len(df) * 100
        print(f"    {site}:  {count:>4} employees  ({pct:.1f}%)")

    print("
  ── Tenure Distribution ──")
    for tenure, count in df['Tenure_Indicator'].value_counts().items():
        pct = count / len(df) * 100
        print(f"    {tenure:<12} {count:>4}  ({pct:>5.1f}%)")

    print("
  ── All Hands Attendance by Category ──")
    attendance = df.groupby('Category')['Attended_AllHands'].agg(['sum', 'count'])
    attendance['rate'] = attendance['sum'] / attendance['count'] * 100
    for cat, row in attendance.iterrows():
        print(f"    {cat:<12} {int(row['sum']):>3}/{int(row['count']):>3} attended  "
              f"({row['rate']:.1f}%)")

    print("
" + "=" * 70)


# ============================================================
# SECTION 4: INTERACTIVE SEARCH INTERFACE
# ============================================================

def interactive_search(df):
    """Run an interactive search loop."""
    print("
" + "=" * 70)
    print("       🔍 EMPLOYEE BADGE SEARCH SYSTEM")
    print("=" * 70)
    print("
  Commands:")
    print("    badge <number>    - Search by badge ID")
    print("    name <text>       - Search by name")
    print("    site <LAX39/43/88>- List by site")
    print("    attended          - All Hands attendees")
    print("    absent            - All Hands absentees")
    print("    stats             - Show summary dashboard")
    print("    quit              - Exit search")
    print("-" * 70)

    while True:
        query = input("
🔎 Enter search command: ").strip()
        if not query:
            continue
        if query.lower() == 'quit':
            print("
👋 Search session ended.")
            break
        elif query.lower().startswith('badge '):
            search_by_badge(df, query[6:].strip())
        elif query.lower().startswith('name '):
            search_by_name(df, query[5:].strip())
        elif query.lower().startswith('site '):
            result = search_by_site(df, query[5:].strip())
            print(result[['Name', 'Badge_ID', 'Category', 'Attended_AllHands']].to_string())
        elif query.lower() == 'attended':
            result = get_allhands_attendees(df)
            print(result[['Name', 'Badge_ID', 'Site', 'Category']].to_string())
        elif query.lower() == 'absent':
            result = get_allhands_absentees(df)
            print(result[['Name', 'Badge_ID', 'Site', 'Category']].head(20).to_string())
            print(f"
  ... showing first 20 of {len(result)} absentees")
        elif query.lower() == 'stats':
            generate_summary_stats(df, df_allhands)
        else:
            # Default: try badge search first, then name
            if query.isdigit():
                search_by_badge(df, query)
            else:
                search_by_name(df, query)


# ============================================================
# SECTION 5: MAIN EXECUTION
# ============================================================

if __name__ == "__main__":
    # File paths - UPDATE THESE to your local file locations
    ALLHANDS_FILE = 'attachments/5.7.2026 All Hands.xlsx'
    ACCESS_FILE = 'attachments/Access Level Assignments to Cardholders 04142026.xlsx'

    print("Loading data...")
    df_allhands = load_allhands_data(ALLHANDS_FILE)
    access_sheets = fix_and_load_access_file(ACCESS_FILE)
    df_employees = build_employee_registry(access_sheets, df_allhands)

    print(f"✅ Loaded {len(df_employees)} unique employees across 3 sites")
    print(f"✅ Loaded {len(df_allhands)} All Hands badge scans")

    # Generate summary
    generate_summary_stats(df_employees, df_allhands)

    # Example searches
    print("

" + "=" * 70)
    print("       EXAMPLE SEARCHES")
    print("=" * 70)

    # Example 1: Search by badge number
    search_by_badge(df_employees, '1256523476')

    # Example 2: Search by name
    search_by_name(df_employees, 'Jones')

    # Uncomment below to run interactive mode:
    # interactive_search(df_employees)

