import xlwings as xw
import pandas as pd
import re
import os
import glob
from typing import Dict, List, Optional, Tuple, Set
from dataclasses import dataclass

@dataclass
class FileAnalysis:
    file_path: str
    file_type: str  # 'regular' or 'nz'
    years: List[str]
    year_range: Tuple[int, int]
    data_sections: List[Dict]
    year_row: int
    year_col: int

@dataclass
class MappingRule:
    country: str
    sector: str
    pattern: str
    code: str

class SmartOASDMapper:
    """
    Smart OASD Data Mapper - Analyzes all files first to determine optimal year mapping
    """
   
    def __init__(self):
        # Output column headers - will be built dynamically based on file analysis
        self.BASE_CODES = [
            None,  # Year column
            "OASD.CHE.INSCOR.DEBTSEC.A",
            "OASD.CHE.INSCOR.EQUITINVFUND.A", 
            "OASD.SWE.INSCOR.DEBTSEC.A",
            "OASD.SWE.INSCOR.EQUITINVFUND.A",
            "OASD.CHE.PENSION.DEBTSEC.A",
            "OASD.CHE.PENSION.EQUITINVFUND.A",
            "OASD.SWE.PENSION.DEBTSEC.A", 
            "OASD.SWE.PENSION.EQUITINVFUND.A",
            "OASD.NZL.INV.A",
            "OASD.NZL.AOVERIS.A",
            "OASD.NZL.AOVERIS.CASH.A",
            "OASD.NZL.AOVERIS.BILL.A",
            "OASD.NZL.AOVERIS.EQUIT.A",
            "OASD.NZL.AOVERCUR.A"
        ]
       
        self.BASE_DESCRIPTIONS = [
            None,
            "Switzerland, Insurance Corporations, Debt securities issued by non residents",
            "Switzerland, Insurance Corporations, Equity and investment fund shares issued by non residents",
            "Sweden, Insurance Corporations, Debt securities issued by non residents", 
            "Sweden, Insurance Corporations, Equity and investment fund shares issued by non residents",
            "Switzerland, Pension funds, Debt securities issued by non residents",
            "Switzerland, Pension funds, Equity and investment fund shares issued by non residents",
            "Sweden, Pension funds, Debt securities issued by non residents",
            "Sweden, Pension funds, Equity and investment fund shares issued by non residents",
            "New Zealand, Investment",
            "New Zealand, Assets overseas issued by entities located abroad",
            "New Zealand, Assets overseas issued by entities located abroad, Cash and deposits",
            "New Zealand, Assets overseas issued by entities located abroad, Bills and bonds",
            "New Zealand, Assets overseas issued by entities located abroad, Equity", 
            "New Zealand, Assets overseas issued in foreign currencies"
        ]
       
        # Mapping rules
        self.RULES = [
            MappingRule("Switzerland", "Insurance corporations", r"debt securities.*non.*residents", "OASD.CHE.INSCOR.DEBTSEC.A"),
            MappingRule("Switzerland", "Insurance corporations", r"equity.*investment.*fund.*shares.*non.*residents", "OASD.CHE.INSCOR.EQUITINVFUND.A"),
            MappingRule("Switzerland", "Pension funds", r"debt securities.*non.*residents", "OASD.CHE.PENSION.DEBTSEC.A"),
            MappingRule("Switzerland", "Pension funds", r"equity.*investment.*fund.*shares.*non.*residents", "OASD.CHE.PENSION.EQUITINVFUND.A"),
            MappingRule("Sweden", "Insurance corporations", r"debt securities.*non.*residents", "OASD.SWE.INSCOR.DEBTSEC.A"),
            MappingRule("Sweden", "Insurance corporations", r"equity.*investment.*fund.*shares.*non.*residents", "OASD.SWE.INSCOR.EQUITINVFUND.A"),
            MappingRule("Sweden", "Pension funds", r"debt securities.*non.*residents", "OASD.SWE.PENSION.DEBTSEC.A"),
            MappingRule("Sweden", "Pension funds", r"equity.*investment.*fund.*shares.*non.*residents", "OASD.SWE.PENSION.EQUITINVFUND.A"),
            MappingRule("New Zealand", "Assets", r"^.*investment$", "OASD.NZL.INV.A"),
            MappingRule("New Zealand", "Assets", r"assets overseas.*entities.*abroad$", "OASD.NZL.AOVERIS.A"),
            MappingRule("New Zealand", "Assets", r"cash.*deposits.*entities.*abroad", "OASD.NZL.AOVERIS.CASH.A"),
            MappingRule("New Zealand", "Assets", r"bills.*bonds.*entities.*abroad", "OASD.NZL.AOVERIS.BILL.A"),
            MappingRule("New Zealand", "Assets", r"equity.*entities.*abroad", "OASD.NZL.AOVERIS.EQUIT.A"),
        ]
        
        # Will be set after analysis
        self.CODES = None
        self.DESCRIPTIONS = None
        self.all_years = None

    def find_excel_files(self, path: str = ".") -> List[str]:
        """Find all OASD Excel files"""
        patterns = ['**/*.xlsx', '**/*.xls', '**/*.xlsm']
        files = []
        for pattern in patterns:
            files.extend(glob.glob(os.path.join(path, pattern), recursive=True))
        
        return [f for f in files if self.is_oasd_file(f)]
   
    def is_oasd_file(self, file_path: str) -> bool:
        """Check if file is likely an OASD file"""
        filename = os.path.basename(file_path).lower()
        if any(word in filename for word in ['oasd', 'institutional', 'investor', 'pension']):
            return True
            
        try:
            df = pd.read_excel(file_path, nrows=10, engine='openpyxl')
            content = str(df.values).lower()
            keywords = ['institutional investors', 'insurance corporations', 'pension funds', 
                       'debt securities', 'asset allocation', 'new zealand', 'switzerland', 'sweden']
            return sum(1 for keyword in keywords if keyword in content) >= 2
        except:
            return False
   
    def is_nz_file(self, file_path: str) -> bool:
        """Check if this is a New Zealand file"""
        filename = os.path.basename(file_path).lower()
        if 'nz' in filename:
            return True
        try:
            df = pd.read_excel(file_path, nrows=5, engine='openpyxl')
            content = str(df.values).lower()
            return 'new zealand' in content and 'asset allocation' in content
        except:
            return False

    def read_excel_data(self, file_path: str) -> List[List]:
        """Robust Excel reading using original script logic"""
        try:
            wb = xw.Book(file_path, update_links=False)
            ws = None
            for sheet in wb.sheets:
                if 'table' in sheet.name.lower():
                    ws = sheet
                    break
            if ws is None:
                ws = wb.sheets[0]
            data = ws.used_range.value
            wb.close()
            if not data:
                return []
            if not isinstance(data[0], list):
                data = [data]
            return data
        except Exception as e:
            print(f"  xlwings failed: {e}. Trying pandas...")
            try:
                xls = pd.read_excel(file_path, sheet_name=None, header=None)
                target_sheet = None
                for sheet_name in xls.keys():
                    if 'table' in sheet_name.lower():
                        target_sheet = sheet_name
                        break
                df = xls[target_sheet] if target_sheet else next(iter(xls.values()))
                return df.where(pd.notna(df), None).values.tolist()
            except Exception as pd_e:
                print(f"  Both methods failed: {pd_e}")
                return []

    def analyze_file(self, file_path: str) -> FileAnalysis:
        """Analyze a single file to extract structure and year information"""
        print(f"🔍 Analyzing: {os.path.basename(file_path)}")
        
        data = self.read_excel_data(file_path)
        if not data:
            print(f"  ❌ Could not read file")
            return None
            
        file_type = 'nz' if self.is_nz_file(file_path) else 'regular'
        print(f"  📋 File type: {file_type}")
        
        # Find years
        years = []
        year_row = -1
        year_col = -1
        
        for row_idx, row in enumerate(data):
            if not row:
                continue
            row_text = " ".join([str(cell).strip() if cell else "" for cell in row]).lower()
            
            if 'time period' in row_text:
                for col_idx, cell in enumerate(row):
                    if cell and re.match(r'^\d{4}$', str(cell).strip()):
                        year = int(str(cell).strip())
                        if 1990 <= year <= 2050:
                            if not years:
                                year_row = row_idx
                                year_col = col_idx
                            if str(year) not in years:
                                years.append(str(year))
                        elif years:
                            break
                if len(years) >= 3:
                    break
        
        if not years:
            print(f"  ❌ No years found")
            return None
            
        year_range = (int(years[0]), int(years[-1]))
        print(f"  📅 Years: {year_range[0]}-{year_range[1]} ({len(years)} years)")
        
        # Extract data sections for this file
        sections = self.extract_data_sections(data, year_row, year_col, years, file_type)
        print(f"  📊 Data sections: {len(sections)}")
        
        return FileAnalysis(
            file_path=file_path,
            file_type=file_type,
            years=years,
            year_range=year_range,
            data_sections=sections,
            year_row=year_row,
            year_col=year_col
        )

    def extract_data_sections(self, data: List[List], year_row: int, year_col: int, 
                            years: List[str], file_type: str) -> List[Dict]:
        """Extract data sections based on file type"""
        sections = []
        current_country = "New Zealand" if file_type == 'nz' else None
        current_sector = "Assets" if file_type == 'nz' else None
        
        for i in range(year_row + 1, len(data)):
            if i >= len(data) or not data[i]:
                continue
                
            row = data[i]
            if not row:
                continue
                
            row_str = [str(cell).strip() if cell else "" for cell in row]
            row_text = " ".join(row_str).lower()
            
            # Extract context for regular files
            if file_type == 'regular':
                if 'reference area:' in row_text:
                    if 'switzerland' in row_text:
                        current_country = 'Switzerland'
                    elif 'sweden' in row_text:
                        current_country = 'Sweden'
                    continue
                if 'institutional sector:' in row_text:
                    if 'insurance corporations' in row_text and 'pension' not in row_text:
                        current_sector = 'Insurance corporations'
                    elif 'pension funds' in row_text:
                        current_sector = 'Pension funds'
                    continue
            
            # Check for data rows
            main_text = row_str[0] if row_str[0] else ""
            if len(main_text) < 5:
                continue
                
            is_data_row = False
            if file_type == 'nz':
                patterns = ['investment', 'assets overseas', 'cash and deposits', 'bills and bonds', 'equity']
                is_data_row = any(pattern in main_text.lower() for pattern in patterns)
            else:
                patterns = ['debt securities', 'equity.*investment.*fund']
                is_data_row = any(re.search(pattern, main_text.lower()) for pattern in patterns)
            
            if is_data_row:
                # Extract values
                values = []
                for year_idx in range(len(years)):
                    value_col = year_col + year_idx
                    if value_col < len(row):
                        value = row[value_col]
                        if value is not None and str(value).strip() not in ['', '..', '-', 'nan']:
                            try:
                                clean_value = str(value).replace(',', '').replace('B', '').strip()
                                values.append(float(clean_value))
                            except:
                                values.append(None)
                        else:
                            values.append(None)
                    else:
                        values.append(None)
                
                sections.append({
                    'country': current_country,
                    'sector': current_sector,
                    'description': main_text,
                    'values': values,
                    'years': years
                })
        
        return sections

    def create_unified_year_structure(self, file_analyses: List[FileAnalysis]) -> List[str]:
        """Create unified year structure from all files"""
        all_years = set()
        
        print("\n📅 Year Analysis:")
        for analysis in file_analyses:
            if analysis:
                print(f"  {os.path.basename(analysis.file_path)}: {analysis.year_range[0]}-{analysis.year_range[1]} ({len(analysis.years)} years)")
                all_years.update([int(y) for y in analysis.years])
        
        sorted_years = sorted(list(all_years))
        year_range = (sorted_years[0], sorted_years[-1])
        
        print(f"\n🎯 Unified Year Range: {year_range[0]}-{year_range[1]} ({len(sorted_years)} total years)")
        
        return [str(y) for y in sorted_years]

    def find_rule(self, country: str, sector: str, description: str) -> Optional[MappingRule]:
        """Find matching rule for data mapping"""
        if not all([country, sector, description]):
            return None
            
        country = {'switzerland': 'Switzerland', 'sweden': 'Sweden', 'new zealand': 'New Zealand'}.get(country.lower(), country)
        sector = {'insurance corporations': 'Insurance corporations', 'pension funds': 'Pension funds', 'assets': 'Assets'}.get(sector.lower(), sector)
        
        for rule in self.RULES:
            if rule.country == country and rule.sector == sector:
                if re.search(rule.pattern, description.lower(), re.IGNORECASE):
                    return rule
        return None

    def map_data_to_unified_years(self, file_analyses: List[FileAnalysis], 
                                 unified_years: List[str]) -> pd.DataFrame:
        """Map all data to unified year structure"""
        print(f"\n🔄 Mapping data to unified structure...")
        
        # Initialize data structure
        data_by_code = {code: [None] * len(unified_years) for code in self.BASE_CODES if code}
        
        total_mapped = 0
        for analysis in file_analyses:
            if not analysis:
                continue
                
            print(f"  Processing {os.path.basename(analysis.file_path)}...")
            mapped_count = 0
            
            for section in analysis.data_sections:
                rule = self.find_rule(section['country'], section['sector'], section['description'])
                if rule:
                    # Map values to unified year structure
                    section_years = section['years']
                    section_values = section['values']
                    
                    for i, section_year in enumerate(section_years):
                        if section_year in unified_years:
                            unified_idx = unified_years.index(section_year)
                            if i < len(section_values) and section_values[i] is not None:
                                data_by_code[rule.code][unified_idx] = section_values[i]
                    
                    mapped_count += 1
            
            print(f"    ✓ Mapped {mapped_count}/{len(analysis.data_sections)} sections")
            total_mapped += mapped_count
        
        print(f"  ✅ Total mapped: {total_mapped} data series")
        
        # Create DataFrame
        df_data = {'Year': [int(y) for y in unified_years]}
        df_data.update(data_by_code)
        
        return pd.DataFrame(df_data)

    def write_output(self, df: pd.DataFrame, output_path: str):
        """Write output with proper headers and number formatting"""
        expected_columns = ['Year'] + [code for code in self.BASE_CODES if code]
        df_output = df.reindex(columns=expected_columns, fill_value=None)
        
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            header_df = pd.DataFrame([self.BASE_CODES, self.BASE_DESCRIPTIONS])
            header_df.to_excel(writer, sheet_name='DATA', startrow=0, index=False, header=False)
            df_output.to_excel(writer, sheet_name='DATA', startrow=2, index=False, header=False)
            
            # Apply number formatting with commas
            worksheet = writer.sheets['DATA']
            from openpyxl.styles import NamedStyle
            
            # Create number format style
            comma_style = NamedStyle(name="comma", number_format="#,##0.00")
            
            # Apply to data columns (skip Year column)
            for col_idx in range(2, len(expected_columns) + 1):  # Start from column B (index 2)
                col_letter = chr(64 + col_idx)  # Convert to Excel column letter
                for row_idx in range(3, len(df_output) + 3):  # Start from row 3 (data rows)
                    cell = worksheet[f"{col_letter}{row_idx}"]
                    if cell.value is not None and isinstance(cell.value, (int, float)):
                        cell.style = comma_style

    def run(self, search_path: str = ".", output_path: str = "OASD_SMART_COMBINED.xlsx") -> pd.DataFrame:
        """Main execution with smart file analysis"""
        print("=== SMART OASD MAPPER ===")
        print("Step 1: Analyzing all files first...")
        print("-" * 50)
        
        # Find files
        excel_files = self.find_excel_files(search_path)
        if not excel_files:
            print("❌ No OASD files found")
            return pd.DataFrame()
        
        print(f"📁 Found {len(excel_files)} files:")
        for f in excel_files:
            print(f"  • {os.path.relpath(f)}")
        
        # Analyze all files
        print(f"\n🔍 Step 2: Analyzing file structures...")
        file_analyses = []
        for file_path in excel_files:
            analysis = self.analyze_file(file_path)
            if analysis:
                file_analyses.append(analysis)
        
        if not file_analyses:
            print("❌ No valid files analyzed")
            return pd.DataFrame()
        
        # Create unified year structure
        print(f"\n📊 Step 3: Creating unified data structure...")
        unified_years = self.create_unified_year_structure(file_analyses)
        
        # Map all data
        combined_df = self.map_data_to_unified_years(file_analyses, unified_years)
        
        # Write output
        self.write_output(combined_df, output_path)
        
        # Summary
        print(f"\n✅ SUCCESS!")
        print(f"📊 Final dataset: {len(unified_years)} years ({unified_years[0]}-{unified_years[-1]})")
        print(f"📁 Output: {output_path}")
        
        # Data summary
        non_null_counts = {}
        for code in self.BASE_CODES[1:]:
            count = combined_df[code].notna().sum()
            if count > 0:
                non_null_counts[code] = count
        
        print(f"📈 Data found in {len(non_null_counts)}/{len(self.BASE_CODES)-1} columns:")
        for code, count in sorted(non_null_counts.items()):
            print(f"  • {code}: {count} years")
        
        return combined_df

if __name__ == "__main__":
    mapper = SmartOASDMapper()
    result = mapper.run()