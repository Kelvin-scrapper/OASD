"""
OASD Data Processing Orchestrator

This script coordinates the execution of different OASD mapping strategies:
- real.py: Original robust approach 
- map.py: Smart analysis-first approach

Author: Generated for OASD data processing
"""

import os
import sys
import argparse
from datetime import datetime
from typing import Optional, List
import pandas as pd

# Import the mappers
try:
    from real import OECDOASDScraper
    from map import SmartOASDMapper
except ImportError as e:
    print(f"❌ Error importing modules: {e}")
    print("Make sure both real.py and map.py are in the same directory")
    sys.exit(1)

class OASDOrchestrator:
    """Orchestrates different OASD mapping strategies"""
    
    def __init__(self):
        self.timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.results = {}
    
    def run_real_mapper(self, search_path: str = ".") -> Optional[pd.DataFrame]:
        """Run the OECD scraper to download fresh data"""
        print("\n" + "="*60)
        print("🔧 Running REAL MAPPER (OECD Scraper - Downloads Data)")
        print("="*60)
        
        try:
            scraper = OECDOASDScraper()
            print("🌐 Starting OECD data download...")
            
            # Run the scraper (this downloads Excel files)
            scraper.run_both_scripts()
            
            print("✅ OECD scraper completed - Excel files should be downloaded")
            print("ℹ️  Note: Real mapper downloads data but doesn't return DataFrame")
            print("    Check the download directory for Excel files, then run smart mapper")
            
            # The scraper doesn't return a DataFrame, it downloads files
            # So we'll mark this as successful but without DataFrame results
            self.results['real'] = {
                'dataframe': pd.DataFrame(),  # Empty DataFrame
                'output_path': 'Downloaded to scraper directory',
                'row_count': 0,
                'col_count': 0,
                'data_coverage': {}
            }
            
            return pd.DataFrame()  # Empty but successful
                
        except Exception as e:
            print(f"❌ Real mapper failed: {e}")
            return None
    
    def run_smart_mapper(self, search_path: str = ".") -> Optional[pd.DataFrame]:
        """Run the smart analysis-first mapper"""
        print("\n" + "="*60)
        print("🧠 Running SMART MAPPER (Analysis-First Approach)")
        print("="*60)
        
        try:
            mapper = SmartOASDMapper()
            output_path = f"OASD_SMART_{self.timestamp}.xlsx"
            result = mapper.run(search_path, output_path)
            
            if not result.empty:
                self.results['smart'] = {
                    'dataframe': result,
                    'output_path': output_path,
                    'row_count': len(result),
                    'col_count': len(result.columns),
                    'data_coverage': self._analyze_coverage(result)
                }
                print(f"✅ Smart mapper completed: {output_path}")
                return result
            else:
                print("❌ Smart mapper returned empty results")
                return None
                
        except Exception as e:
            print(f"❌ Smart mapper failed: {e}")
            return None
    
    def _analyze_coverage(self, df: pd.DataFrame) -> dict:
        """Analyze data coverage in the dataframe"""
        coverage = {}
        
        for col in df.columns:
            if col == 'Year':
                continue
            non_null = df[col].notna().sum()
            total = len(df)
            coverage[col] = {
                'values': non_null,
                'percentage': (non_null / total * 100) if total > 0 else 0
            }
        
        return coverage
    
    def compare_results(self):
        """Compare results from different mappers"""
        if len(self.results) < 2:
            print("\n⚠️  Cannot compare - need at least 2 successful runs")
            return
        
        print("\n" + "="*60)
        print("📊 RESULTS COMPARISON")
        print("="*60)
        
        for name, result in self.results.items():
            print(f"\n{name.upper()} MAPPER:")
            print(f"  📁 File: {result['output_path']}")
            print(f"  📏 Dimensions: {result['row_count']} rows × {result['col_count']} columns")
            
            # Show top data coverage
            coverage = result['data_coverage']
            sorted_coverage = sorted(coverage.items(), key=lambda x: x[1]['values'], reverse=True)[:5]
            print(f"  🎯 Top data coverage:")
            for code, data in sorted_coverage:
                if data['values'] > 0:
                    print(f"    • {code}: {data['values']} values ({data['percentage']:.1f}%)")
        
        # Compare overlapping data
        if 'real' in self.results and 'smart' in self.results:
            self._detailed_comparison()
    
    def _detailed_comparison(self):
        """Detailed comparison between real and smart mappers"""
        print(f"\n🔍 DETAILED COMPARISON:")
        
        real_df = self.results['real']['dataframe']
        smart_df = self.results['smart']['dataframe']
        
        # Find common years
        real_years = set(real_df['Year'])
        smart_years = set(smart_df['Year'])
        common_years = real_years.intersection(smart_years)
        
        print(f"  📅 Year coverage:")
        print(f"    Real: {len(real_years)} years ({min(real_years) if real_years else 'N/A'}-{max(real_years) if real_years else 'N/A'})")
        print(f"    Smart: {len(smart_years)} years ({min(smart_years) if smart_years else 'N/A'}-{max(smart_years) if smart_years else 'N/A'})")
        print(f"    Common: {len(common_years)} years")
        
        # Compare data overlap
        common_cols = set(real_df.columns).intersection(set(smart_df.columns))
        common_cols.discard('Year')
        
        if common_cols and common_years:
            matches = 0
            total_comparisons = 0
            
            for col in list(common_cols)[:3]:  # Check first 3 common columns
                real_col = real_df[real_df['Year'].isin(common_years)][col]
                smart_col = smart_df[smart_df['Year'].isin(common_years)][col]
                
                # Count non-null matches
                for idx in range(min(len(real_col), len(smart_col))):
                    if pd.notna(real_col.iloc[idx]) and pd.notna(smart_col.iloc[idx]):
                        total_comparisons += 1
                        if abs(real_col.iloc[idx] - smart_col.iloc[idx]) < 0.01:  # Allow small floating point differences
                            matches += 1
            
            if total_comparisons > 0:
                match_rate = (matches / total_comparisons) * 100
                print(f"  🎯 Data agreement: {matches}/{total_comparisons} ({match_rate:.1f}%)")
    
    def create_combined_output(self):
        """Create a combined output with results from both mappers"""
        if not self.results:
            print("❌ No results to combine")
            return
        
        print(f"\n📋 Creating combined summary...")
        
        summary_path = f"OASD_SUMMARY_{self.timestamp}.xlsx"
        
        with pd.ExcelWriter(summary_path, engine='openpyxl') as writer:
            # Write summary sheet
            summary_data = []
            for name, result in self.results.items():
                summary_data.append({
                    'Mapper': name.upper(),
                    'Output File': result['output_path'],
                    'Rows': result['row_count'],
                    'Columns': result['col_count'],
                    'Total Data Points': sum(d['values'] for d in result['data_coverage'].values())
                })
            
            summary_df = pd.DataFrame(summary_data)
            summary_df.to_excel(writer, sheet_name='Summary', index=False)
            
            # Write individual results
            for name, result in self.results.items():
                result['dataframe'].to_excel(writer, sheet_name=f'{name.upper()}_Data', index=False)
        
        print(f"✅ Combined summary saved: {summary_path}")
    
    def run_all(self, search_path: str = ".", mappers: List[str] = None):
        """Run all or specified mappers"""
        if mappers is None:
            mappers = ['real', 'smart']
        
        print("🚀 OASD Data Processing Orchestrator")
        print(f"📂 Search path: {os.path.abspath(search_path)}")
        print(f"🔧 Mappers to run: {', '.join(mappers)}")
        print(f"⏰ Started at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        
        # Check if Excel files exist
        excel_files = []
        for pattern in ['*.xlsx', '*.xls', '*.xlsm']:
            excel_files.extend([f for f in os.listdir(search_path) if f.lower().endswith(pattern[1:])])
        
        if not excel_files and 'smart' in mappers and 'real' not in mappers:
            print(f"\n⚠️  No Excel files found in {search_path}")
            print("💡 Consider running the 'real' mapper first to download data from OECD")
            print("   or place Excel files in the directory for the 'smart' mapper to process")
        
        # Run specified mappers
        if 'real' in mappers:
            print(f"\n📥 Running real mapper to download fresh OECD data...")
            self.run_real_mapper(search_path)
            
            # After real mapper, check if we now have files for smart mapper
            if 'smart' in mappers:
                print(f"\n🔄 Checking for downloaded files to process with smart mapper...")
                # Re-check for Excel files after download
                excel_files = []
                for pattern in ['*.xlsx', '*.xls', '*.xlsm']:
                    excel_files.extend([f for f in os.listdir(search_path) if f.lower().endswith(pattern[1:])])
                
                if excel_files:
                    print(f"✅ Found {len(excel_files)} Excel files after download")
                else:
                    print(f"⚠️  No Excel files found after download - check scraper configuration")
        
        if 'smart' in mappers:
            self.run_smart_mapper(search_path)
        
        # Compare and summarize
        if self.results:
            self.compare_results()
            self.create_combined_output()
            
            print(f"\n🎉 Processing complete!")
            print(f"✅ Successfully ran {len(self.results)} mapper(s)")
            print(f"📁 Check output files with timestamp: {self.timestamp}")
        else:
            print(f"\n❌ No successful runs")
            if not excel_files:
                print("💡 Try running with --mappers real to download data first")

def main():
    """Command line interface"""
    parser = argparse.ArgumentParser(description='OASD Data Processing Orchestrator')
    parser.add_argument('--path', '-p', default='.', help='Search path for Excel files (default: current directory)')
    parser.add_argument('--mappers', '-m', nargs='+', choices=['real', 'smart'], default=['real', 'smart'],
                       help='Which mappers to run (default: both)')
    parser.add_argument('--compare-only', '-c', action='store_true', 
                       help='Only compare existing results (skip running mappers)')
    
    args = parser.parse_args()
    
    orchestrator = OASDOrchestrator()
    
    if args.compare_only:
        print("🔍 Comparison mode - looking for existing results...")
        # This would need to be implemented to load existing files
        print("⚠️  Compare-only mode not yet implemented")
    else:
        orchestrator.run_all(args.path, args.mappers)

if __name__ == "__main__":
    main()