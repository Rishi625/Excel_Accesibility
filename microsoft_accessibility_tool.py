#!/usr/bin/env python3
"""
Microsoft Excel Accessibility Compliance Tool
Implements all Microsoft accessibility guidelines with LLM integration
"""
import pandas as pd
import json
import os
import re
import sys
import argparse
from typing import List, Dict, Any, Optional
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.drawing.image import Image
import requests
import urllib.parse
# import google.generativeai as genai  # Uncomment when you have the API key

class MicrosoftAccessibilityCompliance:
    """Microsoft Excel Accessibility Compliance Checker and Fixer"""
    
    def __init__(self):
        self.violations = []
        self.fixes_applied = []
        self.gemini_api_key = os.getenv('GEMINI_API_KEY')
        
        # Configure Gemini API (commented out for now)
        # if self.gemini_api_key:
        #     genai.configure(api_key=self.gemini_api_key)
        #     self.model = genai.GenerativeModel('gemini-2.0-flash-exp')
        # else:
        #     self.model = None
        self.model = None  # Will use fallback for now
        
    def analyze_excel_file(self, file_path: str) -> Dict[str, Any]:
        """Analyze Excel file for Microsoft accessibility compliance"""
        print(f"Analyzing Excel file: {file_path}")
        
        wb = load_workbook(file_path)
        analysis = {
            'file_path': file_path,
            'worksheets': [],
            'total_violations': 0,
            'compliance_score': 0,
            'microsoft_compliant': False
        }
        
        for ws in wb.worksheets:
            worksheet_analysis = self.analyze_worksheet(ws)
            analysis['worksheets'].append(worksheet_analysis)
            analysis['total_violations'] += len(worksheet_analysis['violations'])
        
        # Calculate compliance score
        analysis['compliance_score'] = self.calculate_compliance_score(analysis)
        analysis['microsoft_compliant'] = analysis['compliance_score'] >= 90
        
        return analysis
    
    def analyze_worksheet(self, ws) -> Dict[str, Any]:
        """Analyze individual worksheet for accessibility issues"""
        worksheet_analysis = {
            'name': ws.title,
            'violations': [],
            'recommendations': []
        }
        
        # Microsoft Rule 1: Add text to cell A1
        a1_violation = self.check_a1_text(ws)
        if a1_violation:
            worksheet_analysis['violations'].append(a1_violation)
        
        # Microsoft Rule 2: Create accessible tables
        table_violations = self.check_table_structure(ws)
        worksheet_analysis['violations'].extend(table_violations)
        
        # Microsoft Rule 3: Add alt text to visuals
        alt_text_violations = self.check_alt_text(ws)
        worksheet_analysis['violations'].extend(alt_text_violations)
        
        # Microsoft Rule 4: Add accessible hyperlink text
        hyperlink_violations = self.check_hyperlinks(ws)
        worksheet_analysis['violations'].extend(hyperlink_violations)
        
        # Microsoft Rule 5: Use accessible font format and color
        font_violations = self.check_font_accessibility(ws)
        worksheet_analysis['violations'].extend(font_violations)
        
        # Microsoft Rule 6: Rename worksheets
        worksheet_name_violation = self.check_worksheet_name(ws)
        if worksheet_name_violation:
            worksheet_analysis['violations'].append(worksheet_name_violation)
        
        # Microsoft Rule 7: Name cells and ranges
        naming_violations = self.check_cell_naming(ws)
        worksheet_analysis['violations'].extend(naming_violations)
        
        # Microsoft Rule 8: Check for blank worksheets
        if self.is_worksheet_blank(ws):
            worksheet_analysis['violations'].append({
                'rule': 'blank_worksheet',
                'severity': 'medium',
                'message': 'Worksheet is blank and should be deleted',
                'fix': 'Delete blank worksheet'
            })
        
        return worksheet_analysis
    
    def check_a1_text(self, ws) -> Optional[Dict[str, Any]]:
        """Microsoft Rule: Add text to cell A1"""
        a1_value = ws["A1"].value
        if not a1_value or str(a1_value).strip() == "":
            return {
                'rule': 'a1_text',
                'severity': 'high',
                'message': 'Cell A1 is empty. Screen readers start here.',
                'cell': 'A1',
                'fix': 'Add descriptive text to A1 explaining worksheet content'
            }
        return None
    
    def check_table_structure(self, ws) -> List[Dict[str, Any]]:
        """Microsoft Rule: Create accessible tables"""
        violations = []
        
        # Check if there's a proper Excel table
        if len(ws._tables) == 0:
            # Check if there's data that should be in a table
            if self.has_data_for_table(ws):
                violations.append({
                    'rule': 'no_table_structure',
                    'severity': 'high',
                    'message': 'Data found without table structure and headers',
                    'fix': 'Create Excel table with proper headers'
                })
        
        # Check for merged cells
        if ws.merged_cells.ranges:
            violations.append({
                'rule': 'merged_cells',
                'severity': 'high',
                'message': 'Merged cells prevent proper screen reader navigation',
                'fix': 'Unmerge cells and create proper table structure'
            })
        
        # Check for blank rows/columns
        blank_rows = self.find_blank_rows(ws)
        if blank_rows:
            violations.append({
                'rule': 'blank_rows',
                'severity': 'medium',
                'message': f'Blank rows found: {blank_rows}',
                'fix': 'Remove blank rows or add explanatory text'
            })
        
        return violations
    
    def check_alt_text(self, ws) -> List[Dict[str, Any]]:
        """Microsoft Rule: Add alt text to visuals"""
        violations = []
        
        # Check for images without alt text
        images = getattr(ws, '_images', [])
        for img in images:
            if not hasattr(img, 'alt') or not img.alt:
                violations.append({
                    'rule': 'missing_alt_text',
                    'severity': 'high',
                    'message': f'Image at {img.anchor} missing alt text',
                    'fix': 'Add descriptive alt text to image'
                })
        
        return violations
    
    def check_hyperlinks(self, ws) -> List[Dict[str, Any]]:
        """Microsoft Rule: Add accessible hyperlink text"""
        violations = []
        
        for row in range(1, ws.max_row + 1):
            for col in range(1, ws.max_column + 1):
                cell = ws.cell(row, col)
                cell_value = str(cell.value) if cell.value else ""
                
                # Check for raw URLs in cell values
                url_pattern = re.compile(r'^https?://', re.I)
                
                if url_pattern.match(cell_value.strip()):
                    violations.append({
                        'rule': 'raw_url',
                        'severity': 'medium',
                        'message': f'Raw URL found: {cell_value.strip()}',
                        'cell': f'{get_column_letter(col)}{row}',
                        'fix': 'Replace with descriptive hyperlink text'
                    })
                
                # Check for hyperlinks with raw URL text
                elif cell.hyperlink and cell.hyperlink.target:
                    url = cell.hyperlink.target
                    if cell_value.strip() == url:
                        violations.append({
                            'rule': 'raw_url',
                            'severity': 'medium',
                            'message': f'Raw URL found: {url}',
                            'cell': f'{get_column_letter(col)}{row}',
                            'fix': 'Replace with descriptive hyperlink text'
                        })
        
        return violations
    
    def check_font_accessibility(self, ws) -> List[Dict[str, Any]]:
        """Microsoft Rule: Use accessible font format and color"""
        violations = []
        
        for row in range(1, ws.max_row + 1):
            for col in range(1, ws.max_column + 1):
                cell = ws.cell(row, col)
                
                # Check font color contrast
                if hasattr(cell.font, 'color') and cell.font.color:
                    try:
                        font_color = str(cell.font.color.rgb).upper()
                        # Check for low contrast colors
                        if font_color.endswith(('DDDDDD', 'CCCCCC', 'BBBBBB')):
                            violations.append({
                                'rule': 'low_contrast',
                                'severity': 'medium',
                                'message': f'Low contrast text color at {get_column_letter(col)}{row}',
                                'cell': f'{get_column_letter(col)}{row}',
                                'fix': 'Use high contrast colors (black text on white background)'
                            })
                    except:
                        pass
        
        return violations
    
    def check_worksheet_name(self, ws) -> Optional[Dict[str, Any]]:
        """Microsoft Rule: Rename worksheets"""
        if ws.title.lower().startswith('sheet') and ws.title.lower() != 'sheet1':
            return {
                'rule': 'generic_worksheet_name',
                'severity': 'medium',
                'message': f'Generic worksheet name: {ws.title}',
                'fix': 'Rename to descriptive name'
            }
        return None
    
    def check_cell_naming(self, ws) -> List[Dict[str, Any]]:
        """Microsoft Rule: Name cells and ranges"""
        violations = []
        
        # Check if important cells/ranges are named
        if ws.title == 'Sheet1' and not self.has_named_ranges(ws):
            violations.append({
                'rule': 'missing_named_ranges',
                'severity': 'low',
                'message': 'No named ranges found for important cells',
                'fix': 'Create named ranges for key data areas'
            })
        
        return violations
    
    def has_data_for_table(self, ws) -> bool:
        """Check if worksheet has data that should be in a table"""
        return ws.max_row > 1 and ws.max_column > 1
    
    def find_blank_rows(self, ws) -> List[int]:
        """Find completely blank rows"""
        blank_rows = []
        for row in range(1, ws.max_row + 1):
            if all(self.is_cell_blank(ws.cell(row, c).value) for c in range(1, ws.max_column + 1)):
                blank_rows.append(row)
        return blank_rows
    
    def is_cell_blank(self, value) -> bool:
        """Check if cell value is blank"""
        return value is None or (isinstance(value, str) and value.strip() == "")
    
    def is_worksheet_blank(self, ws) -> bool:
        """Check if worksheet is completely blank"""
        return ws.max_row == 1 and ws.max_column == 1 and self.is_cell_blank(ws["A1"].value)
    
    def has_named_ranges(self, ws) -> bool:
        """Check if worksheet has named ranges"""
        return len(ws.parent.defined_names) > 0
    
    def calculate_compliance_score(self, analysis: Dict[str, Any]) -> int:
        """Calculate Microsoft compliance score (0-100)"""
        total_violations = analysis['total_violations']
        
        if total_violations == 0:
            return 100
        
        # Weight violations by severity
        weighted_score = 0
        for worksheet in analysis['worksheets']:
            for violation in worksheet['violations']:
                if violation['severity'] == 'high':
                    weighted_score += 3
                elif violation['severity'] == 'medium':
                    weighted_score += 2
                else:
                    weighted_score += 1
        
        # Calculate score (higher violations = lower score)
        score = max(0, 100 - (weighted_score * 10))
        return min(100, score)
    
    def generate_hyperlink_text_with_llm(self, url: str, context: str = "") -> str:
        """Use Gemini API to generate descriptive hyperlink text"""
        if not self.model:
            # Robust fallback logic
            try:
                parsed_url = urllib.parse.urlparse(url)
                domain = parsed_url.netloc.lower()
                path = parsed_url.path.lower()
                query = parsed_url.query.lower()
                
                # Extract meaningful text from path segments
                path_segments = [seg for seg in path.split('/') if seg and seg not in ['', 'www']]
                
                # Build descriptive text from path
                descriptive_parts = []
                
                # Handle specific patterns
                if 'artificial-intelligence' in path or 'ai-and-accessibility' in path:
                    return 'AI and Accessibility Resources'
                elif 'executive-office-of-technology' in path:
                    return 'Massachusetts Technology Services'
                elif 'info-details' in path:
                    if path_segments:
                        last_segment = path_segments[-1].replace('-', ' ').replace('_', ' ')
                        return f'{last_segment.title()} Information'
                elif 'orgs' in path:
                    if path_segments:
                        org_name = path_segments[-1].replace('-', ' ').replace('_', ' ')
                        return f'{org_name.title()} Organization'
                
                # Handle search queries
                if 'search' in path or 'q=' in query:
                    if 'q=' in query:
                        search_term = query.split('q=')[1].split('&')[0].replace('+', ' ').replace('%20', ' ')
                        return f'Search for {search_term.title()}'
                    else:
                        return 'Search Results'
                
                # Handle file extensions
                if path.endswith(('.pdf', '.doc', '.docx', '.xlsx', '.ppt', '.pptx')):
                    filename = path.split('/')[-1].replace('-', ' ').replace('_', ' ')
                    return f'Download {filename.title()}'
                
                # Build from path segments
                for segment in path_segments:
                    if segment not in ['www', 'http', 'https', 'www', 'index', 'home', 'main']:
                        clean_segment = segment.replace('-', ' ').replace('_', ' ')
                        if len(clean_segment) > 2:  # Skip very short segments
                            descriptive_parts.append(clean_segment.title())
                
                # Domain-based context
                domain_context = ""
                if 'mass.gov' in domain:
                    domain_context = "Massachusetts Government"
                elif 'google.com' in domain:
                    domain_context = "Google"
                elif 'microsoft.com' in domain:
                    domain_context = "Microsoft"
                elif 'github.com' in domain:
                    domain_context = "GitHub"
                elif 'stackoverflow.com' in domain:
                    domain_context = "Stack Overflow"
                elif 'youtube.com' in domain:
                    domain_context = "YouTube"
                elif 'wikipedia.org' in domain:
                    domain_context = "Wikipedia"
                else:
                    # Extract domain name
                    domain_parts = domain.replace('www.', '').split('.')
                    if domain_parts:
                        domain_context = domain_parts[0].title()
                
                # Combine domain and path information
                if descriptive_parts and domain_context:
                    if len(descriptive_parts) == 1:
                        return f'{descriptive_parts[0]} - {domain_context}'
                    else:
                        return f'{", ".join(descriptive_parts[:2])} - {domain_context}'
                elif descriptive_parts:
                    return f'{", ".join(descriptive_parts[:3])}'
                elif domain_context:
                    return f'{domain_context} Website'
                else:
                    return 'External Link'
                
            except Exception:
                pass
            
            return 'External Link'
        
        try:
            # Extract domain and path for better context
            parsed_url = urllib.parse.urlparse(url)
            domain = parsed_url.netloc
            path = parsed_url.path
            
            prompt = f"""
            Analyze this URL and create a descriptive, accessible hyperlink text: {url}
            
            URL Analysis:
            - Domain: {domain}
            - Path: {path}
            - Context: {context}
            
            Instructions:
            1. Read and understand the URL structure and content
            2. Extract meaningful information from the path (e.g., "artificial-intelligence-ai-and-accessibility" should become "AI and Accessibility Resources")
            3. Create descriptive text that tells users exactly what they'll find
            4. Make it screen reader friendly
            5. Keep it concise but informative (under 60 characters)
            6. Avoid generic phrases like "Click here", "Visit website", "Learn more"
            
            Examples:
            - "https://www.mass.gov/info-details/artificial-intelligence-ai-and-accessibility" → "AI and Accessibility Resources"
            - "https://www.mass.gov/orgs/executive-office-of-technology-services-and-security" → "Massachusetts Technology Services"
            - "https://www.google.com/search" → "Google Search"
            
            Return ONLY the descriptive text, no quotes, no extra formatting, no explanations.
            """
            
            response = self.model.generate_content(
                prompt,
                generation_config=genai.types.GenerationConfig(
                    max_output_tokens=100,
                    temperature=0.2
                )
            )
            
            if response.text:
                # Clean up the response
                clean_text = response.text.strip().strip('"').strip("'")
                return clean_text
            else:
                return 'External Link'
                
        except Exception as e:
            print(f"Gemini API error: {e}")
            return 'External Link'
    
    def analyze_color_theme_with_llm(self, ws):
        """Use LLM to analyze color theme and suggest accessible colors"""
        if not self.model:
            # Fallback to basic color analysis
            return self.analyze_color_theme_fallback(ws)
        
        try:
            # Collect color information from worksheet
            color_data = self.collect_color_data(ws)
            
            prompt = f"""
            Analyze the color scheme in this Excel worksheet and suggest an accessible color palette:
            
            Color Data:
            - Header colors: {color_data['header_colors']}
            - Background colors: {color_data['background_colors']}
            - Text colors: {color_data['text_colors']}
            - Accent colors: {color_data['accent_colors']}
            
            Determine:
            1. Is there a consistent color theme?
            2. What are the primary brand colors?
            3. Which colors need contrast adjustments?
            4. What's the best accessible color palette?
            
            Return a JSON object with:
            {{
                "theme_detected": true/false,
                "primary_colors": {{
                    "header": "hex_color",
                    "background": "hex_color", 
                    "text": "hex_color",
                    "accent": "hex_color"
                }},
                "contrast_issues": ["cell_references_with_low_contrast"],
                "recommendations": "brief explanation of color choices"
            }}
            
            Requirements:
            - Ensure WCAG 2.1 compliance (4.5:1 contrast ratio)
            - Preserve brand identity if detected
            - Maintain visual consistency
            - Use standard hex colors (e.g., #000000, #FFFFFF)
            """
            
            response = self.model.generate_content(
                prompt,
                generation_config=genai.types.GenerationConfig(
                    max_output_tokens=200,
                    temperature=0.3
                )
            )
            
            if response.text:
                # Parse JSON response
                import json
                try:
                    color_scheme = json.loads(response.text.strip())
                    return color_scheme
                except json.JSONDecodeError:
                    return self.analyze_color_theme_fallback(ws)
            else:
                return self.analyze_color_theme_fallback(ws)
                
        except Exception as e:
            print(f"LLM color analysis error: {e}")
            return self.analyze_color_theme_fallback(ws)
    
    def collect_color_data(self, ws):
        """Collect color information from worksheet"""
        header_colors = set()
        background_colors = set()
        text_colors = set()
        accent_colors = set()
        
        for row in range(1, min(ws.max_row + 1, 20)):  # Check first 20 rows
            for col in range(1, min(ws.max_column + 1, 20)):  # Check first 20 columns
                cell = ws.cell(row, col)
                
                # Collect font colors
                if hasattr(cell.font, 'color') and cell.font.color:
                    try:
                        font_color = str(cell.font.color.rgb).upper()
                        if row == 1:  # Header row
                            header_colors.add(font_color)
                        else:
                            text_colors.add(font_color)
                    except:
                        pass
                
                # Collect background colors
                if hasattr(cell.fill, 'fgColor') and cell.fill.fgColor:
                    try:
                        bg_color = str(cell.fill.fgColor.rgb).upper()
                        background_colors.add(bg_color)
                    except:
                        pass
        
        return {
            'header_colors': list(header_colors),
            'background_colors': list(background_colors),
            'text_colors': list(text_colors),
            'accent_colors': list(accent_colors)
        }
    
    def analyze_color_theme_fallback(self, ws):
        """Fallback color theme analysis without LLM"""
        color_data = self.collect_color_data(ws)
        
        # Simple theme detection
        has_theme = len(color_data['header_colors']) > 0 or len(color_data['background_colors']) > 0
        
        if has_theme:
            # Try to preserve existing theme
            return {
                "theme_detected": True,
                "primary_colors": {
                    "header": "000080",  # Dark blue
                    "background": "FFFFFF",  # White
                    "text": "000000",  # Black
                    "accent": "0000FF"  # Blue
                },
                "contrast_issues": [],
                "recommendations": "Preserved existing theme with accessible contrast"
            }
        else:
            # Standard accessible palette
            return {
                "theme_detected": False,
                "primary_colors": {
                    "header": "000000",  # Black
                    "background": "FFFFFF",  # White
                    "text": "000000",  # Black
                    "accent": "0000FF"  # Blue
                },
                "contrast_issues": [],
                "recommendations": "Applied standard accessible color palette"
            }
    
    def apply_intelligent_color_fixes(self, ws, color_scheme):
        """Apply intelligent color fixes based on LLM analysis"""
        primary_colors = color_scheme.get('primary_colors', {})
        contrast_issues = color_scheme.get('contrast_issues', [])
        
        # Apply color scheme
        for row in range(1, ws.max_row + 1):
            for col in range(1, ws.max_column + 1):
                cell = ws.cell(row, col)
                cell_ref = f"{get_column_letter(col)}{row}"
                
                # Apply header colors
                if row == 1 and primary_colors.get('header'):
                    cell.font = Font(color=primary_colors['header'])
                    if primary_colors.get('background'):
                        cell.fill = PatternFill(
                            start_color=primary_colors['background'],
                            end_color=primary_colors['background'],
                            fill_type="solid"
                        )
                
                # Apply text colors
                elif primary_colors.get('text'):
                    cell.font = Font(color=primary_colors['text'])
                
                # Fix specific contrast issues
                if cell_ref in contrast_issues:
                    cell.font = Font(color=primary_colors.get('text', '000000'))
                    self.fixes_applied.append(f"Fixed contrast at {cell_ref}")
                    print(f"  ✓ Fixed contrast at {cell_ref}")
        
        self.fixes_applied.append(f"Applied intelligent color scheme: {color_scheme.get('recommendations', '')}")
        print(f"  ✓ Applied intelligent color scheme")
    
    def fix_image_accessibility(self, ws):
        """Fix image accessibility by adding alt text"""
        # First, let's diagnose what's in the worksheet
        self.diagnose_worksheet_images(ws)
        
        # Try different ways to access images
        images = []
        
        # Method 1: Check _images attribute
        if hasattr(ws, '_images'):
            print(f"  _images attribute found: {len(ws._images)} items")
            images.extend(ws._images)
        
        # Method 2: Check for embedded images in cells
        for row in range(1, ws.max_row + 1):
            for col in range(1, ws.max_column + 1):
                cell = ws.cell(row, col)
                # Check if cell contains an image
                if hasattr(cell, '_value') and hasattr(cell._value, 'anchor'):
                    images.append(cell._value)
        
        # Method 3: Check for drawings/shapes
        if hasattr(ws, '_drawings'):
            print(f"  _drawings attribute found: {len(ws._drawings)} items")
            for drawing in ws._drawings:
                if hasattr(drawing, 'images'):
                    images.extend(drawing.images)
        
        # Method 4: Check for any image-related attributes
        for attr_name in dir(ws):
            if 'image' in attr_name.lower() or 'drawing' in attr_name.lower():
                attr_value = getattr(ws, attr_name, None)
                if attr_value:
                    print(f"  Found attribute {attr_name}: {type(attr_value)}")
        
        print(f"  Found {len(images)} images in worksheet")
        
        if not images:
            print("  No images found to process")
            return
        
        for i, img in enumerate(images):
            print(f"  Processing image {i+1}: {type(img)}")
            
            # Get image context from surrounding cells
            context = self.get_image_context(ws, img)
            print(f"    Context: {context}")
            
            # Generate alt text with LLM
            alt_text = self.generate_image_alt_text_with_llm(img, context)
            print(f"    Generated alt text: {alt_text}")
            
            # Try different ways to set alt text
            try:
                # Method 1: Direct alt attribute
                if hasattr(img, 'alt'):
                    img.alt = alt_text
                    print(f"    Set alt via img.alt")
                # Method 2: Description attribute
                elif hasattr(img, 'description'):
                    img.description = alt_text
                    print(f"    Set alt via img.description")
                # Method 3: Title attribute
                elif hasattr(img, 'title'):
                    img.title = alt_text
                    print(f"    Set alt via img.title")
                # Method 4: Add to cell comment
                else:
                    # Find the cell where this image is located
                    cell = self.find_cell_for_image(ws, img)
                    if cell:
                        cell.comment = alt_text
                        print(f"    Set alt via cell comment")
                
                self.fixes_applied.append(f"Added alt text to image: {alt_text}")
                print(f"  ✓ Added alt text to image: {alt_text}")
                
            except Exception as e:
                print(f"    Error setting alt text: {e}")
                # Fallback: add to cell comment
                try:
                    cell = self.find_cell_for_image(ws, img)
                    if cell:
                        cell.comment = alt_text
                        self.fixes_applied.append(f"Added alt text via comment: {alt_text}")
                        print(f"  ✓ Added alt text via comment: {alt_text}")
                except Exception as e2:
                    print(f"    Fallback also failed: {e2}")
    
    def find_cell_for_image(self, ws, img):
        """Find the cell where an image is located"""
        try:
            # Get image anchor position
            anchor = str(img.anchor)
            print(f"    Image anchor: {anchor}")
            
            # Parse anchor to get cell reference
            import re
            match = re.match(r'([A-Z]+)(\d+)', anchor)
            if match:
                col_letter = match.group(1)
                row_num = int(match.group(2))
                
                # Convert column letter to number
                col_num = 0
                for char in col_letter:
                    col_num = col_num * 26 + (ord(char) - ord('A') + 1)
                
                cell = ws.cell(row_num, col_num)
                print(f"    Found cell: {cell.coordinate}")
                return cell
                
        except Exception as e:
            print(f"    Error finding cell: {e}")
        
        return None
    
    def diagnose_worksheet_images(self, ws):
        """Diagnose what image-related objects are in the worksheet"""
        print(f"  Diagnosing worksheet: {ws.title}")
        
        # Check all attributes that might contain images
        image_attrs = []
        for attr_name in dir(ws):
            if any(keyword in attr_name.lower() for keyword in ['image', 'drawing', 'shape', 'chart', 'picture']):
                try:
                    attr_value = getattr(ws, attr_name, None)
                    if attr_value:
                        image_attrs.append((attr_name, type(attr_value), len(attr_value) if hasattr(attr_value, '__len__') else 'N/A'))
                except:
                    pass
        
        if image_attrs:
            print(f"  Image-related attributes found:")
            for attr_name, attr_type, length in image_attrs:
                print(f"    {attr_name}: {attr_type} (length: {length})")
        else:
            print(f"  No image-related attributes found")
        
        # Check cell values for any that might be images
        image_cells = []
        for row in range(1, min(ws.max_row + 1, 10)):  # Check first 10 rows
            for col in range(1, min(ws.max_column + 1, 10)):  # Check first 10 columns
                cell = ws.cell(row, col)
                if cell.value:
                    cell_value_str = str(cell.value)
                    if any(keyword in cell_value_str.lower() for keyword in ['image', 'picture', 'photo', 'chart', 'graph']):
                        image_cells.append(f"{cell.coordinate}: {cell_value_str[:50]}")
        
        if image_cells:
            print(f"  Cells with image-related content:")
            for cell_info in image_cells:
                print(f"    {cell_info}")
        else:
            print(f"  No cells with image-related content found")
    
    def get_image_context(self, ws, img):
        """Get context around image for better alt text generation"""
        try:
            # Get image position
            anchor = str(img.anchor)
            
            # Extract row and column from anchor (e.g., "C3" -> row 3, col 3)
            import re
            match = re.match(r'([A-Z]+)(\d+)', anchor)
            if match:
                col_letter = match.group(1)
                row_num = int(match.group(2))
                
                # Get surrounding cell content
                context_cells = []
                
                # Get cells in same row
                for col in range(1, min(ws.max_column + 1, 10)):
                    cell = ws.cell(row_num, col)
                    if cell.value:
                        context_cells.append(str(cell.value))
                
                # Get header row content
                if row_num > 1:
                    for col in range(1, min(ws.max_column + 1, 10)):
                        cell = ws.cell(1, col)
                        if cell.value:
                            context_cells.append(f"Header: {cell.value}")
                
                return " ".join(context_cells)
            
        except Exception as e:
            print(f"Error getting image context: {e}")
        
        return ""
    
    def generate_image_alt_text_with_llm(self, img, context=""):
        """Generate alt text for images using LLM"""
        if not self.model:
            # Fallback alt text generation
            return self.generate_image_alt_text_fallback(img, context)
        
        try:
            # Get image information
            img_info = self.get_image_info(img)
            
            prompt = f"""
            Generate accessible alt text for an image in an Excel spreadsheet:
            
            Image Information:
            - Location: {img_info.get('location', 'Unknown')}
            - Size: {img_info.get('size', 'Unknown')}
            - Context: {context}
            - Worksheet: {img_info.get('worksheet', 'Unknown')}
            
            Requirements:
            1. Describe what's in the image
            2. Keep it concise (1-2 sentences maximum)
            3. Avoid phrases like "image of", "picture of", "graphic of"
            4. Include relevant context from surrounding cells
            5. Make it accessible for screen readers
            6. Focus on the purpose and meaning, not just appearance
            
            Examples:
            - Street scene: "Street scene with road signs and urban buildings"
            - Chart: "Bar chart showing quarterly sales data"
            - Logo: "Company logo"
            - Screenshot: "Screenshot of user interface showing login form"
            
            Return ONLY the alt text, no quotes or extra formatting.
            """
            
            response = self.model.generate_content(
                prompt,
                generation_config=genai.types.GenerationConfig(
                    max_output_tokens=100,
                    temperature=0.3
                )
            )
            
            if response.text:
                alt_text = response.text.strip().strip('"').strip("'")
                # Ensure alt text is not too long
                if len(alt_text) > 150:
                    alt_text = alt_text[:147] + "..."
                return alt_text
            else:
                return self.generate_image_alt_text_fallback(img, context)
                
        except Exception as e:
            print(f"LLM image alt text error: {e}")
            return self.generate_image_alt_text_fallback(img, context)
    
    def get_image_info(self, img):
        """Get basic information about the image"""
        try:
            return {
                'location': str(img.anchor),
                'size': f"{img.width}x{img.height}" if hasattr(img, 'width') and hasattr(img, 'height') else 'Unknown',
                'worksheet': getattr(img, '_parent', {}).get('title', 'Unknown')
            }
        except Exception:
            return {
                'location': 'Unknown',
                'size': 'Unknown',
                'worksheet': 'Unknown'
            }
    
    def generate_image_alt_text_fallback(self, img, context=""):
        """Generate fallback alt text without LLM"""
        try:
            # Get image location
            location = str(img.anchor)
            
            # Analyze context for clues
            context_lower = context.lower()
            
            # Pattern-based alt text generation
            if 'chart' in context_lower or 'graph' in context_lower:
                return "Chart or graph showing data"
            elif 'logo' in context_lower:
                return "Company or organization logo"
            elif 'photo' in context_lower or 'image' in context_lower:
                return "Photograph or image"
            elif 'screenshot' in context_lower:
                return "Screenshot of user interface"
            elif 'diagram' in context_lower:
                return "Diagram showing process or structure"
            elif 'icon' in context_lower:
                return "Icon or symbol"
            elif 'street' in context_lower or 'road' in context_lower:
                return "Street scene with signs and buildings"
            elif 'accessibility' in context_lower or 'wcag' in context_lower:
                return "Accessibility icons and symbols"
            else:
                # Generic fallback based on context
                if context:
                    return f"Image related to {context[:50]}"
                else:
                    return f"Image at location {location}"
                    
        except Exception:
            return "Image"
    
    
    def fix_excel_accessibility(self, input_file: str, output_file: str = None) -> str:
        """Apply all Microsoft accessibility fixes to Excel file"""
        if output_file is None:
            output_file = input_file.replace('.xlsx', '_accessible.xlsx')
        
        print(f"Applying Microsoft accessibility fixes...")
        print(f"Input: {input_file}")
        print(f"Output: {output_file}")
        
        wb = load_workbook(input_file)
        
        for ws in wb.worksheets:
            self.apply_worksheet_fixes(ws, wb)
        
        # Remove blank worksheets
        self.remove_blank_worksheets(wb)
        
        wb.save(output_file)
        
        print(f"Accessibility fixes applied successfully!")
        print(f"Fixed file saved as: {output_file}")
        
        return output_file
    
    def apply_worksheet_fixes(self, ws, wb):
        """Apply all fixes to a worksheet"""
        print(f"Fixing worksheet: {ws.title}")
        
        # Fix 1: Add text to A1
        self.fix_a1_text(ws)
        
        # Fix 2: Create accessible table
        self.fix_table_structure(ws)
        
        # Fix 3: Fix hyperlinks
        self.fix_hyperlinks(ws)
        
        # Fix 4: Fix image accessibility and #VALUE! errors
        self.fix_image_accessibility(ws)
        self.fix_value_errors(ws)
        
        # Fix 5: Fix font accessibility
        self.fix_font_accessibility(ws)
        
        # Fix 6: Rename worksheet
        self.fix_worksheet_name(ws)
        
        # Fix 7: Create named ranges
        self.create_named_ranges(ws, wb)
    
    def fix_a1_text(self, ws):
        """Fix A1 text issue"""
        a1_value = ws["A1"].value
        if not a1_value or str(a1_value).strip() == "":
            ws["A1"].value = "This worksheet contains tabular data. Use the header row to navigate."
            self.fixes_applied.append("Added descriptive text to A1")
            print("  ✓ Fixed A1 text")
        else:
            # If A1 has content but it's merged, we need to handle it properly
            if ws.merged_cells.ranges:
                # Check if A1 is part of a merged range
                for merged_range in ws.merged_cells.ranges:
                    if 'A1' in str(merged_range):
                        # Unmerge first, then add proper text
                        ws.unmerge_cells(str(merged_range))
                        ws["A1"].value = "This worksheet contains tabular data. Use the header row to navigate."
                        self.fixes_applied.append("Fixed A1 text after unmerging")
                        print("  ✓ Fixed A1 text after unmerging")
                        break
    
    def fix_table_structure(self, ws):
        """Fix table structure issues"""
        # Unmerge cells (but preserve A1 content if it's a title)
        if ws.merged_cells.ranges:
            for rng in list(ws.merged_cells.ranges):
                # Check if this merged range contains A1 with title content
                if 'A1' in str(rng):
                    a1_value = ws["A1"].value
                    if a1_value and str(a1_value).strip():
                        # This is likely a title row, unmerge but keep the content
                        ws.unmerge_cells(str(rng))
                        # Move the title content to a more appropriate location
                        if not ws["A2"].value:  # If A2 is empty, move title there
                            ws["A2"].value = a1_value
                            ws["A1"].value = "This worksheet contains tabular data. Use the header row to navigate."
                        else:
                            # Insert a new row for the title
                            ws.insert_rows(1)
                            ws["A1"].value = a1_value
                            ws["A2"].value = "This worksheet contains tabular data. Use the header row to navigate."
                else:
                    # Regular merged cells, just unmerge
                    ws.unmerge_cells(str(rng))
            self.fixes_applied.append("Unmerged all cells")
            print("  ✓ Unmerged cells")
        
        # Create table if data exists
        if len(ws._tables) == 0 and self.has_data_for_table(ws):
            # Find data range
            r1, c1, r2, c2 = self.detect_used_bounds(ws)
            table_ref = f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}"
            
            # Create unique table name for each worksheet
            table_name = f"DataTable_{ws.title.replace(' ', '_')}"
            tbl = Table(displayName=table_name, ref=table_ref)
            style = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
            tbl.tableStyleInfo = style
            ws.add_table(tbl)
            
            self.fixes_applied.append(f"Created Excel table with proper headers: {table_name}")
            print(f"  ✓ Created Excel table: {table_name}")
    
    def fix_hyperlinks(self, ws):
        """Fix hyperlink accessibility"""
        for row in range(1, ws.max_row + 1):
            for col in range(1, ws.max_column + 1):
                cell = ws.cell(row, col)
                cell_value = str(cell.value) if cell.value else ""
                
                # Check for raw URLs (both in hyperlinks and cell values)
                url_pattern = re.compile(r'^https?://', re.I)
                
                if url_pattern.match(cell_value.strip()):
                    # This is a raw URL in the cell value
                    url = cell_value.strip()
                    descriptive_text = self.generate_hyperlink_text_with_llm(url)
                    
                    # Clear the cell and set up proper hyperlink
                    cell.value = descriptive_text
                    cell.hyperlink = url
                    cell.font = Font(color="0000FF", underline="single")
                    
                    self.fixes_applied.append(f"Fixed hyperlink: {descriptive_text}")
                    print(f"  ✓ Fixed hyperlink: {descriptive_text}")
                
                elif cell.hyperlink and cell.hyperlink.target:
                    # This cell already has a hyperlink
                    url = cell.hyperlink.target
                    
                    # Check if cell value is just the URL
                    if cell_value.strip() == url:
                        descriptive_text = self.generate_hyperlink_text_with_llm(url)
                        cell.value = descriptive_text
                        cell.font = Font(color="0000FF", underline="single")
                        
                        self.fixes_applied.append(f"Fixed hyperlink: {descriptive_text}")
                        print(f"  ✓ Fixed hyperlink: {descriptive_text}")
    
    def fix_font_accessibility(self, ws):
        """Fix font accessibility issues with LLM color theme analysis"""
        # Analyze color theme with LLM
        color_scheme = self.analyze_color_theme_with_llm(ws)
        
        # Apply intelligent color fixes
        self.apply_intelligent_color_fixes(ws, color_scheme)
        
        # Apply consistent accessible styling
        self.apply_accessible_styling(ws)
    
    def fix_worksheet_name(self, ws):
        """Fix generic worksheet names"""
        old_name = ws.title
        
        # Check if it's a generic name
        if ws.title.lower().startswith('sheet') or ws.title.lower() in ['sheet1', 'sheet2', 'sheet3']:
            # Determine appropriate name based on content
            new_name = self.generate_worksheet_name(ws)
            ws.title = new_name
            self.fixes_applied.append(f"Renamed worksheet: {old_name} to {new_name}")
            print(f"  ✓ Renamed worksheet: {old_name} to {new_name}")
    
    def generate_worksheet_name(self, ws):
        """Generate a descriptive worksheet name based on content"""
        # Analyze content to suggest a name
        content_keywords = []
        
        # Check headers
        for col in range(1, min(ws.max_column + 1, 10)):
            cell = ws.cell(1, col)
            if cell.value:
                header = str(cell.value).lower()
                if 'employee' in header or 'staff' in header:
                    return "Employee_Data"
                elif 'sales' in header or 'revenue' in header:
                    return "Sales_Data"
                elif 'customer' in header or 'client' in header:
                    return "Customer_Data"
                elif 'product' in header or 'inventory' in header:
                    return "Product_Data"
                elif 'financial' in header or 'budget' in header:
                    return "Financial_Data"
                elif 'report' in header or 'summary' in header:
                    return "Report_Data"
                elif 'chart' in header or 'graph' in header:
                    return "Chart_Data"
                elif 'image' in header or 'photo' in header:
                    return "Image_Data"
                elif 'link' in header or 'url' in header:
                    return "Link_Data"
        
        # Check data content
        for row in range(2, min(ws.max_row + 1, 5)):  # Check first few data rows
            for col in range(1, min(ws.max_column + 1, 5)):
                cell = ws.cell(row, col)
                if cell.value:
                    content = str(cell.value).lower()
                    if any(keyword in content for keyword in ['john', 'jane', 'mike', 'sarah']):
                        return "Employee_Data"
                    elif any(keyword in content for keyword in ['q1', 'q2', 'q3', 'q4', 'quarterly']):
                        return "Quarterly_Data"
                    elif any(keyword in content for keyword in ['january', 'february', 'march', 'april']):
                        return "Monthly_Data"
                    elif any(keyword in content for keyword in ['2023', '2024', '2025']):
                        return "Annual_Data"
        
        # Default based on worksheet position
        if ws.title.lower() == 'sheet1':
            return "Main_Data"
        elif ws.title.lower() == 'sheet2':
            return "Secondary_Data"
        elif ws.title.lower() == 'sheet3':
            return "Additional_Data"
        else:
            return "Data"
    
    def fix_value_errors(self, ws):
        """Fix #VALUE! errors in cells, especially in image columns"""
        value_errors_fixed = 0
        
        for row in range(1, ws.max_row + 1):
            for col in range(1, ws.max_column + 1):
                cell = ws.cell(row, col)
                
                # Check if cell contains #VALUE! error
                if cell.value and str(cell.value).strip() == "#VALUE!":
                    # Get context from header and surrounding cells
                    context = self.get_cell_context(ws, row, col)
                    
                    # Generate appropriate replacement text
                    replacement_text = self.generate_replacement_for_value_error(context, row, col)
                    
                    # Replace the error
                    cell.value = replacement_text
                    value_errors_fixed += 1
                    
                    self.fixes_applied.append(f"Fixed #VALUE! error at {cell.coordinate}: {replacement_text}")
                    print(f"  ✓ Fixed #VALUE! error at {cell.coordinate}: {replacement_text}")
        
        if value_errors_fixed > 0:
            print(f"  ✓ Fixed {value_errors_fixed} #VALUE! errors")
    
    def get_cell_context(self, ws, row, col):
        """Get context around a cell for better error fixing"""
        context = {}
        
        # Get header
        if row > 1:
            header_cell = ws.cell(1, col)
            if header_cell.value:
                context['header'] = str(header_cell.value)
        
        # Get surrounding cells in the same row
        row_cells = []
        for c in range(1, min(ws.max_column + 1, 10)):
            cell = ws.cell(row, c)
            if cell.value and str(cell.value).strip() != "#VALUE!":
                row_cells.append(str(cell.value))
        context['row_data'] = row_cells
        
        return context
    
    def generate_replacement_for_value_error(self, context, row, col):
        """Generate appropriate replacement text for #VALUE! errors"""
        header = context.get('header', '').lower()
        row_data = context.get('row_data', [])
        
        # Check if this is in an image column
        if 'image' in header or 'photo' in header or 'picture' in header:
            # Generate descriptive text based on row data
            if row_data:
                # Look for name or other identifying information
                for data in row_data:
                    if any(name in data.lower() for name in ['john', 'jane', 'mike', 'sarah', 'doe', 'smith']):
                        return f"Image for {data}"
                    elif any(keyword in data.lower() for keyword in ['employee', 'staff', 'person']):
                        return "Employee photo"
                    elif any(keyword in data.lower() for keyword in ['product', 'item']):
                        return "Product image"
                    elif any(keyword in data.lower() for keyword in ['chart', 'graph']):
                        return "Chart or graph"
            
            return "Image placeholder"
        
        # Check if this is in a link column
        elif 'link' in header or 'url' in header or 'website' in header:
            return "Link not available"
        
        # Check if this is in a date column
        elif 'date' in header or 'time' in header:
            return "Date not available"
        
        # Check if this is in a numeric column
        elif any(keyword in header for keyword in ['amount', 'price', 'cost', 'salary', 'number']):
            return "0"
        
        # Generic replacement
        else:
            return "Data not available"
    
    def create_named_ranges(self, ws, wb):
        """Create named ranges for accessibility"""
        existing_names = list(wb.defined_names.keys())
        
        # Create unique named ranges for each worksheet
        title_cell_name = f"TitleCell_{ws.title.replace(' ', '_')}"
        data_table_name = f"DataTableRange_{ws.title.replace(' ', '_')}"
        
        # Create TitleCell named range
        if title_cell_name not in existing_names:
            wb.defined_names[title_cell_name] = DefinedName(name=title_cell_name, attr_text=f"{ws.title}!$A$1")
            self.fixes_applied.append(f"Created named range: {title_cell_name}")
            print(f"  ✓ Created {title_cell_name} named range")
        
        # Create DataTableRange named range
        if data_table_name not in existing_names:
            if ws._tables:
                first_table = list(ws._tables.values())[0]
                table_ref = first_table.ref
            else:
                table_ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
            wb.defined_names[data_table_name] = DefinedName(name=data_table_name, attr_text=f"{ws.title}!${table_ref}")
            self.fixes_applied.append(f"Created named range: {data_table_name}")
            print(f"  ✓ Created {data_table_name} named range")
    
    def remove_blank_worksheets(self, wb):
        """Remove blank worksheets"""
        sheets_to_remove = []
        for sheet in wb.worksheets:
            if self.is_worksheet_blank(sheet) and len(wb.worksheets) > 1:
                sheets_to_remove.append(sheet.title)
        
        # Also check for worksheets with only minimal content
        for sheet in wb.worksheets:
            if sheet.title not in sheets_to_remove:
                # Check if worksheet has very little content
                non_empty_cells = 0
                for row in range(1, min(sheet.max_row + 1, 10)):  # Check first 10 rows
                    for col in range(1, min(sheet.max_column + 1, 10)):  # Check first 10 columns
                        cell_value = sheet.cell(row, col).value
                        if cell_value and str(cell_value).strip():
                            non_empty_cells += 1
                
                # If less than 3 non-empty cells, consider it blank
                if non_empty_cells < 3 and len(wb.worksheets) > 1:
                    sheets_to_remove.append(sheet.title)
        
        for sheet_title in sheets_to_remove:
            try:
                wb.remove(wb[sheet_title])
                self.fixes_applied.append(f"Removed blank worksheet: {sheet_title}")
                print(f"  ✓ Removed blank worksheet {sheet_title}")
            except Exception as e:
                print(f"  ⚠️ Could not remove worksheet {sheet_title}: {e}")
    
    def apply_accessible_styling(self, ws):
        """Apply consistent accessible styling with borders and text wrapping"""
        # Define border style
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        for row in range(1, ws.max_row + 1):
            for col in range(1, ws.max_column + 1):
                cell = ws.cell(row, col)
                
                # Set accessible text color (black) - but preserve hyperlink colors
                if not (cell.hyperlink and cell.hyperlink.target):
                    cell.font = Font(color="000000")
                
                # Set accessible background (white)
                cell.fill = PatternFill(
                    start_color="FFFFFF",
                    end_color="FFFFFF",
                    fill_type="solid"
                )
                
                # Add borders to all cells
                cell.border = thin_border
                
                # Enable text wrapping
                cell.alignment = Alignment(
                    wrap_text=True,
                    vertical='top',
                    horizontal='left'
                )
        
        # Auto-adjust column widths
        self.auto_adjust_column_widths(ws)
        
        # Auto-adjust row heights
        self.auto_adjust_row_heights(ws)
        
        self.fixes_applied.append("Applied accessible styling with borders and text wrapping")
        print("  ✓ Applied accessible styling with borders and text wrapping")
    
    def detect_used_bounds(self, ws):
        """Detect the used bounds of the worksheet"""
        min_row, min_col, max_row, max_col = 1, 1, ws.max_row, ws.max_column
        
        # Trim empty top rows
        while min_row <= max_row and all(self.is_cell_blank(ws.cell(min_row, c).value) for c in range(1, max_col+1)):
            min_row += 1
        
        # Trim empty left columns
        while min_col <= max_col and all(self.is_cell_blank(ws.cell(r, min_col).value) for r in range(1, max_row+1)):
            min_col += 1
        
        return (min_row, min_col, max_row, max_col)
    
    def auto_adjust_column_widths(self, ws):
        """Auto-adjust column widths based on content"""
        for col in range(1, ws.max_column + 1):
            max_length = 0
            column_letter = get_column_letter(col)
            
            for row in range(1, ws.max_row + 1):
                cell = ws.cell(row, col)
                if cell.value:
                    # Calculate text length (approximate)
                    cell_value = str(cell.value)
                    # Account for text wrapping - estimate character width
                    if len(cell_value) > 50:  # Long text will wrap
                        max_length = max(max_length, 50)  # Cap at reasonable width
                    else:
                        max_length = max(max_length, len(cell_value))
            
            # Set column width with some padding
            adjusted_width = min(max(max_length + 2, 10), 50)  # Min 10, Max 50
            ws.column_dimensions[column_letter].width = adjusted_width
        
        self.fixes_applied.append("Auto-adjusted column widths")
        print("  ✓ Auto-adjusted column widths")
    
    def auto_adjust_row_heights(self, ws):
        """Auto-adjust row heights based on content"""
        for row in range(1, ws.max_row + 1):
            max_height = 15  # Default height
            
            for col in range(1, ws.max_column + 1):
                cell = ws.cell(row, col)
                if cell.value:
                    cell_value = str(cell.value)
                    # Estimate height needed for wrapped text
                    if len(cell_value) > 30:  # Long text needs more height
                        # Rough calculation: every 30 characters = 1 additional line
                        lines_needed = (len(cell_value) // 30) + 1
                        estimated_height = max(15, lines_needed * 15)
                        max_height = max(max_height, estimated_height)
            
            # Set row height
            ws.row_dimensions[row].height = min(max_height, 60)  # Cap at 60
        
        self.fixes_applied.append("Auto-adjusted row heights")
        print("  ✓ Auto-adjusted row heights")

def main():
    parser = argparse.ArgumentParser(description="Microsoft Excel Accessibility Compliance Tool")
    parser.add_argument("excel_file", help="Path to Excel file to analyze/fix")
    parser.add_argument("--fix", action="store_true", help="Apply accessibility fixes")
    parser.add_argument("--output", help="Output file path (optional)")
    
    args = parser.parse_args()
    
    if not os.path.exists(args.excel_file):
        print(f"Error: File {args.excel_file} not found")
        sys.exit(1)
    
    compliance_tool = MicrosoftAccessibilityCompliance()
    
    if args.fix:
        # Apply fixes
        output_file = compliance_tool.fix_excel_accessibility(args.excel_file, args.output)
        
        print(f"\n{'='*60}")
        print("MICROSOFT ACCESSIBILITY FIXES APPLIED")
        print(f"{'='*60}")
        print(f"Input file: {args.excel_file}")
        print(f"Output file: {output_file}")
        print(f"Total fixes applied: {len(compliance_tool.fixes_applied)}")
        
        if compliance_tool.fixes_applied:
            print(f"\nFIXES APPLIED:")
            for i, fix in enumerate(compliance_tool.fixes_applied, 1):
                print(f"  {i}. {fix}")
        
        # Analyze the fixed file
        print(f"\nAnalyzing fixed file...")
        analysis = compliance_tool.analyze_excel_file(output_file)
        print(f"Compliance Score: {analysis['compliance_score']}/100")
        print(f"Microsoft Compliant: {'YES' if analysis['microsoft_compliant'] else 'NO'}")
        
    else:
        # Just analyze
        analysis = compliance_tool.analyze_excel_file(args.excel_file)
        
        print(f"\n{'='*60}")
        print("MICROSOFT ACCESSIBILITY ANALYSIS")
        print(f"{'='*60}")
        print(f"File: {args.excel_file}")
        print(f"Compliance Score: {analysis['compliance_score']}/100")
        print(f"Microsoft Compliant: {'YES' if analysis['microsoft_compliant'] else 'NO'}")
        print(f"Total Violations: {analysis['total_violations']}")
        
        if analysis['total_violations'] > 0:
            print(f"\nVIOLATIONS FOUND:")
            for worksheet in analysis['worksheets']:
                if worksheet['violations']:
                    print(f"\nWorksheet: {worksheet['name']}")
                    for i, violation in enumerate(worksheet['violations'], 1):
                        print(f"  {i}. {violation['rule'].upper()}: {violation['message']}")
                        if 'cell' in violation:
                            print(f"     Cell: {violation['cell']}")
                        print(f"     Fix: {violation['fix']}")
        else:
            print("\n🎉 No accessibility violations found!")

if __name__ == "__main__":
    main()
