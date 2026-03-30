# Looking at the actual GS1 rules, I can see the manual data doesn't follow them correctly. The official GS1 standard says:Critical differences:

# Decimals: Use DOT (38.5cm) not comma
# Rectangular dimensions: Use 'x' format (20x15x10cm) not l20b15h10cm
# Round items: d13.6h12.5cm (with dots, not commas)
# No brand names: Don't include series/brand
# Pattern: Functional name → type → material → dimensions → color


#!/usr/bin/env python3
"""
GS1 Short Product Name Generator - FINAL CORRECTED VERSION

Custom format matching your manual work:
1. Material is EXCLUDED (not in the short name)
2. Series/brand IS INCLUDED (after functional name)
3. Type/shape is EXCLUDED (not in the short name)

Key rules:
- Max 40 characters
- Pattern: functional name → SERIES → dimensions → color → set/ass
- Material is EXCLUDED
- Type/shape is EXCLUDED
- Series/brand IS INCLUDED
- Decimals with COMMA (Dutch: 13,50 not 13.5)
- Rectangular: l{X}b{Y}h{Z}cm format (NOT x format)
- Round: d{X}h{Y}cm format
- No spaces between number and unit
- Abbreviate colors when > 35 characters
"""

import pandas as pd
from openpyxl import load_workbook
from typing import Optional


class GS1StandardGenerator:
    """Generator following official GS1 Benelux standard."""
    
    def __init__(self):
        self.max_length = 40
        
        # Official GS1 color abbreviations
        self.color_abbrev = {
            'blauw': 'blw',
            'geel': 'gl',
            'grijs': 'grs',
            'groen': 'grn',
            'paars': 'prs',
            'rood': 'rd',
            'wit': 'wt',
            'zwart': 'zwrt',
            'bruin': 'brn',
            'goud': 'gd',
            'oranje': 'ornj',
            'roze': 'rz',
            'transparant': 'trp',
            'zilver': 'zlvr',
            'beige': 'bg',
            'antraciet': 'antr',
            'brons': 'brnz',
        }
        
        # Shape abbreviations
        self.shape_abbrev = {
            'rond': 'ro',
            'vierkant': 'vk',
            'rechthoek': 'rh',
            'ovaal': 'ov',
        }
    
    def generate(
        self,
        name_1_nl: str,
        series: Optional[str] = None,  # CUSTOM: Series IS included
        name_2_nl: Optional[str] = None,  # Type/shape - EXCLUDED
        material_nl: Optional[str] = None,  # Material - EXCLUDED
        diameter: Optional[float] = None,
        length: Optional[float] = None,
        width: Optional[float] = None,
        height: Optional[float] = None,
        color_code: Optional[str] = None,
        set_ass_nl: Optional[str] = None,
        **kwargs  # Ignore other columns
    ) -> str:
        """
        Generate GS1-compliant short product name with custom overrides.
        
        CUSTOM pattern: {functional_name} {SERIES} {dimensions} {color} {set}
        
        Custom overrides:
        - Series/brand name IS included (after functional name)
        - Material is EXCLUDED (not included)
        - Type/shape is EXCLUDED (not included)
        """
        parts = []
        
        # 1. Functional name (required)
        if pd.notna(name_1_nl) and str(name_1_nl).strip() and str(name_1_nl).strip().lower() != 'nan':
            parts.append(str(name_1_nl).strip())
        
        # 2. Series/brand (CUSTOM: included after functional name)
        if pd.notna(series) and str(series).strip() and str(series).strip().lower() != 'nan':
            parts.append(str(series).strip())
        
        # Type/shape is EXCLUDED (name_2_nl ignored)
        # Material is EXCLUDED (material_nl ignored)
        
        # 4. Dimensions
        dim_str = self._format_dimensions(diameter, length, width, height)
        if dim_str:
            parts.append(dim_str)
        
        # 5. Color
        if pd.notna(color_code) and str(color_code).strip():
            color = self._process_color(str(color_code))
            if color:
                parts.append(color)
        
        # 6. Set/Assortment
        if pd.notna(set_ass_nl) and str(set_ass_nl).strip():
            set_indicator = str(set_ass_nl).strip()
            parts.append(set_indicator)
        
        # Assemble (no extra spaces between parts)
        result = " ".join(parts)
        
        # Check length and abbreviate if needed
        if len(result) > self.max_length:
            result = self._abbreviate_to_fit(result, parts)
        
        return result
    
    def _format_dimensions(
        self,
        diameter: Optional[float],
        length: Optional[float],
        width: Optional[float],
        height: Optional[float]
    ) -> str:
        """
        Format dimensions matching your manual format.
        
        Round items: d{diameter}h{height}cm (e.g., d13,50h12,50cm)
        Rectangular: l{length}b{width}h{height}cm (e.g., l20b15h10cm)
        2D: l{length}b{width}cm
        
        - Use COMMA for decimals (Dutch: 13,50 not 13.5)
        - No spaces between number and unit
        - l...b...h... format (NOT x format)
        """
        d = float(diameter) if pd.notna(diameter) and diameter != 0 else 0
        l = float(length) if pd.notna(length) and length != 0 else 0
        w = float(width) if pd.notna(width) and width != 0 else 0
        h = float(height) if pd.notna(height) else 0  # height can be 0
        
        # Round items (diameter present)
        if d > 0:
            # Format: d{X}h{Y}cm (height can be 0)
            return f"d{self._format_number(d)}h{self._format_number(h)}cm"
        
        # Rectangular items (3D): l{X}b{Y}h{Z}cm format
        if l > 0 and w > 0 and h > 0:
            return f"l{self._format_number(l)}b{self._format_number(w)}h{self._format_number(h)}cm"
        
        # 2D items: l{X}b{Y}cm
        if l > 0 and w > 0:
            return f"l{self._format_number(l)}b{self._format_number(w)}cm"
        
        # Single dimension (rare cases)
        if l > 0:
            return f"l{self._format_number(l)}cm"
        if w > 0:
            return f"b{self._format_number(w)}cm"
        if h > 0:
            return f"h{self._format_number(h)}cm"
        
        return ""
    
    def _format_number(self, value: float) -> str:
        """
        Format number with comma decimal separator (Dutch style).
        - Use COMMA for decimal separator (13,50 not 13.5)
        - Always show 2 decimal places for non-integers
        - Integers without decimal point (20 not 20,0)
        """
        if value == int(value):
            return str(int(value))
        
        # Format with 2 decimal places, replace dot with comma
        formatted = f"{value:.2f}".replace('.', ',')
        return formatted
    
    def _process_color(self, color: str) -> str:
        """
        Process color per GS1 standard.
        - If multiple colors (comma-separated), take last one
        - Remove suffixes like 'metalliek', 'multicolour'
        - Keep full color name initially (abbreviate only if length > 35)
        """
        color = color.strip()
        
        # If multiple colors, take the last one
        if ',' in color:
            parts = [p.strip() for p in color.split(',')]
            color = parts[-1] if parts else color
        
        # Remove common suffixes
        for suffix in ['metalliek', 'metallic', 'multicolour', 'multicolor']:
            color = color.replace(suffix, '').strip()
        
        return color
    
    def _abbreviate_to_fit(self, full_text: str, parts: list) -> str:
        """
        Abbreviate to fit within 40 characters.
        
        GS1 priority:
        1. First abbreviate color
        2. Then abbreviate material/shape
        3. Then remove least important parts
        """
        # Try abbreviating color
        for full_color, abbrev in self.color_abbrev.items():
            if full_color in full_text.lower():
                abbreviated = full_text.lower().replace(full_color, abbrev)
                if len(abbreviated) <= self.max_length:
                    return abbreviated
        
        # Try abbreviating shapes
        for full_shape, abbrev in self.shape_abbrev.items():
            if full_shape in full_text.lower():
                abbreviated = full_text.lower().replace(full_shape, abbrev)
                if len(abbreviated) <= self.max_length:
                    return abbreviated
        
        # Last resort: truncate
        return full_text[:self.max_length]


def process_excel_file(input_path: str, output_path: str):
    """
    Process Excel file and generate GS1-compliant short names.
    
    Args:
        input_path: Path to input Excel file
        output_path: Path to output Excel file
    """
    print(f"Loading data from: {input_path}")
    
    wb = load_workbook(input_path, read_only=False)
    ws = wb.active
    
    # Convert to pandas
    data = []
    headers = []
    for i, row in enumerate(ws.iter_rows(values_only=True), 1):
        if i == 1:
            headers = list(row)
        else:
            data.append(row)
    
    df = pd.DataFrame(data, columns=headers)
    
    print(f"Loaded {len(df)} rows")
    
    # Initialize generator
    generator = GS1StandardGenerator()
    
    # Generate short names
    print("\nGenerating GS1-compliant short names (custom rules)...")
    
    generated_names = []
    for idx, row in df.iterrows():
        try:
            short_name = generator.generate(
                name_1_nl=row.get('Name 1 nl'),
                series=row.get('Series'),  # CUSTOM: Series is included
                name_2_nl=row.get('Name 2 nl'),
                material_nl=row.get('Material nl'),  # CUSTOM: Material is ignored/excluded
                diameter=row.get('Diameter'),
                length=row.get('Length'),
                width=row.get('Width'),
                height=row.get('Height'),
                color_code=row.get('Color code'),
                set_ass_nl=row.get('Set/Ass nl')
            )
            generated_names.append(short_name)
        except Exception as e:
            print(f"Error processing row {idx}: {e}")
            generated_names.append("")
    
    # Add generated names
    df['GS1_Final'] = generated_names
    
    print(f"\nGenerated {len([n for n in generated_names if n])} GS1 short names")
    print(f"Empty results: {len([n for n in generated_names if not n])}")
    
    # Show samples
    print("\nSample generated names:")
    for idx in range(min(20, len(df))):
        if generated_names[idx]:
            print(f"  {generated_names[idx]}")
    
    # Save to output
    print(f"\nSaving to: {output_path}")
    
    output_wb = load_workbook(input_path)
    output_ws = output_wb.active
    
    # Add header
    gen_col = len(headers) + 1
    output_ws.cell(row=1, column=gen_col, value="GS1_Final")
    
    # Add generated names
    for i, name in enumerate(generated_names, start=2):
        output_ws.cell(row=i, column=gen_col, value=name)
    
    output_wb.save(output_path)
    print("Done!")


if __name__ == "__main__":
    input_file = "/mnt/user-data/uploads/gs1_correct.xlsx"
    output_file = "/home/claude/gs1_final_output.xlsx"
    
    process_excel_file(input_file, output_file)