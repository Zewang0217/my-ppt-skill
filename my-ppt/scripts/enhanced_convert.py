#!/usr/bin/env python3
"""
Enhanced script to convert HTML templates to PPT with proper style parsing
"""

import os
import sys
import re
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_COLOR_TYPE
from bs4 import BeautifulSoup

class EnhancedHtmlToPptConverter:
    """Convert HTML templates to PowerPoint presentations with style parsing"""
    
    def __init__(self, slides_dir):
        """Initialize converter with slides directory"""
        self.slides_dir = Path(slides_dir)
        self.prs = Presentation()
        # Set 16:9 aspect ratio
        self.prs.slide_width = Inches(13.33)
        self.prs.slide_height = Inches(7.5)
        
        # Get HTML files sorted by name
        self.html_files = sorted(self.slides_dir.glob("*.html"))
        
        if not self.html_files:
            print(f"Error: No HTML files found in {self.slides_dir}")
            sys.exit(1)
        
        print(f"Found {len(self.html_files)} HTML files")
    
    def parse_html(self, html_file):
        """Parse HTML file and extract content, styles, and layout"""
        try:
            with open(html_file, 'r', encoding='utf-8') as f:
                content = f.read()
            
            # Use BeautifulSoup to parse HTML
            soup = BeautifulSoup(content, 'html.parser')
            
            # Extract title
            title = "Slide"
            title_tag = soup.find('title')
            if title_tag:
                title = title_tag.text.strip()
            else:
                h1_tag = soup.find('h1')
                if h1_tag:
                    title = h1_tag.text.strip()
            
            # Extract body background style
            body = soup.find('body')
            body_style = {}
            if body and body.has_attr('style'):
                body_style = self.parse_css(body['style'])
            
            # Extract all text content and styles
            text_elements = []
            for tag in soup.find_all(['h1', 'h2', 'h3', 'p', 'li']):
                element = {
                    'tag': tag.name,
                    'text': tag.text.strip(),
                    'style': {}
                }
                if tag.has_attr('style'):
                    element['style'] = self.parse_css(tag['style'])
                # Also check for class styles (simplified)
                if tag.has_attr('class'):
                    element['class'] = tag['class']
                text_elements.append(element)
            
            # Extract slide type from filename
            slide_type = html_file.stem.split("-")[1]
            
            return {
                'title': title,
                'slide_type': slide_type,
                'body_style': body_style,
                'text_elements': text_elements,
                'html_content': content
            }
        except Exception as e:
            print(f"Error parsing HTML file {html_file}: {e}")
            # Return default values
            return {
                'title': "Slide",
                'slide_type': "content",
                'body_style': {},
                'text_elements': [],
                'html_content': ""
            }
    
    def parse_css(self, css_string):
        """Parse CSS string into a dictionary"""
        styles = {}
        if not css_string:
            return styles
        
        # Split CSS declarations
        declarations = css_string.split(';')
        for decl in declarations:
            decl = decl.strip()
            if ':' in decl:
                prop, val = decl.split(':', 1)
                prop = prop.strip().lower()
                val = val.strip()
                styles[prop] = val
        
        return styles
    
    def rgb_to_hex(self, rgb_value):
        """Convert RGB color value to hex"""
        # Handle rgb(r, g, b) format
        rgb_match = re.match(r'rgb\((\d+),\s*(\d+),\s*(\d+)\)', rgb_value)
        if rgb_match:
            r, g, b = map(int, rgb_match.groups())
            return f"{r:02x}{g:02x}{b:02x}"
        # Handle hex format (with or without #)
        hex_match = re.match(r'#?([0-9a-fA-F]{6})', rgb_value)
        if hex_match:
            return hex_match.group(1)
        # Return default color if not recognized
        return "ffffff"
    
    def apply_background(self, slide, body_style):
        """Apply background style to slide"""
        if 'background-color' in body_style:
            color_hex = self.rgb_to_hex(body_style['background-color'])
            r = int(color_hex[0:2], 16)
            g = int(color_hex[2:4], 16)
            b = int(color_hex[4:6], 16)
            
            # Set slide background color
            background = slide.background
            fill = background.fill
            fill.solid()
            fill.fore_color.rgb = RGBColor(r, g, b)
        
        # TODO: Add support for background images and gradients
    
    def create_enhanced_slide(self, html_data):
        """Create a slide with styles from HTML data"""
        # For now, we'll use layout based on slide type, but apply background
        if html_data['slide_type'] == "title":
            slide_layout = self.prs.slide_layouts[0]  # Title and Content
        elif html_data['slide_type'] == "agenda" or html_data['slide_type'] == "content":
            slide_layout = self.prs.slide_layouts[1]  # Title and Content
        elif html_data['slide_type'] == "chart":
            slide_layout = self.prs.slide_layouts[5]  # Title Only
        elif html_data['slide_type'] == "summary":
            slide_layout = self.prs.slide_layouts[1]  # Title and Content
        else:
            slide_layout = self.prs.slide_layouts[1]  # Default
        
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Apply background style
        self.apply_background(slide, html_data['body_style'])
        
        # Set title
        title = slide.shapes.title
        title.text = html_data['title']
        
        # Try to extract title color from HTML if available
        title_color = "3B82F6"  # Default blue
        for elem in html_data['text_elements']:
            if elem['tag'] == 'h1':
                if 'color' in elem['style']:
                    title_color = self.rgb_to_hex(elem['style']['color'])
                break
        
        r = int(title_color[0:2], 16)
        g = int(title_color[2:4], 16)
        b = int(title_color[4:6], 16)
        title.text_frame.paragraphs[0].font.color.rgb = RGBColor(r, g, b)
        
        # Add content based on slide type
        if html_data['slide_type'] == "title":
            # Add subtitle if available
            if html_data['text_elements']:
                subtitle = slide.placeholders[1]
                subtitle.text = html_data['text_elements'][0]['text']
        elif html_data['slide_type'] in ["agenda", "content", "summary"]:
            # Add content
            content_placeholder = slide.placeholders[1]
            tf = content_placeholder.text_frame
            tf.clear()
            
            # Add text elements
            for elem in html_data['text_elements']:
                if elem['tag'] in ['h1', 'h2', 'h3', 'p', 'li'] and elem['text']:
                    p = tf.add_paragraph()
                    p.text = elem['text']
                    
                    # Apply text styles
                    if 'color' in elem['style']:
                        color_hex = self.rgb_to_hex(elem['style']['color'])
                        r = int(color_hex[0:2], 16)
                        g = int(color_hex[2:4], 16)
                        b = int(color_hex[4:6], 16)
                        p.font.color.rgb = RGBColor(r, g, b)
                    
                    if 'font-size' in elem['style']:
                        # Convert CSS font size to Pt
                        font_size = elem['style']['font-size']
                        if font_size.endswith('px'):
                            size_px = float(font_size[:-2])
                            p.font.size = Pt(size_px * 0.75)  # Convert px to pt
                        elif font_size.endswith('pt'):
                            p.font.size = Pt(float(font_size[:-2]))
                    
                    if 'text-align' in elem['style']:
                        align = elem['style']['text-align']
                        if align == 'center':
                            p.alignment = PP_ALIGN.CENTER
                        elif align == 'right':
                            p.alignment = PP_ALIGN.RIGHT
                        elif align == 'left':
                            p.alignment = PP_ALIGN.LEFT
                    
                    # Set bullet level for list items
                    if elem['tag'] == 'li':
                        p.level = 1
        elif html_data['slide_type'] == "chart":
            # Add chart placeholder with style
            left = Inches(1)
            top = Inches(2)
            width = Inches(11.33)
            height = Inches(4.5)
            
            shape = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                left, top, width, height
            )
            
            # Set background color from HTML if available
            fill = shape.fill
            fill.solid()
            fill_color = RGBColor(240, 249, 255)  # Default light blue
            
            # Look for a chart container style in HTML
            # This is a simplified approach
            if html_data['html_content']:
                # Look for div with class containing "chart" or "placeholder"
                if 'class="chart' in html_data['html_content'] or 'class="placeholder' in html_data['html_content']:
                    # Try to extract background color
                    bg_match = re.search(r'background-color:\s*(#[0-9a-fA-F]+|rgb\([^)]+\))', html_data['html_content'])
                    if bg_match:
                        color_hex = self.rgb_to_hex(bg_match.group(1))
                        r = int(color_hex[0:2], 16)
                        g = int(color_hex[2:4], 16)
                        b = int(color_hex[4:6], 16)
                        fill_color = RGBColor(r, g, b)
            
            fill.fore_color.rgb = fill_color
            
            # Add text
            text_frame = shape.text_frame
            text_frame.text = "Chart Placeholder"
            text_frame.paragraphs[0].font.size = Pt(24)
            text_frame.paragraphs[0].font.color.rgb = RGBColor(59, 130, 246)
            text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        
        return slide
    
    def convert(self, output_file="output.pptx"):
        """Convert all HTML files to PPT with proper style parsing"""
        for html_file in self.html_files:
            print(f"Processing: {html_file.name}")
            html_data = self.parse_html(html_file)
            self.create_enhanced_slide(html_data)
        
        # Save presentation
        output_path = Path(output_file)
        self.prs.save(output_path)
        print(f"\nPresentation saved to: {output_path}")
        return output_path
    
    def parse_html_file(self, html_file):
        """Parse a single HTML file and return the parsed data"""
        return self.parse_html(html_file)
    
    def create_slide_from_html_data(self, html_data):
        """Create a slide from parsed HTML data"""
        return self.create_enhanced_slide(html_data)

def main():
    """Main entry point"""
    if len(sys.argv) < 2:
        print("Usage: python enhanced_convert.py <slides_directory> [output_file]")
        sys.exit(1)
    
    slides_dir = Path(sys.argv[1])
    output_file = sys.argv[2] if len(sys.argv) > 2 else "enhanced_output.pptx"
    
    # Check if slides directory exists
    if not slides_dir.exists():
        print(f"Error: Slides directory not found: {slides_dir}")
        sys.exit(1)
    
    # Install BeautifulSoup if not available
    try:
        from bs4 import BeautifulSoup
    except ImportError:
        print("Installing BeautifulSoup4...")
        import subprocess
        subprocess.run([sys.executable, "-m", "pip", "install", "beautifulsoup4"])
        from bs4 import BeautifulSoup
    
    # Create converter and convert
    converter = EnhancedHtmlToPptConverter(slides_dir)
    output_path = converter.convert(output_file)
    
    # Verify output
    if output_path.exists():
        print(f"✅ Successfully created {output_path}")
    else:
        print(f"❌ Failed to create {output_path}")
        sys.exit(1)

if __name__ == "__main__":
    main()
