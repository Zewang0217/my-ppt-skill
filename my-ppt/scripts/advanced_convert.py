#!/usr/bin/env python3
"""
Advanced HTML to PPT converter using Playwright for rendering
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
from playwright.sync_api import sync_playwright

class AdvancedHtmlToPptConverter:
    """Advanced HTML to PPT converter using Playwright"""
    
    def __init__(self, slides_dir):
        """Initialize converter"""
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
    
    def render_html(self, html_file):
        """Render HTML using Playwright and extract visual elements"""
        with sync_playwright() as p:
            # Launch browser
            browser = p.chromium.launch(headless=True)
            page = browser.new_page()
            
            # Set viewport to match slide dimensions (16:9)
            page.set_viewport_size({"width": 1920, "height": 1080})
            
            # Load HTML file
            file_url = f"file://{html_file.absolute()}"
            page.goto(file_url)
            
            # Wait for page to load completely
            page.wait_for_load_state("networkidle")
            
            # Extract body background style
            body_style = page.evaluate("""
                () => {
                    const body = document.body;
                    const style = window.getComputedStyle(body);
                    return {
                        backgroundColor: style.backgroundColor,
                        backgroundImage: style.backgroundImage,
                        backgroundSize: style.backgroundSize,
                        backgroundPosition: style.backgroundPosition,
                        backgroundRepeat: style.backgroundRepeat
                    };
                }
            """)
            
            # Extract all text elements with their positions and styles
            text_elements = page.evaluate("""
                () => {
                    const elements = [];
                    const tags = ['h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'p', 'li', 'span'];
                    
                    tags.forEach(tagName => {
                        document.querySelectorAll(tagName).forEach(element => {
                            const rect = element.getBoundingClientRect();
                            const style = window.getComputedStyle(element);
                            
                            // Only add visible elements with text content
                            if (element.textContent.trim() && rect.width > 0 && rect.height > 0) {
                                elements.push({
                                    tag: tagName,
                                    text: element.textContent.trim(),
                                    position: {
                                        left: rect.left,
                                        top: rect.top,
                                        width: rect.width,
                                        height: rect.height
                                    },
                                    style: {
                                        color: style.color,
                                        fontSize: style.fontSize,
                                        fontWeight: style.fontWeight,
                                        fontFamily: style.fontFamily,
                                        textAlign: style.textAlign,
                                        textTransform: style.textTransform,
                                        textDecoration: style.textDecoration,
                                        backgroundColor: style.backgroundColor,
                                        padding: style.padding,
                                        margin: style.margin,
                                        border: style.border,
                                        borderRadius: style.borderRadius,
                                        boxShadow: style.boxShadow,
                                        opacity: style.opacity,
                                        transform: style.transform
                                    },
                                    classList: Array.from(element.classList)
                                });
                            }
                        });
                    });
                    
                    return elements;
                }
            """)
            
            # Extract placeholder elements
            placeholders = page.evaluate("""
                () => {
                    const placeholders = [];
                    document.querySelectorAll('.placeholder').forEach((element, index) => {
                        const rect = element.getBoundingClientRect();
                        placeholders.push({
                            id: `placeholder-${index}`,
                            left: rect.left,
                            top: rect.top,
                            width: rect.width,
                            height: rect.height,
                            type: element.dataset.type || 'content'
                        });
                    });
                    return placeholders;
                }
            """)
            
            # Extract page title
            title = page.title()
            
            # Close browser
            browser.close()
            
            return {
                'title': title,
                'body_style': body_style,
                'text_elements': text_elements,
                'placeholders': placeholders
            }
    
    def rgb_to_hex(self, rgb_value):
        """Convert RGB color to hex"""
        # Handle rgb(r, g, b) format
        rgb_match = re.match(r'rgb\((\d+),\s*(\d+),\s*(\d+)\)', rgb_value)
        if rgb_match:
            r, g, b = map(int, rgb_match.groups())
            return f"{r:02x}{g:02x}{b:02x}"
        
        # Handle rgba(r, g, b, a) format
        rgba_match = re.match(r'rgba\((\d+),\s*(\d+),\s*(\d+),\s*[0-9.]+\)', rgb_value)
        if rgba_match:
            r, g, b = map(int, rgba_match.groups())
            return f"{r:02x}{g:02x}{b:02x}"
        
        # Handle hex format with #
        hex_match = re.match(r'#([0-9a-fA-F]{6})', rgb_value)
        if hex_match:
            return hex_match.group(1).lower()
        
        # Handle hex format without #
        hex_match = re.match(r'([0-9a-fA-F]{6})', rgb_value)
        if hex_match:
            return hex_match.group(1).lower()
        
        # Return default color if not recognized
        return "ffffff"
    
    def px_to_inches(self, px):
        """Convert pixels to inches (assuming 96 DPI)"""
        return px / 96
    
    def apply_background(self, slide, body_style):
        """Apply background style to slide"""
        if body_style['backgroundColor'] and body_style['backgroundColor'] != 'rgba(0, 0, 0, 0)':
            color_hex = self.rgb_to_hex(body_style['backgroundColor'])
            r = int(color_hex[0:2], 16)
            g = int(color_hex[2:4], 16)
            b = int(color_hex[4:6], 16)
            
            background = slide.background
            fill = background.fill
            fill.solid()
            fill.fore_color.rgb = RGBColor(r, g, b)
    
    def create_slide_from_rendered_data(self, slide_data, html_file):
        """Create slide from rendered HTML data"""
        # Create blank slide
        slide_layout = self.prs.slide_layouts[6]  # Blank layout
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Apply background
        self.apply_background(slide, slide_data['body_style'])
        
        # Add all text elements
        for elem in slide_data['text_elements']:
            # Convert pixel positions to inches
            left = self.px_to_inches(elem['position']['left'])
            top = self.px_to_inches(elem['position']['top'])
            width = self.px_to_inches(elem['position']['width'])
            height = self.px_to_inches(elem['position']['height'])
            
            # Skip elements that are too small
            if width < 0.1 or height < 0.1:
                continue
            
            # Create text box
            textbox = slide.shapes.add_textbox(
                Inches(left),
                Inches(top),
                Inches(width),
                Inches(height)
            )
            
            # Add text
            text_frame = textbox.text_frame
            text_frame.text = elem['text']
            
            # Apply text style
            if elem['text']:
                p = text_frame.paragraphs[0]
                font = p.font
                
                # Apply color
                if elem['style']['color']:
                    color_hex = self.rgb_to_hex(elem['style']['color'])
                    r = int(color_hex[0:2], 16)
                    g = int(color_hex[2:4], 16)
                    b = int(color_hex[4:6], 16)
                    font.color.rgb = RGBColor(r, g, b)
                
                # Apply font size
                if elem['style']['fontSize']:
                    fontSize_match = re.match(r'(\d+)px', elem['style']['fontSize'])
                    if fontSize_match:
                        font_size_px = int(fontSize_match.group(1))
                        font.size = Pt(font_size_px * 0.75)  # Convert px to pt
                
                # Apply font weight
                if elem['style']['fontWeight']:
                    font.bold = elem['style']['fontWeight'] in ['bold', '700', '800', '900']
                
                # Apply text alignment
                if elem['style']['textAlign']:
                    align = elem['style']['textAlign']
                    if align == 'center':
                        p.alignment = PP_ALIGN.CENTER
                    elif align == 'right':
                        p.alignment = PP_ALIGN.RIGHT
                    elif align == 'left':
                        p.alignment = PP_ALIGN.LEFT
                    elif align == 'justify':
                        p.alignment = PP_ALIGN.JUSTIFY
        
        # Add placeholders
        for placeholder in slide_data['placeholders']:
            left = self.px_to_inches(placeholder['left'])
            top = self.px_to_inches(placeholder['top'])
            width = self.px_to_inches(placeholder['width'])
            height = self.px_to_inches(placeholder['height'])
            
            # Create placeholder shape
            shape = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                Inches(left),
                Inches(top),
                Inches(width),
                Inches(height)
            )
            
            # Set placeholder style
            fill = shape.fill
            fill.solid()
            fill.fore_color.rgb = RGBColor(240, 249, 255)  # Light blue background
            
            # Add placeholder text
            text_frame = shape.text_frame
            text_frame.text = f"{placeholder['type'].capitalize()} Placeholder"
            text_frame.paragraphs[0].font.size = Pt(18)
            text_frame.paragraphs[0].font.color.rgb = RGBColor(59, 130, 246)
            text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    def convert(self, output_file="output.pptx"):
        """Convert all HTML files to PPT"""
        for html_file in self.html_files:
            print(f"Processing: {html_file.name}")
            
            try:
                # Render HTML and extract data
                slide_data = self.render_html(html_file)
                
                # Create slide from rendered data
                self.create_slide_from_rendered_data(slide_data, html_file)
                
            except Exception as e:
                print(f"Error processing {html_file.name}: {e}")
                import traceback
                traceback.print_exc()
        
        # Save presentation
        output_path = Path(output_file)
        self.prs.save(output_path)
        print(f"\nPresentation saved to: {output_path}")
        return output_path

def main():
    """Main entry point"""
    if len(sys.argv) < 2:
        print("Usage: python advanced_convert.py <slides_directory> [output_file]")
        sys.exit(1)
    
    slides_dir = Path(sys.argv[1])
    output_file = sys.argv[2] if len(sys.argv) > 2 else "advanced_output.pptx"
    
    # Check if slides directory exists
    if not slides_dir.exists():
        print(f"Error: Slides directory not found: {slides_dir}")
        sys.exit(1)
    
    # Create converter and convert
    converter = AdvancedHtmlToPptConverter(slides_dir)
    output_path = converter.convert(output_file)
    
    # Verify output
    if output_path.exists():
        print(f"✅ Successfully created {output_path}")
    else:
        print(f"❌ Failed to create {output_path}")
        sys.exit(1)

if __name__ == "__main__":
    main()
