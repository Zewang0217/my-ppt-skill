#!/usr/bin/env python3
"""
Script to convert HTML templates to PPT using python-pptx
"""

import os
import sys
import re
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

class HtmlToPptConverter:
    """Convert HTML templates to PowerPoint presentations"""
    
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
    
    def extract_title_from_html(self, html_file):
        """Extract title from HTML file"""
        try:
            with open(html_file, 'r', encoding='utf-8') as f:
                content = f.read()
                # Simple regex to extract title tag content
                title_match = re.search(r'<title>(.*?)</title>', content)
                if title_match:
                    return title_match.group(1)
                # Extract h1 content as fallback
                h1_match = re.search(r'<h1[^>]*>(.*?)</h1>', content, re.DOTALL)
                if h1_match:
                    return re.sub(r'<[^>]+>', '', h1_match.group(1)).strip()
                return "Slide"
        except Exception as e:
            print(f"Error extracting title from {html_file}: {e}")
            return "Slide"
    
    def create_title_slide(self, slide_title):
        """Create a title slide"""
        slide_layout = self.prs.slide_layouts[0]  # Title and Content layout
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Add title
        title = slide.shapes.title
        title.text = slide_title
        title.text_frame.paragraphs[0].font.size = Pt(44)
        title.text_frame.paragraphs[0].font.color.rgb = RGBColor(59, 130, 246)  # Primary color
        
        # Add subtitle
        subtitle = slide.placeholders[1]
        subtitle.text = "Created with My PPT Skill"
        subtitle.text_frame.paragraphs[0].font.size = Pt(24)
        subtitle.text_frame.paragraphs[0].font.color.rgb = RGBColor(99, 116, 139)  # Secondary color
    
    def create_agenda_slide(self, slide_title):
        """Create an agenda slide"""
        slide_layout = self.prs.slide_layouts[1]  # Title and Content layout
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Add title
        title = slide.shapes.title
        title.text = slide_title
        title.text_frame.paragraphs[0].font.size = Pt(32)
        title.text_frame.paragraphs[0].font.color.rgb = RGBColor(59, 130, 246)
        
        # Add agenda items
        content = slide.placeholders[1]
        tf = content.text_frame
        tf.clear()
        
        agenda_items = [
            "Introduction",
            "Objectives",
            "Key Findings",
            "Analysis",
            "Recommendations",
            "Conclusion"
        ]
        
        for i, item in enumerate(agenda_items):
            p = tf.add_paragraph()
            p.text = f"{i+1}. {item}"
            p.font.size = Pt(18)
            p.font.color.rgb = RGBColor(30, 41, 59)
            p.level = 0
    
    def create_content_slide(self, slide_title):
        """Create a content slide"""
        slide_layout = self.prs.slide_layouts[1]  # Title and Content layout
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Add title
        title = slide.shapes.title
        title.text = slide_title
        title.text_frame.paragraphs[0].font.size = Pt(32)
        title.text_frame.paragraphs[0].font.color.rgb = RGBColor(59, 130, 246)
        
        # Add content
        content = slide.placeholders[1]
        tf = content.text_frame
        tf.clear()
        
        # Add sample content
        p = tf.add_paragraph()
        p.text = "This slide contains key information about the topic."
        p.font.size = Pt(18)
        p.font.color.rgb = RGBColor(30, 41, 59)
        
        # Add bullet points
        bullet_points = [
            "Key point 1 with important details",
            "Key point 2 with supporting information",
            "Key point 3 with additional context",
            "Key point 4 with actionable insights"
        ]
        
        for point in bullet_points:
            p = tf.add_paragraph()
            p.text = point
            p.font.size = Pt(16)
            p.font.color.rgb = RGBColor(30, 41, 59)
            p.level = 1
    
    def create_chart_slide(self, slide_title):
        """Create a chart slide"""
        slide_layout = self.prs.slide_layouts[5]  # Title Only layout
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Add title
        title = slide.shapes.title
        title.text = slide_title
        title.text_frame.paragraphs[0].font.size = Pt(32)
        title.text_frame.paragraphs[0].font.color.rgb = RGBColor(59, 130, 246)
        
        # Add chart placeholder
        left = Inches(1)
        top = Inches(2)
        width = Inches(11.33)
        height = Inches(4.5)
        
        # Create a rectangle as chart placeholder
        shape = slide.shapes.add_shape(
            1,  # Rectangle shape type
            left, top, width, height
        )
        
        # Set placeholder style
        fill = shape.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(240, 249, 255)  # Light blue background
        
        # Add text to placeholder
        text_frame = shape.text_frame
        text_frame.text = "Chart Placeholder"
        text_frame.paragraphs[0].font.size = Pt(24)
        text_frame.paragraphs[0].font.color.rgb = RGBColor(59, 130, 246)
        text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    def create_summary_slide(self, slide_title):
        """Create a summary slide"""
        slide_layout = self.prs.slide_layouts[1]  # Title and Content layout
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Add title
        title = slide.shapes.title
        title.text = slide_title
        title.text_frame.paragraphs[0].font.size = Pt(32)
        title.text_frame.paragraphs[0].font.color.rgb = RGBColor(59, 130, 246)
        
        # Add summary points
        content = slide.placeholders[1]
        tf = content.text_frame
        tf.clear()
        
        summary_points = [
            "Key findings and insights",
            "Results and outcomes achieved",
            "Conclusions drawn from analysis",
            "Recommendations for future actions",
            "Next steps and action items"
        ]
        
        for point in summary_points:
            p = tf.add_paragraph()
            p.text = point
            p.font.size = Pt(18)
            p.font.color.rgb = RGBColor(30, 41, 59)
            p.level = 0
    
    def create_slide(self, html_file):
        """Create a slide based on HTML file"""
        # Get slide type from filename (e.g., 1-title.html -> title)
        slide_type = html_file.stem.split("-")[1]
        slide_title = self.extract_title_from_html(html_file)
        
        print(f"Processing: {html_file.name} -> {slide_type} -> {slide_title}")
        
        # Create slide based on type
        if slide_type == "title":
            self.create_title_slide(slide_title)
        elif slide_type == "agenda":
            self.create_agenda_slide(slide_title)
        elif slide_type == "content":
            self.create_content_slide(slide_title)
        elif slide_type == "chart":
            self.create_chart_slide(slide_title)
        elif slide_type == "summary":
            self.create_summary_slide(slide_title)
        else:
            self.create_content_slide(slide_title)  # Default to content slide
    
    def convert(self, output_file="output.pptx"):
        """Convert all HTML files to PPT"""
        for html_file in self.html_files:
            self.create_slide(html_file)
        
        # Save presentation
        output_path = Path(output_file)
        self.prs.save(output_path)
        print(f"\nPresentation saved to: {output_path}")
        return output_path

def main():
    """Main entry point"""
    if len(sys.argv) < 2:
        print("Usage: python convert_html_to_ppt.py <slides_directory> [output_file]")
        sys.exit(1)
    
    slides_dir = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else "output.pptx"
    
    converter = HtmlToPptConverter(slides_dir)
    output_path = converter.convert(output_file)
    
    # Verify file was created
    if output_path.exists():
        print(f"✅ Successfully created {output_path}")
    else:
        print(f"❌ Failed to create {output_path}")
        sys.exit(1)

if __name__ == "__main__":
    main()
