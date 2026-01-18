#!/usr/bin/env python3
"""
Demo script to show how to properly use official html2pptx.js
"""

import os
import sys
import json
from pathlib import Path
import subprocess

def main():
    """Main entry point"""
    # Check if we have the necessary dependencies
    check_dependencies()
    
    # Create a simple HTML template to test
    create_test_html()
    
    # Show how to use the official html2pptx.js
    show_usage()
    
    print("\n✅ Demo completed successfully!")

def check_dependencies():
    """Check if necessary dependencies are installed"""
    print("Checking dependencies...")
    
    # Check if Node.js is installed
    try:
        result = subprocess.run(['node', '--version'], capture_output=True, text=True)
        if result.returncode == 0:
            print(f"✓ Node.js: {result.stdout.strip()}")
        else:
            print("✗ Node.js not found. Please install Node.js.")
    except FileNotFoundError:
        print("✗ Node.js not found. Please install Node.js.")
    
    # Check if npm is installed
    try:
        result = subprocess.run(['npm', '--version'], capture_output=True, text=True)
        if result.returncode == 0:
            print(f"✓ npm: {result.stdout.strip()}")
        else:
            print("✗ npm not found.")
    except FileNotFoundError:
        print("✗ npm not found.")
    
    # Check if pptxgenjs is installed globally
    try:
        result = subprocess.run(['npm', 'list', '-g', 'pptxgenjs'], capture_output=True, text=True)
        if 'pptxgenjs' in result.stdout:
            print("✓ pptxgenjs: Installed globally")
        else:
            print("✗ pptxgenjs not installed. Run: npm install -g pptxgenjs")
    except Exception as e:
        print(f"✗ Error checking pptxgenjs: {e}")

def create_test_html():
    """Create a simple HTML test file"""
    test_dir = Path("test_official_demo")
    test_dir.mkdir(exist_ok=True)
    
    html_content = """<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Test Slide</title>
    <style>
        body {
            width: 720pt;
            height: 405pt;
            background-color: #0F172A;
            background-image: linear-gradient(135deg, #0F172A 0%, #1E293B 50%, #334155 100%);
            color: white;
            font-family: Arial, sans-serif;
            display: flex;
            flex-direction: column;
            justify-content: center;
            align-items: center;
            margin: 0;
            padding: 0;
        }
        h1 {
            font-size: 48pt;
            color: #3B82F6;
            margin-bottom: 20pt;
            text-shadow: 0 0 10pt rgba(59, 130, 246, 0.5);
        }
        p {
            font-size: 24pt;
            color: #60A5FA;
            text-align: center;
            max-width: 80%;
        }
        .highlight {
            color: #10B981;
            font-weight: bold;
        }
    </style>
</head>
<body>
    <h1>Official html2pptx Demo</h1>
    <p>This is a <span class="highlight">test slide</span> showing how to use the official html2pptx.js script properly.</p>
</body>
</html>"""
    
    html_path = test_dir / "test-slide.html"
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html_content)
    
    print(f"✓ Created test HTML: {html_path}")

def show_usage():
    """Show how to use the official html2pptx.js"""
    print("\n📋 How to use official html2pptx.js:")
    print("================================")
    
    usage = """
1. Install required Node.js packages:
   npm install -g pptxgenjs playwright sharp

2. Create a conversion script (convert.js):
   const pptxgen = require('pptxgenjs');
   const html2pptx = require('./skills/skills/pptx/scripts/html2pptx.js');
   
   async function main() {
       const pptx = new pptxgen();
       pptx.layout = 'LAYOUT_16x9';
       
       // Convert HTML to slide
       const { slide } = await html2pptx('test-slide.html', pptx);
       
       // Save presentation
       await pptx.writeFile('output.pptx');
       console.log('Presentation created!');
   }
   
   main().catch(console.error);

3. Run the script:
   node convert.js

4. The generated PPTX will have the exact visual style of the HTML!
"""
    
    print(usage)
    
    # Create a simple conversion script
    convert_script = """
const pptxgen = require('pptxgenjs');
const html2pptx = require('./skills/skills/pptx/scripts/html2pptx.js');
const path = require('path');

async function main() {
    // Create presentation
    const pptx = new pptxgen();
    pptx.layout = 'LAYOUT_16x9';
    pptx.author = 'Official html2pptx Demo';
    pptx.title = 'Generated with Official html2pptx';
    
    // Process test HTML file
    const htmlFile = 'test_official_demo/test-slide.html';
    console.log(`Processing: ${htmlFile}`);
    
    try {
        // Convert HTML to slide
        const { slide, placeholders } = await html2pptx(htmlFile, pptx);
        
        console.log(`Found ${placeholders.length} placeholders`);
        
        // Save presentation
        await pptx.writeFile('test_official_demo/output.pptx');
        console.log('\n✅ Presentation saved to: test_official_demo/output.pptx');
    } catch (error) {
        console.error(`Error converting HTML:`, error);
    }
}

main().catch(console.error);
"""
    
    with open("test_official_demo/convert.js", "w", encoding="utf-8") as f:
        f.write(convert_script)
    
    print(f"✓ Created conversion script: test_official_demo/convert.js")
    print("\n📌 Key Points:")
    print("================")
    print("1. Official html2pptx.js uses Playwright to render HTML")
    print("2. It captures exact visual style including backgrounds, colors, and layout")
    print("3. It handles CSS gradients, shadows, and complex styles")
    print("4. It's Node.js based, so you need Node.js environment")
    print("5. The HTML must have exact dimensions (720pt × 405pt for 16:9)")

if __name__ == "__main__":
    main()
