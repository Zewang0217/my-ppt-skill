# My PPT Skill

## Overview

My PPT Skill is a powerful tool for creating aesthetically pleasing PowerPoint presentations with multiple preset styles and presentation types. It generates HTML templates based on your chosen style and type, then converts them to professional PowerPoint presentations using the official html2pptx library.

## Features

- **Multiple Aesthetic Styles**: Choose from tech, simple, and elegant design styles
- **Various Presentation Types**: Support for report, record, and presentation types
- **Professional HTML Templates**: Generates well-structured HTML templates with consistent design
- **Official html2pptx Integration**: Uses the official html2pptx library for accurate HTML-to-PPTX conversion
- **Preserved Visual Styles**: Maintains colors, layouts, and typography from HTML to PPTX
- **Easy Customization**: Simple to modify templates and styles

## Available Styles

### Tech Style (科技风)
Modern, futuristic design with deep backgrounds and neon accents. Best for technology presentations, startup pitches, and innovation showcases.

### Simple Style (简单风)
Minimalist, clean design with white backgrounds and clear typography. Best for business presentations, academic slides, and documentation.

### Elegant Style (优雅风)
Sophisticated design with soft tones and refined details. Best for luxury brand presentations, artistic showcases, and lifestyle content.

## Available Presentation Types

### Report Type (汇报PPT)
Structured presentation with title, agenda, content, chart, and summary slides. Ideal for business reports and project updates.

### Record Type (记录PPT)
Comprehensive format for detailed meeting minutes and workshop documentation.

### Presentation Type (演示PPT)
Engaging format optimized for live presentations and pitches decks.

## Installation

1. Ensure you have Node.js installed
2. Install required dependencies:
   ```bash
   npm install -g pptxgenjs playwright sharp
   ```
3. Clone this repository or download the skill

## Usage

### Step 1: Generate HTML Templates

Generate HTML templates based on your chosen style and type:

```bash
python scripts/generate_template.py generate <style> <type> <output-dir>
```

Example:
```bash
python scripts/generate_template.py generate tech report ./slides
```

### Step 2: Edit Templates (Optional)

Edit the generated HTML files in your preferred editor to customize content:

```bash
# Edit the HTML files in the output directory
```

### Step 3: Convert to PowerPoint

Convert the HTML templates to PowerPoint using the official html2pptx integration:

```bash
node scripts/convert_with_official.js <slides-dir> [output-file]
```

Example:
```bash
node scripts/convert_with_official.js ./slides output.pptx
```

## Technical Details

### Template Generation

The skill uses Python to generate HTML templates based on style and type presets. These presets define:
- Color palettes
- Fonts
- Layout structures
- Design elements

### HTML-to-PPTX Conversion

The skill integrates with the **official html2pptx library** for accurate conversion. This library:
- Uses Playwright to render HTML
- Extracts precise positioning and styling
- Converts HTML elements to PowerPoint shapes
- Maintains visual consistency between HTML and PPTX

### File Structure

```
my-ppt/
├── assets/              # Template assets
│   └── templates/       # HTML template files
├── scripts/             # Utility scripts
│   ├── generate_template.py   # Generates HTML templates
│   ├── html2pptx.js           # Official html2pptx library (local copy)
│   ├── convert_with_official.js  # Conversion script
│   ├── style_presets.json     # Style configurations
│   └── type_presets.json      # Presentation type configurations
└── README.md            # This file
```

## Examples

### Generate a Tech-Style Report Presentation

```bash
# Generate HTML templates
python scripts/generate_template.py generate tech report ./workspace/slides

# Convert to PowerPoint
node scripts/convert_with_official.js ./workspace/slides ./workspace/tech-report.pptx
```

### Generate a Simple-Style Presentation

```bash
# Generate HTML templates
python scripts/generate_template.py generate simple presentation ./workspace/simple-slides

# Convert to PowerPoint
node scripts/convert_with_official.js ./workspace/simple-slides ./workspace/simple-presentation.pptx
```

## Customization

### Modifying Styles

Edit `scripts/style_presets.json` to adjust:
- Color palettes
- Typography
- Design elements

### Modifying Presentation Types

Edit `scripts/type_presets.json` to change:
- Slide structures
- Content organization
- Layout preferences

## Limitations

- CSS gradients and background images may not be fully supported
- All text must be wrapped in `<p>`, `<h1>`-`<h6>`, `<ul>`, or `<ol>` tags
- Content should not overflow the body
- A 0.5-inch bottom margin must be maintained

## License

This project is licensed under the MIT License.

## Acknowledgments

- Uses the official html2pptx library for HTML-to-PPTX conversion
- Built with Node.js, Python, and modern web technologies
