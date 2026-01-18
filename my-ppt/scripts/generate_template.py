#!/usr/bin/env python3
"""
Template generator for aesthetic PPT presentations
"""

import os
import sys
import json
import re
from pathlib import Path

def main():
    """Main entry point"""
    args = sys.argv[1:]
    
    if not args:
        print("Usage:")
        print("  python generate_template.py list-templates")
        print("  python generate_template.py use-template <template-name> [output-dir]")
        print("  python generate_template.py generate <style> <type> <output-dir>")
        sys.exit(0)
    
    command = args[0]
    
    # Load presets
    script_dir = Path(__file__).parent
    style_presets_path = script_dir / "style_presets.json"
    type_presets_path = script_dir / "type_presets.json"
    
    with open(style_presets_path, "r", encoding="utf-8") as f:
        style_presets = json.load(f)
    
    with open(type_presets_path, "r", encoding="utf-8") as f:
        type_presets = json.load(f)
    
    # Available templates
    template_types = {
        "tech": ["title", "content", "chart", "agenda", "summary"],
        "simple": ["title", "content", "chart", "agenda", "summary"],
        "elegant": ["title", "content", "chart", "agenda", "summary"]
    }
    
    if command == "list-templates":
        list_templates(template_types)
    elif command == "use-template":
        if len(args) < 2:
            print("Error: Missing template name")
            sys.exit(1)
        template_name = args[1]
        output_dir = args[2] if len(args) > 2 else "."
        use_template(template_name, output_dir, template_types, style_presets, script_dir)
    elif command == "generate":
        if len(args) < 3:
            print("Error: Missing style or type")
            sys.exit(1)
        style = args[1]
        type_ = args[2]
        output_dir = args[3] if len(args) > 3 else "."
        generate_templates(style, type_, output_dir, style_presets, type_presets, template_types, script_dir)
    else:
        print(f"Unknown command: {command}")
        sys.exit(1)

def list_templates(template_types):
    """List all available templates"""
    print("Available templates:")
    for style, templates in template_types.items():
        for template in templates:
            print(f"  - {style}-{template}")

def use_template(template_name, output_dir, template_types, style_presets, script_dir):
    """Use a specific template"""
    parts = template_name.split("-")
    if len(parts) != 2:
        print("Invalid template name format. Use: <style>-<template>")
        sys.exit(1)
    
    style, template = parts
    
    if style not in template_types or template not in template_types[style]:
        print(f"Template not found: {template_name}")
        sys.exit(1)
    
    generate_single_template(style, template, output_dir, style_presets, script_dir)
    print(f"Template {template_name} copied to {output_dir}")

def generate_templates(style, type_, output_dir, style_presets, type_presets, template_types, script_dir):
    """Generate templates based on style and type"""
    if style not in style_presets:
        print(f"Invalid style: {style}")
        sys.exit(1)
    
    if type_ not in type_presets:
        print(f"Invalid type: {type_}")
        sys.exit(1)
    
    # Create output directory if it doesn't exist
    Path(output_dir).mkdir(parents=True, exist_ok=True)
    
    # Generate gradient background if needed (simplified)
    if style_presets[style]["background"]["type"] == "gradient":
        generate_gradient_background(style, output_dir)
    
    # Generate slides based on type
    slides = type_presets[type_]["slides"]
    for i, slide in enumerate(slides):
        generate_single_template(style, slide["template"], output_dir, style_presets, script_dir, i + 1, slide["title"])
    
    print(f"Generated {len(slides)} templates for {style}-{type_} in {output_dir}")

def generate_single_template(style, template, output_dir, style_presets, script_dir, index=1, title=""):
    """Generate a single template"""
    template_path = script_dir.parent / "assets" / "templates" / style / f"{template}.html"
    
    if not template_path.exists():
        print(f"Template file not found: {template_path}")
        sys.exit(1)
    
    with open(template_path, "r", encoding="utf-8") as f:
        template_content = f.read()
    
    style_config = style_presets[style]
    
    # Replace placeholders in template
    content = template_content
    content = content.replace("{{style}}", style)
    content = content.replace("{{primaryColor}}", style_config["colors"]["primary"])
    content = content.replace("{{secondaryColor}}", style_config["colors"]["secondary"])
    content = content.replace("{{accentColor}}", style_config["colors"]["accent"])
    content = content.replace("{{backgroundColor}}", style_config["background"]["color"])
    content = content.replace("{{textColor}}", style_config["colors"]["text"])
    content = content.replace("{{highlightColor}}", style_config["colors"]["highlight"])
    content = content.replace("{{title}}", title or "Slide Title")
    
    # Create output file
    output_path = Path(output_dir) / f"{index}-{template}.html"
    with open(output_path, "w", encoding="utf-8") as f:
        f.write(content)

def generate_gradient_background(style, output_dir):
    """Generate gradient background (simplified without Sharp dependency)"""
    print(f"Note: Gradient background generation skipped. HTML templates use CSS gradients.")

if __name__ == "__main__":
    main()
