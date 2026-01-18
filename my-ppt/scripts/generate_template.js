// Template generator for aesthetic PPT presentations

const fs = require('fs');
const path = require('path');

// Load presets
const stylePresets = require('./style_presets.json');
const typePresets = require('./type_presets.json');

// Available templates
const templateTypes = {
  tech: ['title', 'content', 'chart', 'agenda', 'summary'],
  simple: ['title', 'content', 'chart', 'agenda', 'summary'],
  elegant: ['title', 'content', 'chart', 'agenda', 'summary']
};

// Command line interface
const args = process.argv.slice(2);

if (args.length === 0) {
  console.log('Usage:');
  console.log('  node generate_template.js list-templates');
  console.log('  node generate_template.js use-template <template-name> [output-dir]');
  console.log('  node generate_template.js generate <style> <type> <output-dir>');
  process.exit(0);
}

const command = args[0];

switch (command) {
  case 'list-templates':
    listTemplates();
    break;
  case 'use-template':
    useTemplate(args[1], args[2] || '.');
    break;
  case 'generate':
    generateTemplates(args[1], args[2], args[3] || '.');
    break;
  default:
    console.error('Unknown command:', command);
    process.exit(1);
}

// List all available templates
function listTemplates() {
  console.log('Available templates:');
  for (const [style, templates] of Object.entries(templateTypes)) {
    for (const template of templates) {
      console.log(`  - ${style}-${template}`);
    }
  }
}

// Use a specific template
function useTemplate(templateName, outputDir) {
  const [style, template] = templateName.split('-');
  if (!style || !template) {
    console.error('Invalid template name format. Use: <style>-<template>');
    process.exit(1);
  }

  if (!templateTypes[style] || !templateTypes[style].includes(template)) {
    console.error('Template not found:', templateName);
    process.exit(1);
  }

  generateSingleTemplate(style, template, outputDir);
  console.log(`Template ${templateName} copied to ${outputDir}`);
}

// Generate templates based on style and type
function generateTemplates(style, type, outputDir) {
  if (!stylePresets[style]) {
    console.error('Invalid style:', style);
    process.exit(1);
  }

  if (!typePresets[type]) {
    console.error('Invalid type:', type);
    process.exit(1);
  }

  // Create output directory if it doesn't exist
  if (!fs.existsSync(outputDir)) {
    fs.mkdirSync(outputDir, { recursive: true });
  }

  // Generate gradient background if needed
  if (stylePresets[style].background.type === 'gradient') {
    generateGradientBackground(style, outputDir);
  }

  // Generate slides based on type
  const slides = typePresets[type].slides;
  for (let i = 0; i < slides.length; i++) {
    const slide = slides[i];
    generateSingleTemplate(style, slide.template, outputDir, i + 1, slide.title);
  }

  console.log(`Generated ${slides.length} templates for ${style}-${type} in ${outputDir}`);
}

// Generate a single template
function generateSingleTemplate(style, template, outputDir, index = 1, title = '') {
  const templatePath = path.join(__dirname, '..', 'assets', 'templates', style, `${template}.html`);
  if (!fs.existsSync(templatePath)) {
    console.error('Template file not found:', templatePath);
    process.exit(1);
  }

  const templateContent = fs.readFileSync(templatePath, 'utf8');
  const styleConfig = stylePresets[style];

  // Replace placeholders in template
  let content = templateContent.replace(/{{style}}/g, style);
  content = content.replace(/{{primaryColor}}/g, styleConfig.colors.primary);
  content = content.replace(/{{secondaryColor}}/g, styleConfig.colors.secondary);
  content = content.replace(/{{accentColor}}/g, styleConfig.colors.accent);
  content = content.replace(/{{backgroundColor}}/g, styleConfig.background.color);
  content = content.replace(/{{textColor}}/g, styleConfig.colors.text);
  content = content.replace(/{{highlightColor}}/g, styleConfig.colors.highlight);
  content = content.replace(/{{title}}/g, title || 'Slide Title');

  // Create output file
  const outputPath = path.join(outputDir, `${index}-${template}.html`);
  fs.writeFileSync(outputPath, content, 'utf8');
}

// Generate gradient background (simplified without Sharp dependency)
function generateGradientBackground(style, outputDir) {
    console.log(`Note: Gradient background generation skipped. HTML templates use CSS gradients.`);
}