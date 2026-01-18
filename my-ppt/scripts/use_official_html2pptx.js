#!/usr/bin/env node
// Simple wrapper to use official html2pptx.js script

const fs = require('fs');
const path = require('path');
const { exec } = require('child_process');

// Get command line arguments
const args = process.argv.slice(2);

if (args.length < 2) {
    console.error('Usage: node use_official_html2pptx.js <slides_directory> <output.pptx>');
    process.exit(1);
}

const slidesDir = args[0];
const outputPptx = args[1];

// Get all HTML files sorted by name
const htmlFiles = fs.readdirSync(slidesDir)
    .filter(file => file.endsWith('.html'))
    .sort()
    .map(file => path.join(slidesDir, file));

if (htmlFiles.length === 0) {
    console.error(`Error: No HTML files found in ${slidesDir}`);
    process.exit(1);
}

console.log(`Found ${htmlFiles.length} HTML files`);

// Create a temporary conversion script
const tempScriptPath = path.join(__dirname, 'temp_convert.js');

// Create the conversion script content
const scriptContent = `
const pptxgen = require('pptxgenjs');
const html2pptx = require('../../skills/skills/pptx/scripts/html2pptx.js');
const path = require('path');

async function main() {
    // Create presentation
    const pptx = new pptxgen();
    pptx.layout = 'LAYOUT_16x9';
    pptx.author = 'My PPT Skill';
    pptx.title = 'Generated Presentation';

    // Process each HTML file
    const htmlFiles = ${JSON.stringify(htmlFiles)};
    for (const htmlFile of htmlFiles) {
        console.log(`Processing: ${path.basename(htmlFile)}`);
        
        try {
            // Convert HTML to slide
            const { slide, placeholders } = await html2pptx(htmlFile, pptx);
            
            // If there are placeholders, add sample content
            if (placeholders.length > 0) {
                console.log(`  Found ${placeholders.length} placeholders`);
                // You can add charts, images, or other content to placeholders here
            }
            
        } catch (error) {
            console.error(`Error converting ${htmlFile}:`, error);
        }
    }

    // Save presentation
    await pptx.writeFile('${outputPptx}');
    console.log(`\nPresentation saved to: ${outputPptx}`);
}

main().catch(console.error);
`;

// Write the temporary script
fs.writeFileSync(tempScriptPath, scriptContent);

console.log('Created temporary conversion script');

// Run the conversion script
const cmd = `node ${tempScriptPath}`;
console.log(`Running: ${cmd}`);

exec(cmd, (error, stdout, stderr) => {
    // Clean up temporary script
    fs.unlinkSync(tempScriptPath);
    
    if (error) {
        console.error(`Error: ${error.message}`);
        console.error(`stderr: ${stderr}`);
        process.exit(1);
    }
    
    console.log(stdout);
    console.log('Conversion completed successfully!');
});
