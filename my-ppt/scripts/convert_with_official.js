const pptxgen = require('pptxgenjs');
// 使用本地的官方html2pptx.js文件
const html2pptx = require('./html2pptx.js');
const fs = require('fs');
const path = require('path');

/**
 * Convert multiple HTML slides to PPTX using official html2pptx.js
 * @param {string} slidesDir - Directory containing HTML slides
 * @param {string} outputFile - Output PPTX file path
 * @param {string} layout - Presentation layout (default: LAYOUT_16x9)
 */
async function convertHtmlSlidesToPptx(slidesDir, outputFile = 'output.pptx', layout = 'LAYOUT_16x9') {
    try {
        console.log('🚀 Starting HTML to PPTX conversion...');
        console.log('📁 Slides directory:', slidesDir);
        console.log('💾 Output file:', outputFile);
        console.log('📐 Layout:', layout);
        
        // Create presentation
        const pptx = new pptxgen();
        pptx.layout = layout;
        
        // Get all HTML files in the directory, sorted by filename
        const htmlFiles = fs.readdirSync(slidesDir)
            .filter(file => file.endsWith('.html'))
            .sort((a, b) => {
                // Sort numerically by slide number
                const numA = parseInt(a.match(/^(\d+)-/)?.[1] || '0');
                const numB = parseInt(b.match(/^(\d+)-/)?.[1] || '0');
                return numA - numB;
            });
        
        if (htmlFiles.length === 0) {
            console.error('❌ No HTML files found in the specified directory');
            process.exit(1);
        }
        
        console.log(`\n📊 Found ${htmlFiles.length} HTML files:`);
        htmlFiles.forEach(file => console.log(`   - ${file}`));
        
        // Convert each HTML file to a slide
        for (const htmlFile of htmlFiles) {
            const htmlPath = path.join(slidesDir, htmlFile);
            console.log(`\n🔄 Converting: ${htmlFile}...`);
            
            try {
                // Convert HTML to slide using official html2pptx.js
                const { slide, placeholders } = await html2pptx(htmlPath, pptx);
                console.log(`   ✅ Success! Added slide with ${placeholders.length} placeholders`);
            } catch (error) {
                console.error(`   ❌ Error converting ${htmlFile}:`, error.message);
                continue;
            }
        }
        
        // Save the presentation
        console.log(`\n💾 Saving presentation to ${outputFile}...`);
        await pptx.writeFile(outputFile);
        console.log('🎉 Conversion completed successfully!');
        console.log(`📄 Generated PPTX: ${outputFile}`);
        
    } catch (error) {
        console.error('❌ Conversion failed:', error);
        process.exit(1);
    }
}

// Usage: node convert_with_official.js [slidesDir] [outputFile] [layout]
const slidesDir = process.argv[2] || './slides';
const outputFile = process.argv[3] || 'output.pptx';
const layout = process.argv[4] || 'LAYOUT_16x9';

convertHtmlSlidesToPptx(slidesDir, outputFile, layout);
