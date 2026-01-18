const pptxgen = require('pptxgenjs');
const path = require('path');

// 创建一个简单的HTML测试文件
const testHtml = `
<!DOCTYPE html>
<html>
<head>
<style>
body {
  width: 720pt; height: 405pt; margin: 0; padding: 0;
  background: #0F172A; font-family: Arial, sans-serif;
  color: white;
  display: flex;
  justify-content: center;
  align-items: center;
}

h1 {
  font-size: 48pt;
  color: #3B82F6;
}
</style>
</head>
<body>
  <h1>Test Slide</h1>
</body>
</html>
`;

// 写入测试HTML文件
const fs = require('fs');
fs.writeFileSync('test-simple.html', testHtml);

async function testOfficialHtml2pptx() {
  try {
    // 使用官方html2pptx.js
    const html2pptx = require('../../skills/skills/pptx/scripts/html2pptx.js');
    
    // 创建演示文稿
    const pptx = new pptxgen();
    pptx.layout = 'LAYOUT_16x9';
    
    // 转换HTML到幻灯片
    console.log('Converting HTML to slide...');
    const { slide } = await html2pptx('test-simple.html', pptx);
    
    // 保存演示文稿
    console.log('Saving presentation...');
    await pptx.writeFile({ fileName: 'simple-test.pptx' });
    console.log('✅ Presentation created successfully: simple-test.pptx');
    
  } catch (error) {
    console.error('❌ Error:', error.message);
  }
}

testOfficialHtml2pptx();
