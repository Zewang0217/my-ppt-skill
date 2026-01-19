# My PPT Skill / 我的PPT技能

## Overview / 概述

My PPT Skill is a powerful tool for creating aesthetically pleasing PowerPoint presentations with multiple preset styles and presentation types. It generates HTML templates based on your chosen style and type, then converts them to professional PowerPoint presentations using the official html2pptx library.

我的PPT技能是一个强大的工具，用于创建具有多种预设风格和演示类型的美观PowerPoint演示文稿。它根据您选择的风格和类型生成HTML模板，然后使用官方html2pptx库将其转换为专业的PowerPoint演示文稿。

## Features / 功能

- **Multiple Aesthetic Styles**: Choose from tech, simple, and elegant design styles
- **Various Presentation Types**: Support for report, record, and presentation types
- **Professional HTML Templates**: Generates well-structured HTML templates with consistent design
- **Official html2pptx Integration**: Uses the official html2pptx library for accurate HTML-to-PPTX conversion
- **Preserved Visual Styles**: Maintains colors, layouts, and typography from HTML to PPTX
- **Easy Customization**: Simple to modify templates and styles

- **多种美学风格**：从科技风、简单风和优雅风中选择
- **各种演示类型**：支持汇报PPT、记录PPT和演示PPT类型
- **专业HTML模板**：生成结构良好、设计一致的HTML模板
- **官方html2pptx集成**：使用官方html2pptx库进行准确的HTML到PPTX转换
- **保留视觉风格**：在HTML到PPTX转换过程中保持颜色、布局和排版
- **易于定制**：简单修改模板和样式

## Available Styles / 可用风格

### Tech Style (科技风)
Modern, futuristic design with deep backgrounds and neon accents. Best for technology presentations, startup pitches, and innovation showcases.

### 科技风格 (Tech Style)
现代、未来主义设计，具有深色背景和霓虹色调。最适合技术演示、创业推介和创新展示。

### Simple Style (简单风)
Minimalist, clean design with white backgrounds and clear typography. Best for business presentations, academic slides, and documentation.

### 简单风格 (Simple Style)
简约、干净的设计，带有白色背景和清晰的排版。最适合商务演示、学术幻灯片和文档。

### Elegant Style (优雅风)
Sophisticated design with soft tones and refined details. Best for luxury brand presentations, artistic showcases, and lifestyle content.

### 优雅风格 (Elegant Style)
精致的设计，带有柔和的色调和精细的细节。最适合奢侈品牌展示、艺术展示和生活方式内容。

## Available Presentation Types / 可用演示类型

### Report Type (汇报PPT)
Structured presentation with title, agenda, content, chart, and summary slides. Ideal for business reports and project updates.

### 汇报PPT (Report Type)
结构化演示，包含标题、议程、内容、图表和摘要幻灯片。非常适合业务报告和项目更新。

### Record Type (记录PPT)
Comprehensive format for detailed meeting minutes and workshop documentation.

### 记录PPT (Record Type)
用于详细会议记录和研讨会文档的全面格式。

### Presentation Type (演示PPT)
Engaging format optimized for live presentations and pitches decks.

### 演示PPT (Presentation Type)
为现场演示和推介文稿优化的引人入胜的格式。

## Installation / 安装

1. Ensure you have Node.js installed
2. Install required dependencies:
   ```bash
   npm install -g pptxgenjs playwright sharp
   ```
3. Clone this repository or download the skill

1. 确保您已安装Node.js
2. 安装所需依赖：
   ```bash
   npm install -g pptxgenjs playwright sharp
   ```
3. 克隆此仓库或下载技能

## Usage / 使用方法

### Step 1: Generate HTML Templates / 步骤1：生成HTML模板

Generate HTML templates based on your chosen style and type:

```bash
python scripts/generate_template.py generate <style> <type> <output-dir>
```

Example:
```bash
python scripts/generate_template.py generate tech report ./slides
```

根据您选择的风格和类型生成HTML模板：

```bash
python scripts/generate_template.py generate <style> <type> <output-dir>
```

示例：
```bash
python scripts/generate_template.py generate tech report ./slides
```

### Step 2: Edit Templates (Optional) / 步骤2：编辑模板（可选）

Edit the generated HTML files in your preferred editor to customize content:

```bash
# Edit the HTML files in the output directory
```

在您喜欢的编辑器中编辑生成的HTML文件以自定义内容：

```bash
# 在输出目录中编辑HTML文件
```

### Step 3: Convert to PowerPoint / 步骤3：转换为PowerPoint

Convert the HTML templates to PowerPoint using the official html2pptx integration:

```bash
node scripts/convert_with_official.js <slides-dir> [output-file]
```

Example:
```bash
node scripts/convert_with_official.js ./slides output.pptx
```

使用官方html2pptx集成将HTML模板转换为PowerPoint：

```bash
node scripts/convert_with_official.js <slides-dir> [output-file]
```

示例：
```bash
node scripts/convert_with_official.js ./slides output.pptx
```

## Technical Details / 技术细节

### Template Generation / 模板生成

The skill uses Python to generate HTML templates based on style and type presets. These presets define:
- Color palettes
- Fonts
- Layout structures
- Design elements

该技能使用Python根据风格和类型预设生成HTML模板。这些预设定义了：
- 调色板
- 字体
- 布局结构
- 设计元素

### HTML-to-PPTX Conversion / HTML到PPTX转换

The skill integrates with the **official html2pptx library** for accurate conversion. This library:
- Uses Playwright to render HTML
- Extracts precise positioning and styling
- Converts HTML elements to PowerPoint shapes
- Maintains visual consistency between HTML and PPTX

该技能与**官方html2pptx库**集成，以实现准确的转换。该库：
- 使用Playwright渲染HTML
- 提取精确的定位和样式
- 将HTML元素转换为PowerPoint形状
- 保持HTML和PPTX之间的视觉一致性

### File Structure / 文件结构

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

```
my-ppt/
├── assets/              # 模板资源
│   └── templates/       # HTML模板文件
├── scripts/             # 实用脚本
│   ├── generate_template.py   # 生成HTML模板
│   ├── html2pptx.js           # 官方html2pptx库（本地副本）
│   ├── convert_with_official.js  # 转换脚本
│   ├── style_presets.json     # 风格配置
│   └── type_presets.json      # 演示类型配置
└── README.md            # 此文件
```

## Examples / 示例

### Generate a Tech-Style Report Presentation / 生成科技风格的汇报演示

```bash
# Generate HTML templates
python scripts/generate_template.py generate tech report ./workspace/slides

# Convert to PowerPoint
node scripts/convert_with_official.js ./workspace/slides ./workspace/tech-report.pptx
```

```bash
# 生成HTML模板
python scripts/generate_template.py generate tech report ./workspace/slides

# 转换为PowerPoint
node scripts/convert_with_official.js ./workspace/slides ./workspace/tech-report.pptx
```

### Generate a Simple-Style Presentation / 生成简单风格的演示

```bash
# Generate HTML templates
python scripts/generate_template.py generate simple presentation ./workspace/simple-slides

# Convert to PowerPoint
node scripts/convert_with_official.js ./workspace/simple-slides ./workspace/simple-presentation.pptx
```

```bash
# 生成HTML模板
python scripts/generate_template.py generate simple presentation ./workspace/simple-slides

# 转换为PowerPoint
node scripts/convert_with_official.js ./workspace/simple-slides ./workspace/simple-presentation.pptx
```

## Customization / 定制

### Modifying Styles / 修改风格

Edit `scripts/style_presets.json` to adjust:
- Color palettes
- Typography
- Design elements

编辑 `scripts/style_presets.json` 来调整：
- 调色板
- 排版
- 设计元素

### Modifying Presentation Types / 修改演示类型

Edit `scripts/type_presets.json` to change:
- Slide structures
- Content organization
- Layout preferences

编辑 `scripts/type_presets.json` 来更改：
- 幻灯片结构
- 内容组织
- 布局偏好

## Limitations / 限制

- CSS gradients and background images may not be fully supported
- All text must be wrapped in `<p>`, `<h1>`-`<h6>`, `<ul>`, or `<ol>` tags
- Content should not overflow the body
- A 0.5-inch bottom margin must be maintained

- CSS渐变和背景图像可能不受完全支持
- 所有文本必须包装在 `<p>`, `<h1>`-`<h6>`, `<ul>` 或 `<ol>` 标签中
- 内容不应溢出页面
- 必须保持0.5英寸的底部边距

## License / 许可证

This project is licensed under the MIT License.

本项目采用MIT许可证。

## Acknowledgments / 致谢

- Uses the official html2pptx library for HTML-to-PPTX conversion
- Built with Node.js, Python, and modern web technologies

- 使用官方html2pptx库进行HTML到PPTX转换
- 使用Node.js、Python和现代Web技术构建

## Final Effect Description / 最终效果说明

本skill最终效果演示在workspace文件夹，最终成品不尽如人意，有些错乱。后续考虑不再纠结于ppt的形式，之后打算开发使用slidev生成slide的skill。

The final effect demo of this skill is in the workspace folder. The final product is not satisfactory and has some错乱. In the future, we will no longer focus on the PPT format, and plan to develop a skill that uses slidev to generate slides.

