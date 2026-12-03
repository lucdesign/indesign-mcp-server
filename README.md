# InDesign MCP Server

A comprehensive **Model Context Protocol (MCP) server** for **Adobe InDesign automation** with **56 professional tools**. This server enables AI assistants like Claude to directly control Adobe InDesign, automating complex publishing workflows, document creation, and professional layout tasks.

## 🚀 Features

### 📄 **Document Management**
- Create, open, save, and close documents with advanced options
- Support for all standard formats (A4, A5, Letter, Legal, Custom)
- Facing pages, bleeds, slugs, and margin configuration
- Multi-page document handling

### ✍️ **Text & Typography**
- Advanced text frame creation and editing
- Character and paragraph style management
- Find/replace with GREP support
- Professional typography controls (leading, tracking, optical margin alignment)

### 🎨 **Graphics & Layout**
- Image placement with multiple fit options
- Shape creation (rectangles, ellipses with styling)
- Layer management and organization
- Color swatch creation and management (CMYK, RGB, Spot colors)

### 📊 **Tables & Data**
- Table creation and data population
- Support for headers and footers
- CSV data integration capabilities

### 🔍 **Layout Review**
- Render any page to an image so the assistant can check the layout visually
- List every item on a page with its id, layer, lock state and position/size in mm
- Move, resize or delete items by id, or park them on the pasteboard
- Find overset text across the whole document

### 📤 **Export & Production**
- Professional PDF export with presets
- Multi-format image export (PNG, JPEG, TIFF)
- EPUB export for digital publishing
- Package for print production
- Preflight checking

### 🔧 **Automation & Scripting**
- Data merge operations
- Custom ExtendScript execution
- Batch processing capabilities
- Professional publishing workflows

## 📋 Prerequisites

- **Adobe InDesign 2025** (or compatible version)
- **macOS** (required for AppleScript integration)
- **Node.js 18+**
- **MCP-compatible client** (like Claude Desktop)

## 🛠️ Installation

### 1. Clone the Repository
```bash
git clone https://github.com/lucdesign/indesign-mcp-server.git
cd indesign-mcp-server
```

### 2. Install Dependencies
```bash
npm install
```

### 3. Configure MCP Client

Add the server to your MCP client configuration (e.g., Claude Desktop):

**claude_desktop_config.json:**
```json
{
  "mcpServers": {
    "indesign": {
      "command": "node",
      "args": ["/path/to/indesign-mcp-server/index.js"],
      "env": {}
    }
  }
}
```

### 4. Start Adobe InDesign

Ensure Adobe InDesign is running before using the MCP server.

### 5. Optional environment variables

| Variable | Purpose |
|---|---|
| `INDESIGN_ALLOWED_DIRS` | Extra folders that open/save/export tools may use, in addition to your home folder. Separate with `;` on Windows (e.g. `Y:\;Z:\`) and `:` on macOS. |
| `INDESIGN_ALLOW_ARBITRARY_CODE` | Set to `1` to enable `execute_indesign_code`. |
| `INDESIGN_APP_NAME` | macOS only: InDesign application name (default `Adobe InDesign 2026`). |
| `INDESIGN_COM_PROGID` | Windows only: COM ProgID (default `InDesign.Application`). |

Restart the MCP client after changing `index.js` or these variables; the server is only loaded at startup.

## 🎯 Quick Start

### Create a Professional Document
```javascript
// Create an A4 document with facing pages
create_document({
  preset: "A4",
  orientation: "Portrait", 
  pages: 4,
  facingPages: true,
  marginTop: 20,
  marginBottom: 20,
  marginLeft: 20,
  marginRight: 20
})
```

### Add Formatted Text
```javascript
// Create a text frame with professional typography
create_text_frame({
  content: "Professional Publishing with InDesign MCP",
  x: 20,
  y: 20,
  width: 170,
  height: 50,
  fontSize: 18,
  fontFamily: "Helvetica Neue",
  fontStyle: "Bold",
  alignment: "LEFT_ALIGN"
})
```

### Create and Apply Styles
```javascript
// Create a character style
create_character_style({
  name: "Emphasis",
  fontFamily: "Helvetica Neue",
  fontStyle: "Italic",
  textColor: "Red"
})

// Apply to specific text
find_replace_text({
  findText: "important",
  replaceText: "important",
  applyCharacterStyle: "Emphasis"
})
```

### Export Professional PDF
```javascript
export_pdf({
  filePath: "/path/to/output.pdf",
  preset: "HighQualityPrint",
  includeBleed: true,
  colorProfile: "ISO Coated v2"
})
```

## 🛠️ Available Tools

### **Document Management (5 tools)**
- `get_document_info` - Document information and statistics
- `create_document` - Advanced document creation
- `open_document` - Open existing documents
- `save_document` - Save with optional new path
- `close_document` - Close with save options

### **Page Management (4 tools)**
- `add_page` - Add pages with position control
- `delete_page` - Remove pages safely
- `duplicate_page` - Copy pages with content
- `navigate_to_page` - Page navigation

### **Text Management (3 tools)**
- `create_text_frame` - Advanced text frame creation
- `edit_text_frame` - Modify existing frames
- `find_replace_text` - Search and replace with GREP

### **Graphics Management (3 tools)**
- `place_image` - Image placement with fit options
- `create_rectangle` - Rectangle creation with styling
- `create_ellipse` - Ellipse creation with styling

### **Style Management (4 tools)**
- `create_paragraph_style` - Paragraph style creation
- `create_character_style` - Character style creation
- `apply_paragraph_style` - Apply styles to text
- `list_styles` - List all available styles

### **Color Management (3 tools)**
- `create_color_swatch` - Create CMYK/RGB/Spot colors
- `list_color_swatches` - List available colors
- `apply_color` - Apply colors to objects

### **Table Management (2 tools)**
- `create_table` - Table creation with headers/footers
- `populate_table` - Fill tables with data

### **Layer Management (3 tools)**
- `create_layer` - Create new layers
- `set_active_layer` - Switch active layer
- `list_layers` - List all layers

### **Export & Production (4 tools)**
- `export_pdf` - Professional PDF export
- `export_images` - Multi-format image export
- `export_epub` - Digital publishing export
- `package_document` - Print production packaging

### **Automation & Utilities (4 tools)**
- `execute_indesign_code` - Custom ExtendScript execution
- `preflight_document` - Quality checking
- `view_document` - Document visualization
- `data_merge` - Automated data integration

### **Layout & Review (5 tools)**
- `render_page` - Render one page to JPEG and return it as an image, for visual checks (`pageIndex`, `resolution` 20–200 dpi, default 60)
- `list_page_items` - List every item on a page (text frames, images, shapes, groups) with id, type, layer, lock state, position/size in mm relative to the page top-left, linked graphic name and an OVERSET flag for text frames (`includePasteboard` also lists items on the spread's pasteboard)
- `transform_page_item` - Move and/or resize an item by `itemId` (or `pageIndex` + `frameIndex` for text frames). Absolute `x`/`y`/`width`/`height` or relative `dx`/`dy` in mm; `moveToPasteboard` parks it just left of the page; `unlock` unlocks a locked item first. Warns if a text frame becomes overset
- `delete_page_item` - Delete an item by id (requires `confirmDestructive: true`)
- `check_overset` - List every story in the document whose text does not fit its frames, with the page of the last frame

**Tip – hidden table-of-contents headings:** InDesign's TOC only picks up text frames that touch a page. To hide a heading but keep it in the TOC, place the frame mostly on the pasteboard with its empty end overlapping the page edge by a few mm, e.g. `transform_page_item({ itemId, pageIndex, x: -(width - 5), y: 5 })`, rather than using `moveToPasteboard`.

### **Improvements to existing tools**
- `find_replace_text`
  - Plain-text search works again (it previously failed on `caseSensitive`), and `caseSensitive` / `wholeWord` are honoured
  - Search and replace strings are passed through verbatim, so GREP escapes such as `\.`, `\(`, `\s` and `\r` reach InDesign intact; InDesign metacharacters like `^p` work in plain-text mode
  - `scope: "story"` (with `pageIndex` + `frameIndex`) or `"selection"` limits the change
  - `dryRun: true` lists matches with page numbers and context without changing anything; every replace also reports where it changed text (`overset` / `pasteboard` where relevant)
  - Hidden layers and master pages are skipped; locked layers and stories are searched
- `get_text_content` - An explicit `frameIndex` now takes priority over the InDesign selection; `fullStory: true` returns the whole threaded story; the result reports the frame id and whether the frame or story is overset
- `edit_text_frame` - Content is escaped safely (quotes, backslashes, line breaks become paragraph returns); new `paragraphStyle` option; warns when text becomes overset
- `export_images` - Exports one file per page at the requested resolution (JPEG default, or PNG); `pageRange` accepts `"all"` or absolute page numbers such as `"3,5-7"`
- `preflight_document` - Runs the chosen (or first) preflight profile and lists the issues found

### **Example: review loop**
```javascript
await check_overset()                                  // find text that doesn't fit
await list_page_items({ pageIndex: 22 })               // get the frame id and size
await transform_page_item({ itemId: 9716, pageIndex: 22, height: 197 })
await render_page({ pageIndex: 22 })                   // confirm visually
await find_replace_text({ findText: "Assesment", dryRun: true })
```

## 💡 Use Cases

### **Automated Publishing**
- Generate newsletters, brochures, and reports from data
- Batch process multiple documents
- Consistent styling across document series

### **Data-Driven Documents**
- Mail merge for personalized materials
- Catalog generation from databases
- Financial reports with dynamic content

### **Professional Workflows**
- Template-based document creation
- Brand compliance automation
- Print production preparation

### **Educational Materials**
- Automated textbook layout
- Exercise sheet generation
- Multi-language document variants

## 🔧 Advanced Configuration

### Custom ExtendScript Integration
```javascript
execute_indesign_code({
  code: `
    // Custom InDesign scripting
    var doc = app.activeDocument;
    // Your custom automation logic here
  `
})
```

### Batch Processing Example
```javascript
// Process multiple files
const files = ["doc1.indd", "doc2.indd", "doc3.indd"];
for (const file of files) {
  await open_document({ filePath: file });
  await export_pdf({ 
    filePath: file.replace('.indd', '.pdf'),
    preset: 'HighQualityPrint' 
  });
  await close_document({ save: false });
}
```

## 🐛 Troubleshooting

### Common Issues

**"Adobe InDesign not found"**
- Ensure InDesign 2025 is installed and running
- Check AppleScript permissions in System Preferences

**"Script execution failed"**
- Verify Adobe InDesign is the active application
- Check for document-specific errors in console

**"Tool not found"**
- Restart MCP client after configuration changes
- Verify server is running with `node index.js`

### Debug Mode
```bash
node --inspect index.js
```

## 🤝 Contributing

1. **Fork** the repository
2. **Create** a feature branch (`git checkout -b feature/AmazingFeature`)
3. **Commit** your changes (`git commit -m 'Add some AmazingFeature'`)
4. **Push** to the branch (`git push origin feature/AmazingFeature`)
5. **Open** a Pull Request

## 📝 License

This project is licensed under the **MIT License** - see the [LICENSE](LICENSE) file for details.

## 🙏 Acknowledgments

- **Anthropic** for the Model Context Protocol
- **Adobe** for InDesign ExtendScript API
- **MCP Community** for tools and inspiration

## 📞 Support

- **Issues**: [GitHub Issues](https://github.com/lucdesign/indesign-mcp-server/issues)
- **Discussions**: [GitHub Discussions](https://github.com/lucdesign/indesign-mcp-server/discussions)

---

**Made with ❤️ for the publishing community**

*Transform your InDesign workflows with AI automation*