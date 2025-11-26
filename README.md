# ETL Pipeline Documentation Generator

A web application that generates standardized DOCX documentation for your data pipelines from JSON files.

## Features

- 📁 Upload pipeline JSON files (Azure Data Factory format)
- 📋 Fill in document metadata (author, version, environment)
- 🔧 Add pipeline details (purpose, dependencies)
- ⏰ Configure scheduling information
- 👥 Add contact information
- 📥 Generate and download professional DOCX documentation

## Deploy to Vercel (Recommended)

### Option 1: Deploy via GitHub

1. **Create a GitHub repository**
   - Go to [github.com](https://github.com) and create a new repository
   - Name it `pipeline-doc-generator`

2. **Push this code to GitHub**
   ```bash
   cd pipeline-doc-generator
   git init
   git add .
   git commit -m "Initial commit"
   git branch -M main
   git remote add origin https://github.com/YOUR_USERNAME/pipeline-doc-generator.git
   git push -u origin main
   ```

3. **Deploy on Vercel**
   - Go to [vercel.com](https://vercel.com) and sign in with GitHub
   - Click "New Project"
   - Import your `pipeline-doc-generator` repository
   - Click "Deploy"
   - Wait ~2 minutes for the build to complete
   - Your app will be live at `https://pipeline-doc-generator.vercel.app`

### Option 2: Deploy via Vercel CLI

1. **Install Vercel CLI**
   ```bash
   npm install -g vercel
   ```

2. **Deploy**
   ```bash
   cd pipeline-doc-generator
   vercel
   ```

3. Follow the prompts to link/create a project

## Local Development

1. **Install dependencies**
   ```bash
   npm install
   ```

2. **Start development server**
   ```bash
   npm start
   ```

3. Open [http://localhost:3000](http://localhost:3000)

## Project Structure

```
pipeline-doc-generator/
├── public/
│   └── index.html
├── src/
│   ├── App.js          # Main application component
│   └── index.js        # Entry point
├── package.json
└── README.md
```

## Supported JSON Format

The application expects Azure Data Factory MappingDataFlow JSON format:

```json
{
  "name": "PIPELINE_NAME",
  "properties": {
    "type": "MappingDataFlow",
    "typeProperties": {
      "sources": [...],
      "sinks": [...],
      "transformations": [...]
    }
  }
}
```

## Customization

To customize the generated document:

1. Edit `src/App.js`
2. Modify the `generateDocument` function
3. Update styles, sections, or add new fields as needed

## License

MIT
