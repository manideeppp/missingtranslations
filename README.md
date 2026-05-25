# Translation Validator

A web-based Excel translation file validator with a clean white and red interface.

## Features

- 📄 Upload Excel files (.xlsx, .xls)
- 🔍 Validates for missing translations
- 🎨 Clean white and red interface
- ⚡ Fast serverless API
- 🚀 Ready for Vercel deployment

## How It Works

1. Upload your Excel file containing translations
2. The validator reads the first row as language headers
3. It checks all subsequent rows for missing values
4. Any empty cells in rows that contain data are reported as errors
5. Get detailed error report with cell locations

## Local Development

### Prerequisites

- Node.js (for Vercel CLI)
- Python 3.9+

### Setup

1. Install Vercel CLI:
```bash
npm install -g vercel
```

2. Install Python dependencies:
```bash
pip install -r requirements.txt
```

3. Run locally:
```bash
vercel dev
```

4. Open your browser to `http://localhost:3000`

## Deploy to Vercel

### Step 1: Install Vercel CLI (if not already installed)
```bash
npm install -g vercel
```

### Step 2: Login to Vercel
```bash
vercel login
```

### Step 3: Deploy
```bash
vercel
```

Follow the prompts:
- Set up and deploy? **Y**
- Which scope? Select your account
- Link to existing project? **N**
- What's your project's name? **translation-validator** (or your choice)
- In which directory is your code located? **./** 
- Want to override the settings? **N**

### Step 4: Production Deployment
```bash
vercel --prod
```

Your app will be live at: `https://your-project-name.vercel.app`

## Deploy via GitHub (Alternative)

1. Push this code to a GitHub repository
2. Go to [vercel.com](https://vercel.com)
3. Click "Import Project"
4. Select your GitHub repository
5. Vercel will auto-detect the configuration
6. Click "Deploy"

## File Structure

```
.
├── api/
│   └── validate.py          # Python serverless function
├── public/
│   └── index.html           # Frontend interface
├── check.py                 # Original Python script
├── package.json             # Node.js configuration
├── requirements.txt         # Python dependencies
├── vercel.json             # Vercel configuration
└── README.md               # This file
```

## Excel File Format

Your Excel file should have:
- **First row**: Language names (headers)
- **Subsequent rows**: Translation content
- **Empty rows**: Will be skipped
- **Partially filled rows**: Will be validated (missing cells reported as errors)

Example:
```
| English | Spanish | French |
|---------|---------|--------|
| Hello   | Hola    | Bonjour|
| World   |         | Monde  |  ← Error: Missing Spanish
```

## Tech Stack

- **Frontend**: HTML, CSS, Vanilla JavaScript
- **Backend**: Python (Flask)
- **Libraries**: openpyxl for Excel processing
- **Hosting**: Vercel (Serverless)

## Error Handling

The validator will report:
- Missing translations with specific cell locations
- File type errors
- Processing errors
- Total error count

## License

MIT

## Support

For issues or questions, please check the Vercel deployment logs:
```bash
vercel logs
```
