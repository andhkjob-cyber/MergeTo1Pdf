# MergeTo1Pdf

A simple Node.js CLI tool for merging multiple PDF files into a single PDF.

## Setup

1. Install dependencies:
   ```bash
   npm install
   ```

2. Build the project:
   ```bash
   npm run build
   ```

3. Run the merger:
   ```bash
   npm start -- input1.pdf input2.pdf output.pdf
   ```

## Development

- `npm run dev` — run using `ts-node` without building
- `npm run build` — compile TypeScript to `dist`

## Usage

```bash
npm start -- file1.pdf file2.pdf merged.pdf
```

The last argument is the destination file and preceding arguments are source PDFs.
