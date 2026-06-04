# MergeTo1Pdf

A simple Node.js CLI tool for merging multiple PDF files into a single PDF.

## Features

- Merge two or more PDF files into one output file
- TypeScript-based CLI with `pdf-lib`
- Easy to build and run locally

## Installation

```bash
npm install
```

## Build

```bash
npm run build
```

## Run

```bash
npm start -- input1.pdf input2.pdf output.pdf
```

## Development

```bash
npm run dev
```

## Usage

Provide one or more source PDF files followed by the destination PDF file:

```bash
npm start -- file1.pdf file2.pdf merged.pdf
```

Example:

```bash
npm start -- invoice.pdf terms.pdf combined.pdf
```

## Repository

This project is published at:

`https://github.com/andhkjob-cyber/MergeTo1Pdf`

## Notes

- The last argument is the destination file.
- All preceding arguments are source PDFs.
