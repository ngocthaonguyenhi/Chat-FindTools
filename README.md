# Chat-FindTools

[![License](https://img.shields.io/badge/License-Apache_2.0-blue.svg)](LICENSE)
![Platform](https://img.shields.io/badge/Platform-Google%20Docs-4285F4?logo=google-docs&logoColor=white)
![Runtime](https://img.shields.io/badge/Runtime-Google%20Apps%20Script-34A853?logo=google&logoColor=white)
![Status](https://img.shields.io/badge/Status-Early%20Release-orange)

**Chat-FindTools** is a lightweight **Google Apps Script** sidebar tool for **Google Docs** (not a browser extension). It streamlines cleaning up, searching, and formatting exported chat logs directly inside the Google Docs workspace.

## Features

- **Regex Find & Replace:** Run pattern-based searches and batch replacements across Google Docs content.
- **Timestamp Conversion:** Convert raw chat timestamps into clean, readable formats (for example, `[YYYY-MM-DD HH:mm:ss]` → `(DD/MM/YYYY; HH:mm)`).
- **Chat Log Formatting:** Normalize whitespace, handle structured chat elements (replies, mentions, labels, system messages), and apply consistent styling.
- **Native Sidebar UI:** Built with `HtmlService` so controls stay accessible alongside your document without switching tabs.

## Project Structure

```text
Chat-FindTools/
├── Code.js        # Server-side Google Apps Script logic (paste into Code.gs)
├── Sidebar.html   # Frontend UI rendered in the Google Docs sidebar
├── LICENSE        # Apache License 2.0
└── README.md      # Project documentation
