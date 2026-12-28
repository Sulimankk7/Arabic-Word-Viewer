# Arabic Word Viewer

A lightweight, browser-based application for viewing Arabic Microsoft Word documents (`.docx`) using Vue 3, TypeScript, Mammoth.js, DOMPurify, and Tiptap.

The application allows users to select a Word document, convert its contents into HTML, sanitize the generated HTML, and display it in a read-only document viewer.

All document processing takes place locally in the user's browser. No document data is uploaded to an external server.

## Repository

**GitHub:** https://github.com/Sulimankk7/Arabic-Word-Viewer

Clone the repository:

```bash
git clone https://github.com/Sulimankk7/Arabic-Word-Viewer.git
```

---

## 1. Project Overview

The Arabic Word Viewer project was developed as part of a student field training assignment.

The main objective is to build a single-page web application that allows users to open and read Arabic Word documents while preserving their basic text formatting and reading direction.

The application focuses on Arabic document readability, client-side file processing, and a simple user interface.

### Main Features

- Select and open `.docx` files.
- Drag-and-drop file support.
- Display selected file information.
- Validate file type and size before processing.
- Maximum supported file size: **25 MB**.
- Convert Word documents into HTML using Mammoth.js.
- Sanitize generated HTML using DOMPurify.
- Display document content using Tiptap in read-only mode.
- Preserve supported headings, paragraphs, bold text, and italic text.
- Support Arabic text and right-to-left (RTL) reading direction.
- Support mixed Arabic and English content.
- Handle invalid, corrupted, and unreadable documents.
- Display localized error messages and conversion warnings.
- Replace the currently displayed document when another file is selected.
- Support Arabic and English interface languages.
- Support light and dark themes.
- Provide vertical and split document layouts.
- Allow users to resize panels in split layout.
- Provide responsive layouts for different screen sizes.
- Save interface preferences locally.

---

## 2. Technologies Used

| Technology | Purpose |
|---|---|
| Vue 3 | Frontend framework |
| TypeScript | Type-safe application development |
| Vite | Development server and build tool |
| Mammoth.js | Convert DOCX documents into HTML |
| DOMPurify | Sanitize generated HTML |
| Tiptap | Display document content in read-only mode |
| StarterKit | Basic Tiptap document extensions |
| Browser File API | Read selected files locally |
| CSS | Application styling and responsive layouts |
| npm | Dependency management |

### Main Libraries

**Vue 3**

Used to build the application's user interface and reusable components.

**TypeScript**

Provides static typing and helps prevent common programming errors.

**Mammoth.js**

Extracts document content from DOCX files and converts supported Word formatting into HTML.

**DOMPurify**

Sanitizes generated HTML before it is passed to the document viewer.

**Tiptap**

Displays sanitized HTML content inside the application. The editor is configured in read-only mode.

**Vite**

Provides the development environment and builds the application for production.

---

## 3. System Requirements

Before running the project, make sure the following tools are installed:

- Node.js (a supported version).
- npm (included with Node.js).
- A modern web browser such as Google Chrome, Microsoft Edge, or Firefox.

Check the installed versions:

```bash
node -v
npm -v
```

---

## 4. Installation and Setup

### Step 1: Clone the Repository

```bash
git clone https://github.com/Sulimankk7/Arabic-Word-Viewer.git
```

### Step 2: Navigate to the Project Directory

```bash
cd Arabic-Word-Viewer
```

### Step 3: Install Dependencies

```bash
npm install
```

npm reads `package.json` and installs the required project dependencies.

### Step 4: Start the Development Server

```bash
npm run dev
```

Vite starts the development server and displays a local URL, usually:

```text
http://localhost:5173/
```

Open the displayed URL in your web browser.

---

## 5. Available Commands

| Command | Description |
|---|---|
| `npm install` | Install project dependencies |
| `npm run dev` | Start the development server |
| `npm run type-check` | Run TypeScript type checking |
| `npm run build` | Build the application for production |

To generate a production build:

```bash
npm run build
```

The generated production files are placed in the `dist/` directory.

---

## 6. How the Application Works

The application follows a client-side document processing workflow.

### Document Processing Flow

```text
User selects a DOCX file
          |
          v
File validation
          |
          v
Read file using Browser File API
          |
          v
Read document as ArrayBuffer
          |
          v
Convert DOCX to HTML
       (Mammoth.js)
          |
          v
Sanitize generated HTML
       (DOMPurify)
          |
          v
Load sanitized HTML
       (Tiptap)
          |
          v
Display document in read-only mode
```

### Step 1: File Selection

The user selects a Word document through the file picker or drag-and-drop area.

The application accepts one `.docx` file at a time.

### Step 2: File Validation

Before reading the file, the application checks:

- File extension.
- Supported MIME type, when available.
- File size.
- Empty files.
- Basic ZIP file signature.

The maximum supported file size is 25 MB.

### Step 3: Reading the Document

The Browser File API reads the selected file locally and converts it into an `ArrayBuffer`.

No document data is sent to a backend server.

### Step 4: DOCX Conversion

Mammoth.js processes the `ArrayBuffer` and converts supported document content into HTML.

The conversion aims to preserve:

- Headings.
- Paragraphs.
- Paragraph order.
- Bold text.
- Italic text.
- Arabic text and diacritics.

### Step 5: HTML Sanitization

The generated HTML is passed through DOMPurify.

The sanitization process helps prevent unsafe HTML from reaching the document viewer.

### Step 6: Document Display

Tiptap loads the sanitized HTML and displays it inside the document workspace.

The editor is configured as read-only, allowing users to view the document without modifying its contents.

---

## 7. User Interface

### Language Support

The application supports two interface languages:

- Arabic.
- English.

The interface direction changes according to the selected language:

- Arabic uses Right-to-Left (RTL).
- English uses Left-to-Right (LTR).

### Theme Support

Users can switch between:

- Light Mode.
- Dark Mode.

### Document Layout

The application provides two document viewing layouts.

**Stacked Layout (Vertical)**

The upload area appears above the document viewer.

**Split View (Side-by-Side)**

The upload area and document viewer appear next to each other.

Users can resize the panels to adjust the available workspace.

On smaller screens, the application uses a vertical arrangement to maintain readability.

---

## 8. Error Handling

The application handles common file and document processing errors.

| Situation | Expected Behavior |
|---|---|
| Unsupported file extension | Display an invalid file type message |
| File larger than 25 MB | Reject the file |
| Empty file | Display an empty file error |
| Invalid file signature | Reject the file |
| Corrupted DOCX document | Display a document processing error |
| Conversion failure | Display a localized error message |
| Unsupported document elements | Display supported content and show a warning when appropriate |
| Unexpected processing error | Display a general error message |

Conversion warnings do not automatically prevent successful document display.

When a replacement file is selected, the previous document is cleared to avoid displaying outdated content as the newly selected document.

---

## 9. Privacy and Security

Privacy is an important part of the application design.

- Files are processed locally in the browser.
- No backend server is required.
- Document contents are not uploaded to external services.
- Document contents are not stored in localStorage.
- DOMPurify sanitizes generated HTML before display.
- Tiptap operates in read-only mode.

Local storage is used for interface preferences, such as language, theme, and layout settings.

---

## 10. Project Architecture

The project follows a modular, component-based architecture using Vue 3 and TypeScript.

The source code is organized into reusable components, composables, utilities, types, constants, and styles.

### Directory Structure

```text
arabic-word-viewer/
│
├── public/
│   └── favicon.svg
│
├── sample_word_folder/
│   └── Arabic_Word_Viewer_Test_Document.docx
│
├── src/
│   ├── components/
│   │   ├── document/
│   │   │   └── DocumentViewer.vue
│   │   │
│   │   ├── layout/
│   │   │   ├── AppHeader.vue
│   │   │   └── SettingsMenu.vue
│   │   │
│   │   ├── ui/
│   │   │   ├── BaseButton.vue
│   │   │   └── StatusMessage.vue
│   │   │
│   │   └── upload/
│   │       └── FileUploadArea.vue
│   │
│   ├── composables/
│   │   ├── useDocumentLayout.ts
│   │   ├── useDocxDocument.ts
│   │   ├── useFileUpload.ts
│   │   ├── useLocale.ts
│   │   └── useTheme.ts
│   │
│   ├── constants/
│   │   └── file.ts
│   │
│   ├── styles/
│   │   ├── global.css
│   │   ├── index.css
│   │   ├── themes.css
│   │   ├── tokens.css
│   │   └── typography.css
│   │
│   ├── types/
│   │   ├── document.ts
│   │   ├── file.ts
│   │   └── ui.ts
│   │
│   ├── utils/
│   │   ├── docxConverter.ts
│   │   ├── fileReader.ts
│   │   ├── fileSize.ts
│   │   ├── fileValidation.ts
│   │   └── htmlSanitizer.ts
│   │
│   ├── App.vue
│   └── main.ts
│
├── DESIGN_SYSTEM.md
├── index.html
├── package.json
├── package-lock.json
├── README.md
├── tsconfig.app.json
├── tsconfig.json
├── tsconfig.node.json
└── vite.config.ts
```

### Main Directories

**Components (`src/components/`)**

Contains the application's reusable Vue components:

- `document/`: Displays converted document content using Tiptap.
- `layout/`: Contains the application header and settings menu.
- `ui/`: Provides reusable interface elements such as buttons and status messages.
- `upload/`: Handles the document upload interface.

**Composables (`src/composables/`)**

Contains reusable application logic:

- `useDocumentLayout.ts`: Manages document layout preferences.
- `useDocxDocument.ts`: Manages DOCX conversion and document content.
- `useFileUpload.ts`: Handles file selection, validation workflow, and reading state.
- `useLocale.ts`: Manages Arabic and English interface languages.
- `useTheme.ts`: Manages light and dark themes.

**Constants (`src/constants/`)**

Contains shared application constants, including file validation settings.

**Styles (`src/styles/`)**

Contains the design system, theme definitions, typography, and global styles.

**Types (`src/types/`)**

Contains TypeScript type definitions for files, documents, and user interface data.

**Utilities (`src/utils/`)**

Contains reusable processing functions:

- `docxConverter.ts`: Converts DOCX documents into HTML using Mammoth.js.
- `fileReader.ts`: Reads selected files using the Browser File API.
- `fileSize.ts`: Handles file size formatting.
- `fileValidation.ts`: Validates selected files.
- `htmlSanitizer.ts`: Sanitizes generated HTML using DOMPurify.

**Sample Document (`sample_word_folder/`)**

Contains the sample Arabic Word document used to test document conversion and display.

**Design System (`DESIGN_SYSTEM.md`)**

Documents the application's visual design rules, colors, typography, themes, and interface conventions.
```

The structure above provides an overview of the main application modules. Refer to the repository for the actual complete file structure.

---

## 11. Testing and Verification

The application was tested using valid and invalid DOCX files.

The verification process included:

- Selecting valid DOCX files.
- Checking file size restrictions.
- Testing unsupported file types.
- Testing empty and invalid files.
- Testing corrupted DOCX documents.
- Checking Arabic headings and paragraph order.
- Checking bold and italic formatting.
- Checking Arabic diacritics.
- Checking mixed Arabic and English text.
- Checking document replacement.
- Checking read-only behavior.
- Checking Arabic and English interface directions.
- Checking light and dark themes.
- Checking vertical and split layouts.
- Checking responsive behavior.
- Checking panel resizing.

The following project checks were also completed successfully:

```bash
npm run type-check
npm run build
```

---

## 12. Project Scope and Limitations

The application focuses on viewing basic Arabic Word document content.

The following features are outside the project scope:

- Editing document contents.
- Exporting or downloading modified documents.
- Table support.
- Image support.
- Exact reproduction of Microsoft Word page layouts.
- Backend services.

The application displays supported document content converted by Mammoth.js. Some advanced Word formatting may not be preserved exactly.

---

## 13. License

This project was developed as part of a student field training assignment.

The project uses open-source libraries and tools for document processing and frontend development.
