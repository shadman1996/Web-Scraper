# 🕷️ SMSU Knowledge Base Scrapper & DOCX Converter

A standalone, robust, and accessible crawling tool specifically designed to extract self-help documentation articles from the **Southwest Minnesota State University (SMSU) Knowledge Base** and convert them into beautifully formatted, high-quality Microsoft Word (`.docx`) documents with **screenshots fully embedded and captioned**.

---

## 🌟 Key Features

* **Multi-Mode Scraping Capabilities**:
  * **Public KB Scrape**: Runs headlessly. Crawls and converts all publicly viewable articles without requiring authentication.
  * **Enterprise KB Scrape**: Opens a headed browser. Allows you to easily sign in with your SMSU StarID and complete Microsoft MFA, crawling the **entire 121 enterprise article catalog**.
  * **Universal Webpage Scraper**: Instantly scrapes **any arbitrary webpage URL** on the internet (e.g. documentation, articles, portals) and converts its full structured text, list items, and screenshots into a beautifully formatted Word file.
* **Universal Selector Detection**: Uses an advanced intelligent content container heuristic (targeting `article`, `main`, `#content`, `.content`, or fallback `body`) to capture the core contents of almost any website in clean chronological order.
* **Dynamic DOM Traversal**: Uses a custom Depth-First Search (DFS) parser to maintain the perfect document structure, including headings, paragraphs, lists, and images in exact chronological order.
* **MFA-Bypassing Screenshot Ingestion**: Fetches and downloads screenshot images inside the browser context, converting them to Base64 to bypass session limits, and embeds them directly in the Word files.
* **Accessibility Captions**: Captionizes every embedded image with its descriptive alt-text (e.g. *"Figure 1: Alt text description..."*) to meet digital accessibility guidelines.
* **Accessibility Checklist**: Appends a standard verification checklist to the bottom of every document to help you track your review progress.

---

## 📂 Project Structure

```
scrapper/
│
├── scrapper.py             # Main scraper logic & conversion pipeline
├── requirements.txt         # Required Python dependencies
├── run_scrapper.bat        # One-click installer & execution utility
└── README.md                # Documentation guide (this file)
```

---

## 🛠️ Getting Started & Usage

No complex setup is required! You can run the entire tool in **one click**:

1. Open the folder **`scrapper`** on your desktop.
2. Double-click the **`run_scrapper.bat`** file.
3. The launcher will automatically:
   * Install the necessary Python packages (`playwright`, `python-docx`).
   * Download the required Playwright browser binaries.
   * Ask you to select your scraping mode (**1 for Public**, **2 for Full Enterprise with MFA**).
4. After selection, the script runs and saves all generated Word files in a new directory:
   👉 **`scraped_articles/`**

---

## 📦 Manual Setup (Alternative)

If you prefer to run it via the command line or terminal:

1. **Install Dependencies**:
   ```bash
   pip install -r requirements.txt
   ```
2. **Install Playwright Browser**:
   ```bash
   python -m playwright install chromium
   ```
3. **Execute Scraper**:
   * **Public KB Scrape**:
     ```bash
     python scrapper.py public
     ```
   * **Full Enterprise KB Scrape (requires login)**:
     ```bash
     python scrapper.py auth
     ```
   * **Single Arbitrary Webpage Scrape**:
     ```bash
     python scrapper.py "https://example.com/some-page"
     ```

---

## 🎨 Document Output Style

Every `.docx` document is generated with a premium style layout:
* **Header**: Large title in modern typography (`Inter` layout).
* **Metadata Box**: Lists the **Official URL**, **Category path**, and **Tags** at the top of the document.
* **Content Flow**: Headers, paragraph text, and bullet/numbered lists are perfectly styled.
* **Screenshots**: Embedded at their exact context positions with clean italicized captions underneath.
* **Checklist**: Appended at the bottom to log your manual accessibility and accuracy reviews.
