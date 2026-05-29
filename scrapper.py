import os
import re
import sys
import base64
import time
import urllib.parse
from playwright.sync_api import sync_playwright
import docx
from docx import Document
from docx.shared import Pt, Inches
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# Standard UTF-8 safe print for Windows console
def safe_print(msg):
    sys.stdout.buffer.write((msg + '\n').encode('utf-8', errors='ignore'))

def clean_filename(filename):
    # Remove invalid characters for Windows filenames
    return re.sub(r'[\\/*?:"<>|]', "", filename).strip()

def add_hyperlink(paragraph, url, text, color="0000FF", underline=True):
    """Adds a clickable hyperlink to a Word paragraph."""
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)

    new_run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')

    if color:
        c = OxmlElement('w:color')
        c.set(qn('w:val'), color)
        rPr.append(c)

    if underline:
        u = OxmlElement('w:u')
        u.set(qn('w:val'), 'single')
        rPr.append(u)

    new_run.append(rPr)
    text_node = OxmlElement('w:t')
    text_node.text = text
    new_run.append(text_node)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)
    return hyperlink

def scrape_kb(mode="public"):
    search_url = "https://services.smsu.edu/TDClient/180/Portal/KB/Search"
    output_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "scraped_articles")
    
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
        
    safe_print(f"=== SMSU Knowledge Base Scraper ===")
    safe_print(f"Mode: {mode.upper()}")
    safe_print(f"Output Directory: {output_dir}\n")
    
    article_urls = []
    
    with sync_playwright() as p:
        if mode == "auth":
            safe_print("Launching Chromium browser in HEADED mode for user authentication...")
            # Headed mode with a persistent context to preserve login state/cookies
            user_data_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "browser_session")
            context = p.chromium.launch_persistent_context(
                user_data_dir=user_data_dir,
                headless=False,
                viewport={"width": 1280, "height": 800}
            )
            page = context.pages[0] if context.pages else context.new_page()
        else:
            safe_print("Launching Chromium browser in HEADLESS mode (public scrape)...")
            browser = p.chromium.launch(headless=True)
            page = browser.new_page()
            
        safe_print(f"Navigating to {search_url}...")
        page.goto(search_url, timeout=30000)
        
        if mode == "auth":
            print("\n" + "="*80)
            print("🔑 ACTION REQUIRED: PLEASE SIGN IN TO THE SMSU HELP DESK CLIENT PORTAL 🔑")
            print("="*80)
            print("1. In the opened browser, click 'Sign In' in the top-right corner.")
            print("2. Log in using your SMSU StarID and complete the Microsoft MFA authentication.")
            print("3. Once logged in, go back to the Search page or refresh.")
            print("4. Clear the search text box and click the 'Search' button to list all articles.")
            print("5. Verify that it says '121 articles found' or displays multiple pages of results.")
            print("6. Return to this terminal and press [ENTER] to start crawling!")
            print("="*80 + "\n")
            input("Press [ENTER] after logging in and loading the article list...")
        else:
            # For public mode, just trigger the search immediately
            safe_print("Triggering search with empty text to list public articles...")
            search_btn = page.locator("#ctl00_ctl00_cpContent_cpContent_btnSearch")
            if search_btn.count() > 0:
                search_btn.click()
            else:
                page.locator("input[type='submit']").first.click()
            page.wait_for_timeout(3000)
            
        # Scan search results and paginate to collect all article URLs
        page_num = 1
        while True:
            safe_print(f"Scanning Page {page_num}...")
            
            links = page.locator("a").all()
            page_articles = 0
            for link in links:
                try:
                    href = link.get_attribute("href")
                    if not href:
                        continue
                        
                    full_url = urllib.parse.urljoin(page.url, href)
                    if "ArticleDet" in full_url or "Article/" in full_url:
                        # Standardize URL
                        clean_url = full_url.split('#')[0]
                        if "ArticleDet" in full_url:
                            parsed_url = urllib.parse.urlparse(full_url)
                            params = urllib.parse.parse_qs(parsed_url.query)
                            art_id = params.get("ID") or params.get("id")
                            if art_id:
                                clean_url = f"https://services.smsu.edu/TDClient/180/Portal/KB/ArticleDet?ID={art_id[0]}"
                        else:
                            clean_url = clean_url.split('?')[0]
                            
                        if clean_url not in article_urls:
                            article_urls.append(clean_url)
                            page_articles += 1
                except Exception:
                    continue
                    
            safe_print(f" -> Found {page_articles} new articles. Total collected: {len(article_urls)}")
            
            # Locate "Next" pagination button
            next_btn = page.locator("a:has-text('Next'), a[id*='lnkNext']")
            active_next = None
            if next_btn.count() > 0:
                for idx in range(next_btn.count()):
                    btn = next_btn.nth(idx)
                    if btn.is_visible():
                        active_next = btn
                        break
                        
            if active_next:
                safe_print(f"Navigating to page {page_num + 1}...")
                try:
                    with page.expect_navigation(timeout=10000):
                        active_next.click()
                except Exception:
                    page.wait_for_timeout(3000)
                page_num += 1
            else:
                safe_print("No more pages available. Scan complete.")
                break
                
        safe_print(f"\n🎉 Scanning finished! Found {len(article_urls)} total unique articles.")
        
        # Phase 2: Scrape content for each article and generate Word documents
        safe_print("\n--- Starting Article Conversion to Microsoft Word Documents ---")
        
        success_count = 0
        for idx, article_url in enumerate(article_urls, 1):
            try:
                safe_print(f"[{idx}/{len(article_urls)}] Fetching: {article_url}")
                page.goto(article_url, timeout=20000)
                page.wait_for_selector("h1", timeout=10000)
                
                # Extract basic page details
                title = page.locator("h1").inner_text().strip()
                
                # Breadcrumbs
                breadcrumbs = []
                bc_elements = page.locator(".breadcrumb li").all()
                for bc in bc_elements:
                    breadcrumbs.append(bc.inner_text().strip())
                breadcrumb_path = " > ".join(breadcrumbs) if breadcrumbs else "Knowledge Base"
                
                # Tags
                tags = ""
                tags_elem = page.locator("#ctl00_ctl00_cpContent_cpContent_divTags")
                if tags_elem.count() > 0:
                    tags = tags_elem.inner_text().replace("Tags", "").strip()
                    tags = ", ".join([t.strip() for t in tags.split() if t.strip()])
                    
                # Run DOM traversal DFS inside the browser to parse element blocks
                blocks = page.evaluate("""() => {
                    const root = document.querySelector("#ctl00_ctl00_cpContent_cpContent_divBody");
                    if (!root) return [];
                    
                    const blocks = [];
                    
                    function dfs(node) {
                        if (!node) return;
                        
                        const tagName = node.tagName;
                        
                        if (tagName === 'IMG') {
                            blocks.push({
                                type: 'image',
                                src: node.src,
                                alt: node.alt || 'Screenshot'
                            });
                            return;
                        }
                        
                        if (['H1', 'H2', 'H3', 'H4', 'H5', 'H6'].includes(tagName)) {
                            blocks.push({
                                type: 'heading',
                                level: parseInt(tagName[1]),
                                text: node.innerText.trim()
                            });
                            return;
                        }
                        
                        if (tagName === 'LI') {
                            const clone = node.cloneNode(true);
                            const nestedImgs = clone.querySelectorAll('img');
                            nestedImgs.forEach(img => img.remove());
                            const txt = clone.innerText.trim();
                            
                            if (txt) {
                                const parentTag = (node.parentElement && node.parentElement.tagName === 'OL') ? 'ol' : 'ul';
                                blocks.push({
                                    type: 'list-item',
                                    list_type: parentTag,
                                    text: txt
                                });
                            }
                            
                            for (let child of node.childNodes) {
                                if (child.nodeType === Node.ELEMENT_NODE) {
                                    dfs(child);
                                }
                            }
                            return;
                        }
                        
                        if (['P', 'DIV', 'SPAN'].includes(tagName)) {
                            const hasNestedBlock = node.querySelector('p, h1, h2, h3, h4, h5, h6, ul, ol, li, img');
                            if (!hasNestedBlock) {
                                const txt = node.innerText.trim();
                                if (txt) {
                                    blocks.push({
                                        type: 'paragraph',
                                        text: txt
                                    });
                                }
                                return;
                            }
                        }
                        
                        for (let child of node.childNodes) {
                            if (child.nodeType === Node.ELEMENT_NODE) {
                                dfs(child);
                            } else if (child.nodeType === Node.TEXT_NODE) {
                                const txt = child.textContent.trim();
                                if (txt && node === root) {
                                    blocks.push({
                                        type: 'paragraph',
                                        text: txt
                                    });
                                }
                            }
                        }
                    }
                    
                    dfs(root);
                    return blocks;
                }""")
                
                if not blocks:
                    safe_print("  ⚠️ No content body blocks found. Skipping.")
                    continue
                    
                # Create and Style Word Document
                doc = Document()
                
                h1 = doc.add_heading(title, level=1)
                h1.runs[0].font.name = 'Inter'
                h1.runs[0].font.size = Pt(20)
                h1.runs[0].font.bold = True
                
                # Metadata section
                p_meta = doc.add_paragraph()
                p_meta.paragraph_format.space_before = Pt(12)
                p_meta.paragraph_format.space_after = Pt(18)
                
                run_url_lbl = p_meta.add_run("Official URL: ")
                run_url_lbl.bold = True
                run_url_lbl.font.size = Pt(10)
                add_hyperlink(p_meta, article_url, article_url)
                
                p_meta.add_run("\n")
                run_cat = p_meta.add_run("Category: ")
                run_cat.bold = True
                run_cat.font.size = Pt(10)
                p_meta.add_run(breadcrumb_path)
                
                p_meta.add_run("\n")
                run_tags = p_meta.add_run("Tags: ")
                run_tags.bold = True
                run_tags.font.size = Pt(10)
                p_meta.add_run(tags if tags else "None")
                
                doc.add_paragraph("_____________________________________________________\n")
                
                # Ingest parsed blocks
                image_index = 1
                for block in blocks:
                    b_type = block.get('type')
                    
                    if b_type == 'heading':
                        h = doc.add_heading(block['text'], level=block.get('level', 2))
                        h.runs[0].font.name = 'Inter'
                        h.runs[0].font.size = Pt(14 if block.get('level', 2) == 2 else 12)
                        h.runs[0].font.bold = True
                        
                    elif b_type == 'paragraph':
                        p = doc.add_paragraph(block['text'])
                        p.paragraph_format.line_spacing = 1.15
                        p.paragraph_format.space_after = Pt(6)
                        
                    elif b_type == 'list-item':
                        style = 'List Number' if block.get('list_type') == 'ol' else 'List Bullet'
                        p = doc.add_paragraph(block['text'], style=style)
                        p.paragraph_format.line_spacing = 1.15
                        p.paragraph_format.space_after = Pt(4)
                        
                    elif b_type == 'image':
                        img_src = block.get('src')
                        alt_text = block.get('alt', 'Screenshot')
                        safe_src_print = img_src[:60].encode('ascii', errors='ignore').decode('ascii')
                        safe_print(f"   * Downloading screenshot {image_index}: {safe_src_print}...")
                        try:
                            # Fetch base64 data inside browser to bypass session barriers
                            base64_data = page.evaluate("""async (src) => {
                                try {
                                    const response = await fetch(src);
                                    if (!response.ok) return null;
                                    const blob = await response.blob();
                                    return new Promise((resolve) => {
                                        const reader = new FileReader();
                                        reader.onloadend = () => resolve(reader.result);
                                        reader.readAsDataURL(blob);
                                    });
                                } catch(e) {
                                    return null;
                                }
                            }""", img_src)
                            
                            if not base64_data or "," not in base64_data:
                                raise ValueError("Invalid image base64 data returned")
                                
                            # Convert Base64 back to binary
                            header, encoded = base64_data.split(",", 1)
                            image_bytes = base64.b64decode(encoded)
                            
                            # Save temp image
                            temp_img_path = f"_temp_scrapper_{image_index}.png"
                            with open(temp_img_path, "wb") as f_img:
                                f_img.write(image_bytes)
                                
                            # Insert image
                            p_img = doc.add_paragraph()
                            p_img.paragraph_format.space_before = Pt(8)
                            p_img.paragraph_format.space_after = Pt(4)
                            run_img = p_img.add_run()
                            run_img.add_picture(temp_img_path, width=Inches(5.5))
                            
                            # Captioned accessibility alt-text
                            p_caption = doc.add_paragraph()
                            p_caption.paragraph_format.space_after = Pt(12)
                            run_caption = p_caption.add_run(f"Figure {image_index}: {alt_text}")
                            run_caption.font.size = Pt(9.5)
                            run_caption.italic = True
                            run_caption.font.color.rgb = docx.shared.RGBColor(100, 100, 100)
                            
                            # Remove temp file
                            if os.path.exists(temp_img_path):
                                os.remove(temp_img_path)
                                
                            image_index += 1
                        except Exception as img_err:
                            safe_print(f"   ⚠️ Screenshot download failed: {img_err}")
                            p_err = doc.add_paragraph()
                            run_err = p_err.add_run(f"[Screenshot Attachment Link: {img_src}]")
                            run_err.bold = True
                            run_err.font.color.rgb = docx.shared.RGBColor(200, 0, 0)
                            
                # Accessibility Checklist
                doc.add_paragraph("\n\nAccessibility Review & Update Log:")
                doc.add_paragraph("- [ ] Content accuracy verified\n- [ ] Color contrast checked\n- [x] Image alt-text verified (screenshots auto-captioned)\n- [ ] Document structure and headings structured")
                
                # Save Docx
                safe_title = clean_filename(title)
                if len(safe_title) > 80:
                    safe_title = safe_title[:80]
                    
                file_name = f"{safe_title}.docx"
                file_path = os.path.join(output_dir, file_name)
                
                # Overwrite/rename logic
                counter = 1
                while os.path.exists(file_path):
                    file_name = f"{safe_title}_{counter}.docx"
                    file_path = os.path.join(output_dir, file_name)
                    counter += 1
                    
                doc.save(file_path)
                success_count += 1
                safe_print(f"  ✅ Converted successfully! Saved as '{file_name}'")
                
            except Exception as e:
                safe_print(f"  ❌ Error processing article: {e}")
                
        # Close browser
        if mode == "auth":
            context.close()
        else:
            browser.close()
            
    print(f"\nCompleted! Scraped and converted {success_count} / {len(article_urls)} articles in: {output_dir}")

def scrape_single_url(url):
    output_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "scraped_articles")
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
        
    safe_print(f"=== Single Webpage Scraper ===")
    safe_print(f"URL: {url}")
    safe_print(f"Output Directory: {output_dir}\n")
    
    with sync_playwright() as p:
        safe_print("Launching Chromium browser in HEADLESS mode...")
        browser = p.chromium.launch(headless=True)
        page = browser.new_page()
        
        try:
            safe_print(f"Navigating to {url}...")
            page.goto(url, timeout=30000)
            page.wait_for_load_state("networkidle", timeout=10000)
            
            # Fetch Page Title
            title = page.title().strip()
            if not title:
                title = "Scraped_Webpage"
                
            safe_print(f"Successfully loaded! Page Title: '{title}'")
            
            # Run DOM DFS search with universal main container selectors
            blocks = page.evaluate("""() => {
                const selectors = [
                    "#ctl00_ctl00_cpContent_cpContent_divBody",
                    "article",
                    "main",
                    "[role='main']",
                    "#content",
                    ".content"
                ];
                let root = null;
                for (let sel of selectors) {
                    const el = document.querySelector(sel);
                    if (el && el.innerText.trim().length > 200) {
                        root = el;
                        break;
                    }
                }
                if (!root) root = document.body;
                
                const blocks = [];
                
                function dfs(node) {
                    if (!node) return;
                    
                    const tagName = node.tagName;
                    
                    // Handle images
                    if (tagName === 'IMG') {
                        blocks.push({
                            type: 'image',
                            src: node.src,
                            alt: node.alt || 'Web Image'
                        });
                        return;
                    }
                    
                    // Handle headings
                    if (['H1', 'H2', 'H3', 'H4', 'H5', 'H6'].includes(tagName)) {
                        blocks.push({
                            type: 'heading',
                            level: parseInt(tagName[1]),
                            text: node.innerText.trim()
                        });
                        return;
                    }
                    
                    // Handle individual list items
                    if (tagName === 'LI') {
                        const clone = node.cloneNode(true);
                        const nestedImgs = clone.querySelectorAll('img');
                        nestedImgs.forEach(img => img.remove());
                        const txt = clone.innerText.trim();
                        
                        if (txt) {
                            const parentTag = (node.parentElement && node.parentElement.tagName === 'OL') ? 'ol' : 'ul';
                            blocks.push({
                                type: 'list-item',
                                list_type: parentTag,
                                text: txt
                            });
                        }
                        
                        for (let child of node.childNodes) {
                            if (child.nodeType === Node.ELEMENT_NODE) {
                                dfs(child);
                            }
                        }
                        return;
                    }
                    
                    // For paragraph or basic elements, check if they have block children
                    if (['P', 'DIV', 'SPAN'].includes(tagName)) {
                        const hasNestedBlock = node.querySelector('p, h1, h2, h3, h4, h5, h6, ul, ol, li, img');
                        if (!hasNestedBlock) {
                            const txt = node.innerText.trim();
                            if (txt) {
                                blocks.push({
                                    type: 'paragraph',
                                    text: txt
                                });
                            }
                            return;
                        }
                    }
                    
                    // Traverse children
                    for (let child of node.childNodes) {
                        if (child.nodeType === Node.ELEMENT_NODE) {
                            dfs(child);
                        } else if (child.nodeType === Node.TEXT_NODE) {
                            const txt = child.textContent.trim();
                            if (txt && node === root) {
                                blocks.push({
                                    type: 'paragraph',
                                    text: txt
                                });
                            }
                        }
                    }
                }
                
                dfs(root);
                return blocks;
            }""")
            
            if not blocks:
                safe_print("❌ No contents could be extracted from this webpage.")
                browser.close()
                return
                
            safe_print(f"Extracted {len(blocks)} element blocks. Compiling Word document...")
            
            # Create Word Document
            doc = Document()
            
            h_title = doc.add_heading(title, level=1)
            h_title.runs[0].font.name = 'Inter'
            h_title.runs[0].font.size = Pt(20)
            h_title.runs[0].font.bold = True
            
            # Metadata Section
            p_meta = doc.add_paragraph()
            p_meta.paragraph_format.space_before = Pt(12)
            p_meta.paragraph_format.space_after = Pt(18)
            
            run_url_lbl = p_meta.add_run("Source URL: ")
            run_url_lbl.bold = True
            run_url_lbl.font.size = Pt(10)
            add_hyperlink(p_meta, url, url)
            
            doc.add_paragraph("_____________________________________________________\n")
            
            image_index = 1
            for block in blocks:
                b_type = block.get('type')
                
                if b_type == 'heading':
                    h = doc.add_heading(block['text'], level=block.get('level', 2))
                    h.runs[0].font.name = 'Inter'
                    h.runs[0].font.size = Pt(14 if block.get('level', 2) == 2 else 12)
                    h.runs[0].font.bold = True
                    
                elif b_type == 'paragraph':
                    p = doc.add_paragraph(block['text'])
                    p.paragraph_format.line_spacing = 1.15
                    p.paragraph_format.space_after = Pt(6)
                    
                elif b_type == 'list-item':
                    style = 'List Number' if block.get('list_type') == 'ol' else 'List Bullet'
                    p = doc.add_paragraph(block['text'], style=style)
                    p.paragraph_format.line_spacing = 1.15
                    p.paragraph_format.space_after = Pt(4)
                    
                elif b_type == 'image':
                    img_src = block.get('src')
                    alt_text = block.get('alt', 'Web Image')
                    
                    # Resolve relative URLs
                    if not img_src.startswith('http') and not img_src.startswith('data:'):
                        img_src = urllib.parse.urljoin(url, img_src)
                        
                    safe_src_print = img_src[:60].encode('ascii', errors='ignore').decode('ascii')
                    safe_print(f"   * Downloading image {image_index}: {safe_src_print}...")
                    
                    try:
                        # Extract Base64 in browser
                        base64_data = page.evaluate("""async (src) => {
                            try {
                                const response = await fetch(src);
                                if (!response.ok) return null;
                                const blob = await response.blob();
                                return new Promise((resolve) => {
                                    const reader = new FileReader();
                                    reader.onloadend = () => resolve(reader.result);
                                    reader.readAsDataURL(blob);
                                });
                            } catch(e) {
                                return null;
                            }
                        }""", img_src)
                        
                        if not base64_data or "," not in base64_data:
                            raise ValueError("Invalid base64 data returned")
                            
                        header, encoded = base64_data.split(",", 1)
                        image_bytes = base64.b64decode(encoded)
                        
                        temp_path = f"_temp_web_img_{image_index}.png"
                        with open(temp_path, "wb") as f_img:
                            f_img.write(image_bytes)
                            
                        # Insert image
                        p_img = doc.add_paragraph()
                        p_img.paragraph_format.space_before = Pt(8)
                        p_img.paragraph_format.space_after = Pt(4)
                        p_img.add_run().add_picture(temp_path, width=Inches(5.5))
                        
                        # Caption
                        p_caption = doc.add_paragraph()
                        p_caption.paragraph_format.space_after = Pt(12)
                        run_caption = p_caption.add_run(f"Figure {image_index}: {alt_text}")
                        run_caption.font.size = Pt(9.5)
                        run_caption.italic = True
                        run_caption.font.color.rgb = docx.shared.RGBColor(100, 100, 100)
                        
                        if os.path.exists(temp_path):
                            os.remove(temp_path)
                        image_index += 1
                    except Exception as img_err:
                        safe_print(f"   ⚠️ Image download skipped: {img_err}")
                        p_err = doc.add_paragraph()
                        run_err = p_err.add_run(f"[Image Link: {img_src}]")
                        run_err.bold = True
                        run_err.font.color.rgb = docx.shared.RGBColor(200, 0, 0)
            
            # Save Docx
            safe_title = clean_filename(title)
            if len(safe_title) > 80:
                safe_title = safe_title[:80]
            file_name = f"{safe_title}.docx"
            file_path = os.path.join(output_dir, file_name)
            
            counter = 1
            while os.path.exists(file_path):
                file_name = f"{safe_title}_{counter}.docx"
                file_path = os.path.join(output_dir, file_name)
                counter += 1
                
            doc.save(file_path)
            safe_print(f"\n🎉 Successfully scraped and converted webpage!")
            safe_print(f"Saved Document: '{file_name}' inside: {output_dir}")
            
        except Exception as e:
            safe_print(f"❌ Error scraping webpage: {e}")
        finally:
            browser.close()

if __name__ == "__main__":
    if len(sys.argv) > 1:
        arg = sys.argv[1].strip()
        if arg.startswith("http://") or arg.startswith("https://"):
            scrape_single_url(arg)
        elif arg.lower() in ["auth", "login"]:
            scrape_kb("auth")
        else:
            scrape_kb("public")
    else:
        scrape_kb("public")
