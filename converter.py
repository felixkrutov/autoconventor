import docx
import os
import re
import shutil

INPUT_FILENAME = 'rinnar-contents.docx'
OUTPUT_DIRECTORY = 'html_articles'
ARTICLE_MARKER = '@@@'

def create_safe_filename(title, existing_files):
    base_name = title.lower().strip()
    base_name = re.sub(r'[\s\W_]+', '-', base_name)
    base_name = re.sub(r'^-+|-+$', '', base_name)
    base_name = base_name[:100]
    
    filename = f"{base_name}.html"
    counter = 1
    while filename in existing_files:
        filename = f"{base_name}-{counter}.html"
        counter += 1
    existing_files.add(filename)
    return filename

def get_run_html(run):
    text = run.text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
    if run.bold:
        text = f'<strong>{text}</strong>'
    if run.italic:
        text = f'<em>{text}</em>'
    if run.underline:
        text = f'<u>{text}</u>'
    if run.font.strike:
        text = f'<del>{text}</del>'
    if run.font.superscript:
        text = f'<sup>{text}</sup>'
    if run.font.subscript:
        text = f'<sub>{text}</sub>'
    return text

def analyze_paragraph(p):
    paragraph_text = p.text.strip()
    indent = p.paragraph_format.left_indent or 0

    if not paragraph_text:
        if any('_' in run.text for run in p.runs) and len(paragraph_text.replace('_', '')) < 5:
            return "hr", "<hr>", indent
        return "empty", "", indent

    full_content_html = "".join([get_run_html(run) for run in p.runs])

    if paragraph_text.startswith('•') or (p.style and 'List' in p.style.name):
        item_html = re.sub(r'^\s*(<strong>)?\s*•\s*(</strong>)?', '', full_content_html, 1).strip()
        return "list_item", f'<li>{item_html}</li>', indent

    if re.match(r'^Step \d+:', paragraph_text):
        return "h2", f'<h2>{full_content_html}</h2>', indent

    is_fully_bold = all(r.font.bold or not r.text.strip() for r in p.runs)
    if is_fully_bold and paragraph_text:
        return "h3", f'<h3>{full_content_html}</h3>', indent
    
    return "p", f'<p>{full_content_html}</p>', indent

def close_lists(current_level, target_level, lines):
    while current_level > target_level:
        lines.append('</ul>')
        current_level -= 1
    return current_level

def save_article(title, lines, list_level, saved_filenames_set):
    if not title or not lines:
        return 0
    
    list_level = close_lists(list_level, 0, lines)

    filename = create_safe_filename(title, saved_filenames_set)
    filepath = os.path.join(OUTPUT_DIRECTORY, filename)
    
    final_html_content = '\n'.join(lines)

    with open(filepath, 'w', encoding='utf-8') as f:
        f.write(final_html_content)
    
    print(f"  Saved: {filename}")
    return 1

def main():
    if not os.path.exists(INPUT_FILENAME):
        print(f"Error: Input file '{INPUT_FILENAME}' not found.")
        return

    if os.path.exists(OUTPUT_DIRECTORY):
        shutil.rmtree(OUTPUT_DIRECTORY)
    os.makedirs(OUTPUT_DIRECTORY)

    print(f"Processing '{INPUT_FILENAME}' using '{ARTICLE_MARKER}' markers...")
    doc = docx.Document(INPUT_FILENAME)
    
    current_article_lines = []
    current_article_title = None
    article_count = 0
    saved_filenames = set()
    
    list_level = 0
    indent_map = {}

    for paragraph in doc.paragraphs:
        paragraph_text_stripped = paragraph.text.strip()
        
        if paragraph_text_stripped.startswith(ARTICLE_MARKER):
            article_count += save_article(current_article_title, current_article_lines, list_level, saved_filenames)
            
            current_article_title = paragraph_text_stripped.replace(ARTICLE_MARKER, '', 1).strip()
            current_article_lines = []
            list_level = 0
            indent_map = {}
        
        elif current_article_title:
            p_type, html_content, indent_val = analyze_paragraph(paragraph)
            
            if p_type == "list_item":
                if indent_val not in indent_map:
                    new_level = max(indent_map.values() or [0]) + 1
                    indent_map[indent_val] = new_level
                
                target_level = indent_map[indent_val]

                if target_level > list_level:
                    current_article_lines.append('<ul>')
                    list_level += 1
                elif target_level < list_level:
                    list_level = close_lists(list_level, target_level, current_article_lines)

                current_article_lines.append(html_content)
            
            elif p_type not in ["empty"]:
                list_level = close_lists(list_level, 0, current_article_lines)
                indent_map = {}
                current_article_lines.append(html_content)

    article_count += save_article(current_article_title, current_article_lines, list_level, saved_filenames)

    print(f"\nProcess finished. Total articles created: {article_count}")

if __name__ == "__main__":
    main()
