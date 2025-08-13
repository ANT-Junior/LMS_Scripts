from dotenv import load_dotenv
import os
from pathlib import Path
import json
import re
import magic
import shutil
from collections import defaultdict
from pptx import Presentation
from pptx.exc import PackageNotFoundError
from PyPDF2 import PdfReader
from PyPDF2.errors import PdfReadError
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from docx import Document
from docx.opc.exceptions import PackageNotFoundError as DocxPackageNotFoundError
from xml.etree import ElementTree as ET


load_dotenv()

JSON_FILES_PATH = os.getenv("JSON_FILES_PATH")
STANDARD_PATH = os.getenv("STANDARD_PATH")
RESTORED_FILES_PATH = os.getenv("RESTORED_FILES_PATH")


def get_fullname(course_path):
    try:

        course_xml_path = course_path / 'course' / 'course.xml'
        if not course_xml_path.exists():
            print(f'File course.xml not found in {course_path}')

        tree = ET.parse(course_xml_path)
        root = tree.getroot()
        course_element = root

        fullname = course_element.find('fullname')
        fullname_text = fullname.text if fullname is not None else ''
        fullname_text = fullname_text.replace('"', '\\"').replace("'", "\\'")
        return fullname_text

    except Exception as e:
        print(f'An error occurred during processing the {course_path}: {e}')


def get_shortname(course_path):
    try:

        course_xml_path = course_path / 'course' / 'course.xml'
        if not course_xml_path.exists():
            print(f'File course.xml not found in {course_path}')

        tree = ET.parse(course_xml_path)
        root = tree.getroot()
        course_element = root

        fullname = course_element.find('shortname')
        fullname_text = fullname.text if fullname is not None else ''
        fullname_text = fullname_text.replace('"', '\\"').replace("'", "\\'")
        return fullname_text

    except Exception as e:
        print(f'An error occurred during processing the {course_path}: {e}')


def save_to_json(output_json_path, result):
    with open(output_json_path, 'w', encoding='utf-8') as file:
        json.dump(result, file, ensure_ascii=False, indent=4)


def get_blocks_amount_in_courses(courses_filepath=STANDARD_PATH, output_json_path=JSON_FILES_PATH + '/courses-blocks-count.json'):
    result = {}

    for course_name in os.listdir(courses_filepath):
        if course_name == 'alternative-datasource-course':
            continue
        course_path = os.path.join(courses_filepath, course_name)

        if os.path.isdir(course_path):
            sections_path = os.path.join(course_path, 'sections')

            if os.path.exists(sections_path) and os.path.isdir(sections_path):
                sections_count = sum(
                    1 for item in os.listdir(sections_path)
                    if os.path.isdir(os.path.join(sections_path, item))
                )
                result[get_fullname(Path(course_path))] = sections_count
            else:
                result[get_fullname(Path(course_path))] = 0

    result['Курс из альтернативного источника'] = 1

    save_to_json(output_json_path, result)


def analyze_backup_folders(base_path=STANDARD_PATH):
    activities_data = []
    balance_data = []

    lecture_patterns = ['glossary*', 'lesson*', 'page*', 'resource*', 'url*', 'book*']
    practice_patterns = ['assign*', 'quiz*', 'choice*', 'workshop*']
    all_patterns = lecture_patterns + practice_patterns

    for backup_name in os.listdir(base_path):
        if backup_name == 'alternative-datasource-course':
            continue

        backup_path = os.path.join(base_path, backup_name, 'activities')

        if os.path.exists(backup_path) and os.path.isdir(backup_path):
            activity_counts = {}
            lecture_total = 0
            practice_total = 0

            for pattern in all_patterns:
                matches = len([name for name in os.listdir(backup_path)
                               if re.match(pattern.replace('*', '.*'), name)])

                activity_counts[pattern.replace('*', '')] = matches

                if pattern in lecture_patterns:
                    lecture_total += matches
                else:
                    practice_total += matches

            activities_data.append({
                'id': len(activities_data) + 1,
                'fullname': get_fullname(Path(base_path, backup_name)),
                'shortname': get_shortname(Path(base_path, backup_name)),
                **activity_counts
            })
            balance_data.append({
                'id': len(balance_data) + 1,
                'fullname': get_fullname(Path(base_path, backup_name)),
                'shortname': get_shortname(Path(base_path, backup_name)),
                'lectures': lecture_total,
                'practices': practice_total
            })

    balance_data.append({
        'id': len(balance_data) + 1,
        'fullname': 'Курс из альтернативного источника',
        'shortname': 'КИАИ',
        'lectures': 14,
        'practices': 3
    })
    activities_data.append({
        'id': len(activities_data) + 1,
        'fullname': 'Курс из альтернативного источника',
        'shortname': 'КИАИ',
        'glossary': 0,
        'lesson': 0,
        'page': 9,
        'resource': 5,
        'url': 0,
        'book': 0,
        'assign': 1,
        'quiz': 2,
        'choice': 0,
        'workshop': 0
    })

    save_to_json(JSON_FILES_PATH + '/activities.json', activities_data)
    save_to_json(JSON_FILES_PATH + '/balance.json', balance_data)


def detect_file_type(file_path):
    mime = magic.Magic(mime=True)
    file_type = mime.from_file(file_path)

    mime_to_extension = {
        'image/png': '.png',
        'image/jpeg': '.jpeg',
        'image/gif': '.gif',
        'video/mp4': '.mp4',
        'application/pdf': '.pdf',
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document': '.docx',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': '.xlsx',
        'application/vnd.openxmlformats-officedocument.presentationml.presentation': '.pptx',
        'application/zip': '.zip'
    }

    return mime_to_extension.get(file_type, '')


def process_files(restored_dir=RESTORED_FILES_PATH):
    restored_dir = Path(restored_dir)

    for folder in Path(STANDARD_PATH).iterdir():
        if folder.is_dir():
            files_dir = folder / 'files'
            if files_dir.exists():
                target_dir = restored_dir / folder.name
                target_dir.mkdir(exist_ok=True)

                for root, _, files in os.walk(files_dir):
                    for file in files:
                        if '.' not in file:
                            file_path = Path(root) / file

                            extension = detect_file_type(file_path)
                            if extension:
                                new_name = f"{file}{extension}"
                                target_path = target_dir / new_name

                                shutil.copy2(file_path, target_path)
                                print(f"Copied: {file_path} -> {target_path}")
                            else:
                                print(f"Unknown file type: {file_path}")


def count_file_extensions(folder_path):
    extensions = ['.pdf', '.png', '.jpeg', '.gif', 'mp4', '.docx', '.xlsx', '.pptx']
    counts = defaultdict(int)

    for root, dirs, files in os.walk(folder_path):
        for file in files:
            _, ext = os.path.splitext(file)
            ext = ext.lower()
            if ext in extensions:
                counts[ext[1:]] += 1

    return counts


def generate_statistics(base_path=RESTORED_FILES_PATH):
    statistics = []

    if not os.path.exists(base_path):
        print(f"Error: path {base_path} does not exist")
        return statistics

    for folder_name in os.listdir(base_path):
        folder_path = os.path.join(base_path, folder_name)
        if os.path.isdir(folder_path):
            counts = count_file_extensions(folder_path)

            stat_entry = {
                'id': len(statistics) + 1,
                'fullname': get_fullname(Path(STANDARD_PATH, folder_name)),
                'shortname': get_shortname(Path(STANDARD_PATH, folder_name)),
                'pdf': counts.get('pdf', 0),
                'image': counts.get('png', 0) + counts.get('jpeg', 0) + counts.get('gif', 0),
                'mp4': counts.get('mp4', 0),
                'docx': counts.get('docx', 0),
                'xlsx': counts.get('xlsx', 0),
                'pptx': counts.get('pptx', 0)
            }

            statistics.append(stat_entry)

    statistics.append({
        'id': len(statistics) + 1,
        "fullname": "Курс из альтернативного источника",
        "shortname": "КИАИ",
        "pdf": 0,
        "image": 40,
        "mp4": 4,
        "docx": 1,
        "xlsx": 0,
        "pptx": 0
    })
    save_to_json(JSON_FILES_PATH + '/media-stat.json', statistics)


def count_slides_pptx(file_path):
    try:
        prs = Presentation(file_path)
        return len(prs.slides)
    except PackageNotFoundError:
        print(f"Error: PPTX file not found or invalid: {file_path}")
        return 0
    except Exception as e:
        print(f"Unexpected error processing PPTX file {file_path}: {str(e)}")
        return 0


def count_pages_pdf(file_path):
    try:
        with open(file_path, 'rb') as file:
            reader = PdfReader(file)
            return len(reader.pages)
    except FileNotFoundError:
        print(f"Error: PDF file not found: {file_path}")
        return 0
    except PdfReadError:
        print(f"Error: Invalid PDF file: {file_path}")
        return 0
    except Exception as e:
        print(f"Unexpected error processing PDF file {file_path}: {str(e)}")
        return 0


def count_sheets_xlsx(file_path):
    try:
        wb = load_workbook(file_path, read_only=True)
        return len(wb.sheetnames)
    except FileNotFoundError:
        print(f"Error: XLSX file not found: {file_path}")
        return 0
    except InvalidFileException:
        print(f"Error: Invalid XLSX file: {file_path}")
        return 0
    except Exception as e:
        print(f"Unexpected error processing XLSX file {file_path}: {str(e)}")
        return 0


def count_images_files(file_path):
    try:
        if not os.path.exists(file_path):
            print(f"Error: File not found: {file_path}")
            return 0
        if file_path.lower().endswith('.png') or file_path.lower().endswith('.jpeg') or file_path.lower().endswith('.gif'):
            return 1
        return 0
    except Exception as e:
        print(f"Unexpected error checking images files {file_path}: {str(e)}")
        return 0


def count_words_docx(file_path):
    try:
        doc = Document(file_path)
        return sum(len(paragraph.text.split()) for paragraph in doc.paragraphs)
    except DocxPackageNotFoundError:
        print(f"Error: DOCX file not found or invalid: {file_path}")
        return 0
    except Exception as e:
        print(f"Unexpected error processing DOCX file {file_path}: {str(e)}")
        return 0


def process_directory(base_dir=RESTORED_FILES_PATH):
    results = {}

    for dir_name in os.listdir(base_dir):
        dir_path = os.path.join(base_dir, dir_name)
        if not os.path.isdir(dir_path):
            continue

        results[dir_name] = {
            "pptx": 0,
            "pdf": 0,
            "xlsx": 0,
            "images": 0,
            "docx": 0
        }

        for root, _, files in os.walk(dir_path):
            for file in files:
                file_path = os.path.join(root, file)

                if file.lower().endswith('.pptx'):
                    results[dir_name]["pptx"] += count_slides_pptx(file_path)
                elif file.lower().endswith('.pdf'):
                    results[dir_name]["pdf"] += count_pages_pdf(file_path)
                elif file.lower().endswith('.xlsx'):
                    results[dir_name]["xlsx"] += count_sheets_xlsx(file_path)
                elif file.lower().endswith('.png') or file.lower().endswith('.jpeg') or file.lower().endswith('.gif'):
                    results[dir_name]["images"] += count_images_files(file_path)
                elif file.lower().endswith('.docx'):
                    results[dir_name]["docx"] += count_words_docx(file_path)

    output = []
    for dir_name, counts in results.items():
        output.append({
            "name": get_fullname(Path(STANDARD_PATH, dir_name)),
            "pptx": counts["pptx"],
            "pdf": counts["pdf"],
            "xlsx": counts["xlsx"],
            "images": counts["images"],
            "docx": counts["docx"]
        })

    output.append({
        "name": "Курс из альтернативного источника",
        "pptx": 0,
        "pdf": 0,
        "xlsx": 0,
        "images": 40,
        "docx": 7240
    })

    save_to_json(JSON_FILES_PATH + '/files-counts.json', output)


def check_docx_content_for_rpd(docx_path):
    try:
        document = Document(docx_path)
        content = []
        paragraphs_per_page = 80  # Ориентировочное количество абзацев на одной странице
        paragraph_count = 0

        for para in document.paragraphs[:paragraphs_per_page]:
            content.append(para.text.strip())
            paragraph_count += 1

        tables_per_page = 10  # Ориентировочное количество таблиц на одной странице
        table_count = 0

        for table in document.tables[:tables_per_page]:
            for row in table.rows:
                for cell in row.cells:
                    content.extend(cell.text.strip().split('\n'))
            table_count += 1

        combined_text = '\n'.join(content).lower()
        if "рабочая программа дисциплины" in combined_text:
            return True
    except Exception as e:
        print(f"Error occurred while processing {docx_path}: {e}")
    return False


def check_pdf_content_for_rpd(pdf_path):
    with open(pdf_path, 'rb') as pdf_file:
        reader = PdfReader(pdf_file)
        page = reader.pages[0]
        text = page.extract_text().lower() if len(reader.pages) > 0 else ""
        if "рабочая программа дисциплины" in text:
            return True
    return False


def get_rpd_file(course_fullname, archive_path):
    filename_with_ext = os.path.basename(archive_path)
    filename = os.path.splitext(filename_with_ext)[0]
    target_dir = os.path.join(RESTORED_FILES_PATH, filename)

    for ext in ['.docx', '.pdf']:
        files = list(Path(target_dir).glob('*' + ext))

        for file in files:
            full_path = str(file.absolute())
            result = False
            if ext == ".docx":
                result = check_docx_content_for_rpd(full_path)
            elif ext == ".pdf":
                result = check_pdf_content_for_rpd(full_path)

            if result:
                return {
                    "fullname": course_fullname,
                    "archive_path": archive_path,
                    "file_path": full_path
                }

    return {"fullname": course_fullname, "archive_path": archive_path, "file_path": None}


def get_course_summary(course_dir):
    course_xml_path = os.path.join(course_dir, "course", "course.xml")
    if not os.path.exists(course_xml_path):
        return ""

    try:
        tree = ET.parse(course_xml_path)
        summary = tree.getroot().find('summary')
        return "Аннотация курса:\n" + summary.text.strip() + "\n\n" if summary is not None else ""
    except Exception as e:
        print(f"Error while reading course.xml: {e}")
        return ""


def get_section_summary(section_xml_path, section_num):
    if not os.path.exists(section_xml_path):
        return ""

    try:
        tree = ET.parse(section_xml_path)
        summary = tree.getroot().find('summary')
        return f"Блок {section_num}. Аннотация:\n" + summary.text.strip() + "\n\n" if summary is not None else ""
    except Exception as e:
        print(f"Error while reading section.xml: {e}")
        return ""


def get_page_content(page_xml_path, page_num):
    if not os.path.exists(page_xml_path):
        return ""

    try:
        tree = ET.parse(page_xml_path)
        content = tree.getroot().find('page').find('content')
        print(tree.getroot())
        print(content)
        return f"Страница {page_num}:\n" + content.text.strip() + "\n\n" if content is not None else ""
    except Exception as e:
        print(f"Error while reading page.xml: {e}")
        return ""


def process_section_sequence(activities_dir, sequence_str):
    content = ""
    if not sequence_str:
        return content

    page_ids = [pid.strip() for pid in sequence_str.split(',') if pid.strip()]
    for i, page_id in enumerate(page_ids, 1):
        page_dir = os.path.join(activities_dir, f"page_{page_id}")
        page_xml_path = os.path.join(page_dir, "page.xml")
        content += get_page_content(page_xml_path, i)

    return content


def process_section(section_dir, activities_dir, section_num):
    section_xml_path = os.path.join(section_dir, "section.xml")
    content = get_section_summary(section_xml_path, section_num)

    try:
        tree = ET.parse(section_xml_path)
        sequence = tree.getroot().find('sequence')
        if sequence is not None and sequence.text:
            content += process_section_sequence(activities_dir, sequence.text)
    except Exception as e:
        print(f"Error during processing sequence of section {section_num}: {e}")

    return content


def get_course_content(course_fullname, archive_path):
    filename_with_ext = os.path.basename(archive_path)
    filename = os.path.splitext(filename_with_ext)[0]
    target_dir = os.path.join(STANDARD_PATH, filename)

    content = get_course_summary(target_dir)

    sections_dir = os.path.join(target_dir, "sections")
    activities_dir = os.path.join(target_dir, "activities")

    if os.path.exists(sections_dir):
        section_folders = sorted(
            [f for f in os.listdir(sections_dir) if f.startswith("section_")],
            key=lambda x: int(x.split('_')[1])
        )

        for i, section_folder in enumerate(section_folders, 1):
            section_dir = os.path.join(sections_dir, section_folder)
            content += process_section(section_dir, activities_dir, i)

    return {"fullname": course_fullname, "archive_path": archive_path, "content": json.dumps(content.strip(), ensure_ascii=False)}


if __name__ == '__main__':
    print("parser.py")
    # get_course_content("Финансовый инжиниринг", "/media/backup-moodle2-course-1059-финансовый_инжиниринг-20250724-0703-nu.tar")
    # get_blocks_amount_in_courses()
    # analyze_backup_folders()
    # process_files()
    # generate_statistics()
    # process_directory()
