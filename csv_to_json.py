import csv
import json
import os
import re
import sys
from typing import List, Tuple

try:
    from openpyxl import load_workbook
    XLSX_SUPPORTED = True
except ImportError:
    XLSX_SUPPORTED = False


def validate_br_tags(value: str) -> List[str]:
    """
    br 태그가 <br></br> 형식인지 검사합니다.
    잘못된 형식: <br>, </br>, <br/>, <br >
    """
    errors = []

    # 올바른 <br></br> 패턴을 임시로 치환
    temp_value = re.sub(r'<br></br>', '{{VALID_BR}}', value)

    # 남아있는 br 관련 태그가 있으면 에러
    invalid_br_patterns = [
        (r'<br\s*/?>', '<br> 또는 <br/> 발견'),
        (r'</br>', '</br> 단독 사용 발견'),
        (r'<br>[^<]*</br>', '<br>text</br> 형식 발견'),
    ]

    for pattern, msg in invalid_br_patterns:
        if re.search(pattern, temp_value, re.IGNORECASE):
            errors.append(f"잘못된 br 태그: {msg} (올바른 형식: <br></br>)")

    return errors


def validate_tag_pairs(value: str) -> List[str]:
    """
    HTML 태그(<strong>, <em> 등)가 올바르게 열리고 닫히는지 검사합니다.
    """
    errors = []

    # 태그 추출 (br 태그 제외)
    tag_pattern = r'<(/?)(\w+)(?:\s[^>]*)?>'
    tags = re.findall(tag_pattern, value)

    stack = []
    for is_closing, tag_name in tags:
        tag_lower = tag_name.lower()

        # br 태그는 별도 검사하므로 스킵
        if tag_lower == 'br':
            continue

        if is_closing == '':  # 여는 태그
            stack.append(tag_lower)
        else:  # 닫는 태그
            if not stack:
                errors.append(f"닫는 태그 </{tag_name}>에 대응하는 여는 태그가 없습니다")
            elif stack[-1] != tag_lower:
                errors.append(f"태그 순서 불일치: <{stack[-1]}>가 열렸는데 </{tag_name}>로 닫힘")
            else:
                stack.pop()

    for unclosed in stack:
        errors.append(f"태그 <{unclosed}>가 닫히지 않았습니다")

    return errors


def validate_braces_web(value: str) -> List[str]:
    """
    web 모드: {variable} 형식의 중괄호가 올바르게 열리고 닫히는지 검사합니다.
    """
    errors = []

    depth = 0
    for i, char in enumerate(value):
        if char == '{':
            depth += 1
        elif char == '}':
            depth -= 1
            if depth < 0:
                errors.append(f"닫는 중괄호 '}}' 에 대응하는 여는 중괄호가 없습니다 (위치: {i+1})")
                depth = 0

    if depth > 0:
        errors.append(f"열린 중괄호 '{{' 가 {depth}개 닫히지 않았습니다")

    return errors


def validate_braces_app(value: str) -> List[str]:
    """
    app 모드: {{variable}} 형식만 허용합니다.
    단일 중괄호 {} 형식은 에러입니다.
    """
    errors = []

    i = 0
    depth = 0
    while i < len(value):
        if i + 1 < len(value) and value[i:i+2] == '{{':
            depth += 1
            i += 2
        elif i + 1 < len(value) and value[i:i+2] == '}}':
            depth -= 1
            if depth < 0:
                errors.append("닫는 이중 중괄호 '}}' 에 대응하는 여는 중괄호가 없습니다")
                depth = 0
            i += 2
        elif value[i] == '{':
            errors.append(f"단일 중괄호 '{{' 발견 (위치: {i+1}) - app 모드에서는 '{{{{' 형식만 허용됩니다")
            i += 1
        elif value[i] == '}':
            errors.append(f"단일 중괄호 '}}' 발견 (위치: {i+1}) - app 모드에서는 '}}}}' 형식만 허용됩니다")
            i += 1
        else:
            i += 1

    if depth > 0:
        errors.append(f"열린 이중 중괄호 '{{{{' 가 {depth}개 닫히지 않았습니다")

    return errors


def validate_braces(value: str, mode: str = "web") -> List[str]:
    """
    중괄호 유효성 검사를 수행합니다.
    mode: "web" - {variable} 형식 허용
    mode: "app" - {{variable}} 형식만 허용
    """
    if mode == "app":
        return validate_braces_app(value)
    else:
        return validate_braces_web(value)


def validate_cell(value: str, row_num: int, col_num: int, col_name: str, mode: str = "web") -> List[str]:
    """
    셀 값에 대한 모든 유효성 검사를 수행합니다.
    mode: "web" - {variable} 형식 허용
    mode: "app" - {{variable}} 형식만 허용
    """
    if not value or not value.strip():
        return []

    all_errors = []
    location = f"[{row_num}행, {col_num}열 ({col_name})]"

    # 1. br 태그 검사
    br_errors = validate_br_tags(value)
    for err in br_errors:
        all_errors.append(f"{location} {err}")

    # 2. HTML 태그 쌍 검사
    tag_errors = validate_tag_pairs(value)
    for err in tag_errors:
        all_errors.append(f"{location} {err}")

    # 3. 중괄호 검사
    brace_errors = validate_braces(value, mode)
    for err in brace_errors:
        all_errors.append(f"{location} {err}")

    return all_errors


def read_file_rows(file_path: str) -> List[List[str]]:
    """
    CSV 또는 XLSX 파일을 읽어서 행 리스트로 반환합니다.
    """
    ext = os.path.splitext(file_path)[1].lower()

    if ext == '.xlsx':
        if not XLSX_SUPPORTED:
            print("오류: .xlsx 파일을 읽으려면 openpyxl이 필요합니다.")
            print("설치: pip install openpyxl")
            sys.exit(1)

        wb = load_workbook(file_path, read_only=True, data_only=True)
        ws = wb.active
        rows = []
        for row in ws.iter_rows(values_only=True):
            # None 값을 빈 문자열로 변환
            rows.append([str(cell) if cell is not None else "" for cell in row])
        wb.close()
        return rows
    else:
        # CSV 파일로 처리
        with open(file_path, "r", encoding="utf-8") as f:
            reader = csv.reader(f)
            return list(reader)


# 파일명과 래퍼 키 매핑 (web 모드용)
FILE_WRAPPER_KEYS = {
    "colorless": "Index",
    "orange": "Time",
    "error": "Code",
    "green": "seo",
}


def get_wrapper_key(file_path: str) -> str:
    """파일명에서 래퍼 키를 추출합니다."""
    filename = os.path.splitext(os.path.basename(file_path))[0].lower()
    return FILE_WRAPPER_KEYS.get(filename, filename)


def process_single_file(file_path: str, mode: str = "web") -> Tuple[dict, List[str], List[str]]:
    """
    단일 파일을 처리하여 언어별 데이터와 유효성 검사 에러를 반환합니다.

    Returns:
        (lang_data, languages, validation_errors)
    """
    rows = read_file_rows(file_path)

    if not rows:
        print(f"파일이 비어있습니다: {file_path}")
        return {}, [], []

    header = rows[0]
    languages = header[1:]

    lang_data = {lang: {} for lang in languages}
    validation_errors = []

    filename = os.path.basename(file_path)

    for row_idx, row in enumerate(rows[1:], start=2):
        if not row or not row[0]:
            continue

        key = row[0]

        for i, lang in enumerate(languages):
            value = row[i + 1] if i + 1 < len(row) else ""
            lang_data[lang][key] = value

            col_num = i + 2
            errors = validate_cell(value, row_idx, col_num, lang, mode)
            for err in errors:
                validation_errors.append(f"[{filename}] {err}")

    return lang_data, languages, validation_errors


def csv_to_json(file_paths: List[str], output_dir: str = None, mode: str = "web") -> None:
    """
    CSV 또는 XLSX 파일들을 읽어서 각 언어별 JSON 파일로 변환합니다.

    파일 규칙:
    - A열: JSON 키
    - B~O열: 각 언어별 값
    - 1행: 헤더 (A1="Key", B1~O1=언어코드)

    Args:
        file_paths: CSV 또는 XLSX 파일 경로 리스트
        output_dir: JSON 파일 저장 경로 (기본값: 현재 디렉토리)
        mode: "web" - 파일별 래퍼 키로 합침, "app" - 언어별 폴더/common.json
    """
    if output_dir is None:
        output_dir = "output"

    os.makedirs(output_dir, exist_ok=True)

    print(f"모드: {mode}")
    print(f"처리할 파일: {len(file_paths)}개")

    all_validation_errors = []
    all_languages = set()

    # web 모드: 각 파일의 데이터를 래퍼 키로 감싸서 합침
    # app 모드: 각 파일의 데이터를 그대로 합침
    merged_lang_data = {}

    for file_path in file_paths:
        print(f"\n처리 중: {file_path}")
        lang_data, languages, validation_errors = process_single_file(file_path, mode)

        all_validation_errors.extend(validation_errors)
        all_languages.update(languages)

        wrapper_key = get_wrapper_key(file_path) if mode == "web" else None

        for lang, data in lang_data.items():
            if lang not in merged_lang_data:
                merged_lang_data[lang] = {}

            if mode == "web":
                # web 모드: 래퍼 키로 감싸서 저장
                merged_lang_data[lang][wrapper_key] = data
            else:
                # app 모드: 데이터를 그대로 합침
                merged_lang_data[lang].update(data)

    print(f"\n발견된 언어: {sorted(all_languages)}")
    print(f"총 {len(all_languages)}개 언어")

    # 유효성 검사 결과 출력
    if all_validation_errors:
        print(f"\n{'='*60}")
        print(f"⚠️  유효성 검사 오류 발견: {len(all_validation_errors)}개")
        print(f"{'='*60}")
        for error in all_validation_errors:
            print(f"  ❌ {error}")
        print(f"{'='*60}\n")

    # 각 언어별 JSON 파일 저장
    for lang, data in merged_lang_data.items():
        if mode == "web":
            # web 모드: output/ko.json, output/en.json
            output_path = os.path.join(output_dir, f"{lang}.json")
        else:
            # app 모드: output/ko/common.json, output/en/common.json
            lang_dir = os.path.join(output_dir, lang)
            os.makedirs(lang_dir, exist_ok=True)
            output_path = os.path.join(lang_dir, "common.json")

        with open(output_path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        print(f"생성됨: {output_path}")

    print(f"\n완료! 총 {len(merged_lang_data)}개 언어의 JSON 파일이 생성되었습니다.")

    if all_validation_errors:
        print(f"\n⚠️  경고: {len(all_validation_errors)}개의 유효성 검사 오류가 있습니다. 위 내용을 확인하세요.")


# 모드별 필수 파일
WEB_FILES = ["colorless.xlsx", "orange.xlsx", "error.xlsx", "green.xlsx"]
APP_FILES = ["app.xlsx"]


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("사용법: python csv_to_json.py <web|app>")
        print("")
        print("예시:")
        print("  python csv_to_json.py web")
        print("  python csv_to_json.py app")
        print("")
        print("모드 설명:")
        print("  web - 4개 파일을 래퍼 키로 감싸서 합침")
        print("        필수 파일: colorless.xlsx, orange.xlsx, error.xlsx, green.xlsx")
        print("        출력: output/ko.json, output/en.json ...")
        print("")
        print("  app - 단일 파일을 언어별 폴더에 저장")
        print("        필수 파일: app.xlsx")
        print("        출력: output/ko/common.json, output/en/common.json ...")
        sys.exit(1)

    mode = sys.argv[1].lower()
    if mode not in ["web", "app"]:
        print(f"잘못된 모드: {mode}")
        print("'web' 또는 'app'을 사용하세요.")
        sys.exit(1)

    # 모드에 따른 필수 파일 설정
    required_files = WEB_FILES if mode == "web" else APP_FILES

    # 파일 존재 여부 확인
    missing_files = []
    for file_path in required_files:
        if not os.path.exists(file_path):
            missing_files.append(file_path)

    if missing_files:
        print(f"오류: 필수 파일을 찾을 수 없습니다:")
        for f in missing_files:
            print(f"  - {f}")
        sys.exit(1)

    csv_to_json(required_files, "output", mode)
