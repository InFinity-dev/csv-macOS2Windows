"""CSV 파일의 인코딩을 감지하고 UTF-8 BOM 또는 xlsx 형식으로 변환하는 로직.

UTF-8 BOM 변환은 CSV 내용을 파싱/수정하지 않는다. 원본 바이트를 감지된
인코딩으로 디코딩한 뒤, 줄바꿈만 \\r\\n으로 통일하여 utf-8-sig(BOM)로 그대로
다시 인코딩해서 저장한다. 구분자, 따옴표, 컬럼 구조는 절대 건드리지 않는다.

xlsx 변환은 셀 구조를 만들어야 하므로 csv 모듈로 행/열만 나누되, 각 값은
그대로 문자열 셀로 저장한다 (숫자/날짜 등으로 임의 변환하지 않음).
"""
from __future__ import annotations

import codecs
import csv
import io
import os
from dataclasses import dataclass

try:
    from charset_normalizer import from_bytes as _cn_from_bytes

    _HAS_CHARSET_NORMALIZER = True
except ImportError:  # charset-normalizer가 없어도 동작해야 함
    _HAS_CHARSET_NORMALIZER = False

try:
    from openpyxl import Workbook

    _HAS_OPENPYXL = True
except ImportError:  # openpyxl이 없으면 xlsx 변환 기능만 비활성화된다
    _HAS_OPENPYXL = False

# GUI 등 외부 모듈이 xlsx 변환 가능 여부를 확인할 때 쓰는 공개 플래그
HAS_OPENPYXL = _HAS_OPENPYXL

# 자동 감지가 애매할 때 순차적으로 시도할 인코딩 우선순위
CANDIDATE_ENCODINGS = [
    "utf-8-sig",
    "utf-8",
    "cp949",
    "euc-kr",
    "shift_jis",
]

# 위 후보가 모두 실패했을 때 사용하는 최후의 수단 (모든 바이트를 항상 디코딩 가능)
FALLBACK_ENCODING = "latin1"

MAX_FILE_SIZE_BYTES = 500 * 1024 * 1024  # 500MB
UTF8_BOM = b"\xef\xbb\xbf"


def _canonical_codec_name(name: str) -> str | None:
    try:
        return codecs.lookup(name).name
    except LookupError:
        return None


# 짧은 한글 CSV는 CP949/EUC-KR 바이트가 Big5, GB2312 등 다른 동아시아
# 인코딩으로도 '에러 없이' 디코딩되어버리는 경우가 많다. charset-normalizer가
# 이런 엉뚱한 인코딩을 추천하면 그대로 신뢰하지 않고, 요청받은 우선순위
# 목록(CANDIDATE_ENCODINGS)에 속할 때만 채택한다.
_CANDIDATE_CANONICAL_NAMES = {
    canon for canon in (_canonical_codec_name(enc) for enc in CANDIDATE_ENCODINGS) if canon
}


class ConversionError(Exception):
    """GUI에 그대로 노출해도 되는, 사용자 친화적인 오류 메시지를 담는다."""


@dataclass
class ConversionResult:
    source_path: str
    output_path: str
    encoding_used: str


def _read_file_bytes(path: str) -> bytes:
    try:
        size = os.path.getsize(path)
    except OSError as exc:
        raise ConversionError(f"파일 정보를 확인할 수 없습니다: {exc}") from exc

    if size == 0:
        raise ConversionError("빈 파일입니다. 변환할 내용이 없습니다.")

    if size > MAX_FILE_SIZE_BYTES:
        mb = size / (1024 * 1024)
        limit_mb = MAX_FILE_SIZE_BYTES // (1024 * 1024)
        raise ConversionError(
            f"파일이 너무 큽니다 ({mb:.1f}MB). {limit_mb}MB 이하 파일만 지원합니다."
        )

    try:
        with open(path, "rb") as f:
            return f.read()
    except FileNotFoundError as exc:
        raise ConversionError("파일을 찾을 수 없습니다.") from exc
    except PermissionError as exc:
        raise ConversionError(
            "파일을 읽을 권한이 없거나 다른 프로그램에서 사용 중입니다."
        ) from exc
    except OSError as exc:
        raise ConversionError(f"파일을 읽는 중 오류가 발생했습니다: {exc}") from exc


def detect_encoding(raw: bytes) -> str:
    """원본 바이트로부터 인코딩을 추정한다. 항상 디코딩 가능한 값을 반환한다."""
    if raw.startswith(UTF8_BOM):
        return "utf-8-sig"

    if _HAS_CHARSET_NORMALIZER:
        try:
            best = _cn_from_bytes(raw).best()
            if best is not None and best.encoding:
                guessed = best.encoding.lower().replace("_", "-")
                # 우선순위 목록에 속하는 인코딩일 때만 charset-normalizer의
                # 추천을 신뢰한다 (그 외 추천은 순차 시도로 넘긴다).
                if _canonical_codec_name(guessed) in _CANDIDATE_CANONICAL_NAMES:
                    try:
                        raw.decode(guessed)
                        return guessed
                    except (LookupError, UnicodeDecodeError):
                        pass
        except Exception:
            # charset-normalizer 자체 오류는 무시하고 순차 시도로 넘어간다.
            pass

    for enc in CANDIDATE_ENCODINGS:
        try:
            raw.decode(enc)
            return enc
        except (UnicodeDecodeError, LookupError):
            continue

    return FALLBACK_ENCODING


def _normalize_newlines(text: str) -> str:
    """줄바꿈만 \\r\\n으로 통일한다. 그 외 내용은 전혀 건드리지 않는다."""
    return text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")


def build_output_path(
    source_path: str,
    output_dir: str | None = None,
    suffix: str = "_utf8_bom",
    ext: str = ".csv",
) -> str:
    """<이름><suffix><ext> 경로를 만들고, 있으면 _1, _2 ... 로 증가시킨다.

    output_dir을 지정하면 그 폴더에, 지정하지 않으면 원본과 같은 폴더에 저장한다.
    """
    directory = output_dir or os.path.dirname(source_path) or "."
    base = os.path.splitext(os.path.basename(source_path))[0]

    candidate = os.path.join(directory, f"{base}{suffix}{ext}")
    if not os.path.exists(candidate):
        return candidate

    counter = 1
    while True:
        candidate = os.path.join(directory, f"{base}{suffix}_{counter}{ext}")
        if not os.path.exists(candidate):
            return candidate
        counter += 1


def _validate_source_and_output_dir(source_path: str, output_dir: str | None) -> None:
    if not os.path.isfile(source_path):
        raise ConversionError("파일을 찾을 수 없습니다.")

    if os.path.splitext(source_path)[1].lower() != ".csv":
        raise ConversionError("CSV 파일이 아닙니다.")

    if output_dir:
        if not os.path.isdir(output_dir):
            raise ConversionError(f"출력 폴더를 찾을 수 없습니다: {output_dir}")
        if not os.access(output_dir, os.W_OK):
            raise ConversionError(f"출력 폴더에 쓰기 권한이 없습니다: {output_dir}")


def _decode_source(source_path: str) -> tuple[str, str]:
    """원본 CSV를 읽어 (디코딩된 텍스트, 감지된 인코딩)을 반환한다."""
    raw = _read_file_bytes(source_path)
    encoding = detect_encoding(raw)

    try:
        text = raw.decode(encoding)
    except UnicodeDecodeError:
        # 감지된 인코딩이어도 일부 깨진 바이트가 있을 수 있으므로 대체 문자로 보존
        text = raw.decode(encoding, errors="replace")

    return text, encoding


def convert_csv_file(source_path: str, output_dir: str | None = None) -> ConversionResult:
    """CSV 파일을 UTF-8 BOM 형식의 새 파일로 변환하여 저장한다.

    output_dir을 지정하면 그 폴더에 저장하고, 지정하지 않으면 원본과 같은
    폴더에 저장한다. 원본 파일은 절대 수정하지 않으며, 실패 시
    ConversionError를 발생시킨다.
    """
    _validate_source_and_output_dir(source_path, output_dir)

    text, encoding = _decode_source(source_path)
    text = _normalize_newlines(text)
    output_path = build_output_path(source_path, output_dir, suffix="_utf8_bom", ext=".csv")

    try:
        with open(output_path, "w", encoding="utf-8-sig", newline="") as f:
            f.write(text)
    except PermissionError as exc:
        raise ConversionError(
            "저장 권한이 없거나 대상 파일이 다른 프로그램에서 사용 중입니다."
        ) from exc
    except OSError as exc:
        raise ConversionError(f"파일을 저장하는 중 오류가 발생했습니다: {exc}") from exc

    return ConversionResult(
        source_path=source_path, output_path=output_path, encoding_used=encoding
    )


def _parse_csv_rows(text: str) -> list[list[str]]:
    """csv 모듈로 행/열만 나눈다. 값 자체는 절대 가공하지 않는다."""
    sample = text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        delimiter = dialect.delimiter
    except csv.Error:
        delimiter = ","

    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter)
    return list(reader)


def convert_csv_to_xlsx(source_path: str, output_dir: str | None = None) -> ConversionResult:
    """CSV 파일을 xlsx 파일로 변환하여 저장한다.

    정책은 UTF-8 BOM 변환(convert_csv_file)과 동일하다: output_dir을
    지정하면 그 폴더에, 지정하지 않으면 원본과 같은 폴더에 저장하며, 원본
    파일은 절대 수정하지 않는다. xlsx는 컨테이너 자체가 UTF-8 기반 XML이라
    Excel에서 인코딩이 깨질 여지가 없고, 모든 셀을 문자열 그대로 저장하므로
    숫자/날짜로 임의 재해석되지도 않는다.
    """
    if not _HAS_OPENPYXL:
        raise ConversionError("xlsx 변환 기능을 사용하려면 openpyxl 패키지가 필요합니다.")

    _validate_source_and_output_dir(source_path, output_dir)

    text, encoding = _decode_source(source_path)
    rows = _parse_csv_rows(text)
    output_path = build_output_path(source_path, output_dir, suffix="", ext=".xlsx")

    try:
        workbook = Workbook()
        sheet = workbook.active
        for row in rows:
            sheet.append(row)
        workbook.save(output_path)
    except PermissionError as exc:
        raise ConversionError(
            "저장 권한이 없거나 대상 파일이 다른 프로그램에서 사용 중입니다."
        ) from exc
    except OSError as exc:
        raise ConversionError(f"파일을 저장하는 중 오류가 발생했습니다: {exc}") from exc

    return ConversionResult(
        source_path=source_path, output_path=output_path, encoding_used=encoding
    )
