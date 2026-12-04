"""공개하기 전에 키트의 파일 형식, 개인정보 흔적과 설치 도구를 점검합니다."""

import argparse
import codecs
import ipaddress
import json
import os
from pathlib import Path
import re
import hashlib
import shutil
import struct
import subprocess
import sys
import zlib


ROOT = Path(__file__).resolve().parents[1]
ID = re.compile(r"[a-z0-9-]+")
SKILL_ID = re.compile(r"staff-[a-z0-9-]+")
VERSION = re.compile(r"[0-9]+\.[0-9]+\.[0-9]+")
MODULE_TEXT = ("id", "name", "summary", "version", "after_install")
MODULE_LIST = ("requires", "needs", "skills", "org_files")
TEXT_EXTENSIONS = {".txt", ".md", ".json", ".ps1", ".py", ".html", ".svg", ".cmd"}
TEXT_NAMES = {".gitignore", ".gitattributes", "LICENSE", "VERSION"}
def _approved_images():
    try:
        return json.loads((Path(__file__).resolve().parent / "approved_images.json").read_text(encoding="utf-8"))
    except FileNotFoundError:
        return {}


APPROVED_IMAGES = _approved_images()
PNG_CHUNKS = {b"IHDR", b"PLTE", b"IDAT", b"IEND", b"tRNS"}

EMAIL = re.compile(r"(?<![\w.+-])[\w.+%-]+@([\w-]+(?:\.[\w-]+)+)", re.IGNORECASE)
PHONE = re.compile(
    r"(?<![A-Za-z0-9.])(?:(?:\+82[ .-]?(?:\(0\)[ .-]?)?|0)"
    r"(?:1[016789]|2|[3-6][1-5]|70|80|50[2-8])[ .-]?|"
    r"\(0(?:2|[3-6][1-5]|70|80)\)[ .-]?)"
    r"[0-9]{3,4}[ .-]?[0-9]{4}(?![A-Za-z0-9]|\.[0-9])|"
    r"(?<![A-Za-z0-9])(?:\+1[ .-]?)?\([2-9][0-9]{2}\)[ .-]?[0-9]{3}[ .-][0-9]{4}(?![A-Za-z0-9])|"
    r"(?<![A-Za-z0-9.-])(?:15|16|18)[0-9]{2}-[0-9]{4}(?![A-Za-z0-9])"
)
HOME = re.compile(
    r"""(?:(?:[A-Za-z]:)?\\{1,2}Users\\{1,2}|/Users/)([^/\\\s<>"'`%$|\[\](){}:]+)""",
    re.IGNORECASE,
)
IP = re.compile(r"(?<![\d.])(?:[0-9]{1,3}\.){3}[0-9]{1,3}(?!\d|\.\d)")
IPV6 = re.compile(r"(?<![\da-f:])(?:[\da-f]{0,4}:){2,}[\da-f]{0,4}(?![\da-f:])", re.I | re.ASCII)
IP_CONTEXT = re.compile(
    r"(?:\b(?:ip(?:v4)?(?:[ _-]?address)?|host|hostname|server|gateway|dns|endpoint)\b"
    r"|주소|서버|게이트웨이)\s*[\"'`]?\s*[:=]?\s*[\"'`\[]?\s*$"
    r"|(?:\w+://|//|\\\\)$",
    re.I,
)
VERSION_CONTEXT = re.compile(
    r"(?:\b(?:version|ver|release|revision|build)\b\.?|\bv|(?:버전|릴리스|빌드)(?:은|이)?)"
    r"\s*(?:번호|#)?\s*[\"'`]?\s*[:=]?\s*[\"'`]?\s*$",
    re.I,
)
NONPUBLIC_NETWORKS = tuple(
    ipaddress.ip_network(address)
    for address in ((10 << 24, 8), (172 << 24 | 16 << 16, 12),
                    (192 << 24 | 168 << 16, 16), (100 << 24 | 64 << 16, 10))
)
UNC = re.compile(
    r"(?<!\\)(?:\\{4}|\\{2})(?:\?\\{1,2}UNC\\{1,2})?[\w.-]+\\{1,2}(?!\\)"
    r"|(?<![:/])//[\w.-]+/(?!/)",
    re.IGNORECASE,
)
TOKEN = re.compile(
    r"(?<![A-Za-z0-9_-])(?:gh[pousr]_[A-Za-z0-9]{8,}|github_pat_[A-Za-z0-9_]{10,}|"
    r"sk-[A-Za-z0-9_-]{16,}|xox[a-z]-[A-Za-z0-9-]{12,}|"
    r"(?:AKIA|ASIA)[A-Z0-9]{16}|AIza[A-Za-z0-9_-]{30,})(?![A-Za-z0-9_-])"
)

PARSER = r"""
$ErrorActionPreference = 'Stop'
$failed = $false
foreach ($path in (ConvertFrom-Json $env:STAFF_KIT_CHECK_PS1_PATHS)) {
    $tokens = $null
    $errors = $null
    if ([IO.Path]::IsPathRooted($path)) { $full = $path }
    else { $full = [IO.Path]::GetFullPath((Join-Path (Get-Location).Path $path)) }
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($full, [ref]$tokens, [ref]$errors)
    foreach ($item in $errors) {
        Write-Output ("${path}:$($item.Extent.StartLineNumber): PowerShell 구문 오류 ($($item.ErrorId))")
        $failed = $true
    }
    $nodes = $ast.FindAll({ param($node)
        $kind = $node.GetType().Name
        return $kind -in @('TernaryExpressionAst', 'PipelineChainAst', 'BinaryExpressionAst',
            'AssignmentStatementAst', 'CommandAst', 'IndexExpressionAst')
    }, $true)
    foreach ($node in $nodes) {
        $reason = $null
        $kind = $node.GetType().Name
        if ($kind -eq 'TernaryExpressionAst') { $reason = '삼항 연산자' }
        elseif ($kind -eq 'PipelineChainAst') { $reason = '파이프라인 연결자' }
        elseif ($kind -in @('BinaryExpressionAst', 'AssignmentStatementAst')) {
            if ([string]$node.Operator -in @('QuestionQuestion', 'QuestionQuestionEquals')) {
                $reason = 'null 병합 연산자'
            }
        } elseif ($kind -eq 'IndexExpressionAst' -and
            $node.Index -is [System.Management.Automation.Language.ArrayLiteralAst]) {
            # 5.1은 메서드 인수 안의 다차원 인덱스 쉼표를 인수 구분자로
            # 해석합니다. 괄호·식 블록으로 구분된 경우는 사용할 수 있습니다.
            $child = $node
            for ($parent = $node.Parent; $null -ne $parent; $parent = $parent.Parent) {
                if ($parent.GetType().Name -in @('ParenExpressionAst', 'ArrayExpressionAst',
                    'SubExpressionAst', 'ScriptBlockExpressionAst', 'HashtableAst')) { break }
                if ($parent -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and
                    $child -in $parent.Arguments) {
                    $reason = '메서드 인수의 다차원 배열 인덱스'
                    break
                }
                $child = $parent
            }
        } elseif ($kind -eq 'CommandAst') {
            $command = $node.GetCommandName()
            if ($command) { $command = ($command -split '\\')[-1].ToLowerInvariant() }
            $parameters = @($node.CommandElements | Where-Object {
                $_ -is [System.Management.Automation.Language.CommandParameterAst]
            } | ForEach-Object { $_.ParameterName.ToLowerInvariant() })
            if ('parallel' -in $parameters) { $reason = '-Parallel' }
            elseif ($command -eq 'convertfrom-json' -and 'ashashtable' -in $parameters) {
                $reason = 'ConvertFrom-Json -AsHashtable'
            } elseif ($command -in @('get-content', 'gc', 'cat', 'type') -and 'asbytestream' -in $parameters) {
                $reason = 'Get-Content -AsByteStream'
            } elseif ($command -eq 'join-path') {
                # PowerShell 7의 바인더로 세 번째 경로 인자와 이름 붙인 인자를 함께 잡습니다.
                $binding = [System.Management.Automation.Language.StaticParameterBinder]::BindCommand($node)
                if ($binding.BoundParameters.ContainsKey('AdditionalChildPath') -or 'additionalchildpath' -in $parameters) {
                    $reason = 'Join-Path 세 개 이상 경로 인자'
                }
            }
        }
        if ($reason) {
            Write-Output ("${path}:$($node.Extent.StartLineNumber): PowerShell 5.1에서 쓸 수 없는 문법 ($reason)")
            $failed = $true
        }
    }
}
if ($failed) { exit 1 }
exit 0
"""


def read_object(path, errors):
    try:
        value = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, UnicodeError, ValueError):
        errors.append(f"{path.relative_to(ROOT)}: JSON을 읽을 수 없습니다.")
        return {}
    if not isinstance(value, dict):
        errors.append(f"{path.relative_to(ROOT)}: JSON 최상위 값은 객체여야 합니다.")
        return {}
    return value


def check_fields(data, text_fields, list_fields, label, errors):
    for key in text_fields:
        if not isinstance(data.get(key), str) or not data[key].strip():
            errors.append(f"{label}: {key}에 글자가 필요합니다.")
    for key in list_fields:
        value = data.get(key)
        if not isinstance(value, list) or any(not isinstance(item, str) or not item.strip() for item in value):
            errors.append(f"{label}: {key}는 글자의 목록이어야 합니다.")


def relative_path(value):
    if not isinstance(value, str) or not value:
        return None
    parts = re.split(r"[/\\]", value)
    invalid = re.compile(r'[<>:"|?*\x00-\x1f]|[. ]$')
    reserved = re.compile(r"(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9]|CONIN\$|CONOUT\$)(?:\..*)?", re.I)
    if any(not part or invalid.search(part) or reserved.fullmatch(part) for part in parts):
        return None
    return Path(*parts)


def front_matter(path):
    lines = path.read_text(encoding="utf-8").splitlines()
    if not lines or lines[0] != "---" or "---" not in lines[1:]:
        return {}
    header = lines[1:lines.index("---", 1)]
    values = {}
    for index, line in enumerate(header):
        match = re.fullmatch(r"(name|description):\s*(.*)", line)
        if not match:
            continue
        key, value = match.groups()
        if key in values:
            return {}
        if re.fullmatch(r"[>|][+-]?[1-9]?[+-]?(?:\s+#.*)?", value):
            block = []
            for continuation in header[index + 1:]:
                if continuation and not continuation[0].isspace():
                    break
                block.append(continuation.strip())
            value = " ".join(block).strip()
        elif value.startswith('"') and value.endswith('"'):
            value = value[1:-1].strip()
        elif value.startswith("'") and value.endswith("'"):
            value = value[1:-1].replace("''", "'").strip()
        else:
            value = value.split(" #", 1)[0].strip()
        values[key] = value
    return values


def check_modules(modules_root, bundles_root, errors):
    modules = {}
    skill_owners = {}
    for path in sorted(modules_root.glob("*/module.json")):
        label = path.relative_to(ROOT)
        data = read_object(path, errors)
        check_fields(data, MODULE_TEXT, MODULE_LIST, label, errors)
        module_id = data.get("id")
        if not isinstance(module_id, str) or not ID.fullmatch(module_id) or module_id != path.parent.name:
            errors.append(f"{label}: id는 폴더와 같은 영문 소문자, 숫자, 하이픈이어야 합니다.")
        if isinstance(data.get("version"), str) and not VERSION.fullmatch(data["version"]):
            errors.append(f"{label}: version은 0.1.0처럼 숫자 세 자리로 적습니다.")
        requires = data.get("requires")
        modules[path.parent.name] = [
            item for item in requires if isinstance(item, str)
        ] if isinstance(requires, list) else []

        skills = data.get("skills")
        for name in skills if isinstance(skills, list) else []:
            if not isinstance(name, str) or not SKILL_ID.fullmatch(name):
                errors.append(f"{label}: 스킬 폴더 이름은 staff-로 시작해야 합니다.")
                continue
            if name in skill_owners:
                errors.append(f"{label}: 스킬 이름이 중복됩니다 ({name}, {skill_owners[name]}).")
            skill_owners[name] = path.parent.name
            entry = path.parent / "skills" / name / "SKILL.md"
            entry_label = entry.relative_to(ROOT)
            try:
                metadata = front_matter(entry)
            except (OSError, UnicodeError):
                errors.append(f"{entry_label}: 스킬 폴더와 SKILL.md를 확인해 주세요.")
                continue
            if metadata.get("name") != name:
                errors.append(f"{entry_label}: 앞머리의 name이 폴더 이름과 같아야 합니다.")
            if not 1 <= len(metadata.get("description", "")) <= 1024:
                errors.append(f"{entry_label}: 앞머리의 description은 1~1024자여야 합니다.")

        files = data.get("work_files")
        if not isinstance(files, list):
            errors.append(f"{label}: work_files는 파일 목록이어야 합니다.")
            continue
        for index, entry in enumerate(files, 1):
            if not isinstance(entry, dict):
                errors.append(f"{label}: work_files {index}번째 항목에 파일 정보를 적어 주세요.")
                continue
            source = relative_path(entry.get("from"))
            if source is None or not (path.parent / source).is_file():
                errors.append(f"{label}: work_files {index}번째 원본 파일이 없습니다.")
            target = relative_path(entry.get("to"))
            if target is None or not isinstance(entry.get("overwrite"), bool):
                errors.append(f"{label}: work_files {index}번째 상대 경로와 덮어쓰기 설정을 확인해 주세요.")
            elif target.parts[0] in {"결과", ".상태", "기관설정"}:
                errors.append(f"{label}: work_files {index}번째는 결과, 상태, 기관 설정 폴더에 놓을 수 없습니다.")
            elif target.parts[0] == "내설정" and (len(target.parts) == 1 or entry["overwrite"]):
                errors.append(f"{label}: work_files {index}번째 내설정 파일은 overwrite가 false여야 합니다.")

    visiting = set()
    checked = set()

    def visit(module_id, chain):
        if module_id in visiting:
            cycle = " → ".join([*chain[chain.index(module_id):], module_id])
            errors.append(f"{modules_root.relative_to(ROOT)}: 모듈이 서로 필요로 합니다 ({cycle}).")
            return
        if module_id in checked:
            return
        visiting.add(module_id)
        for dependency in modules[module_id]:
            if dependency not in modules:
                label = (modules_root / module_id / "module.json").relative_to(ROOT)
                errors.append(f"{label}: requires에 적은 모듈이 없습니다 ({dependency}).")
            else:
                visit(dependency, [*chain, module_id])
        visiting.remove(module_id)
        checked.add(module_id)

    for module_id in modules:
        visit(module_id, [])

    for path in sorted(bundles_root.glob("*.json")):
        label = path.relative_to(ROOT)
        data = read_object(path, errors)
        check_fields(data, ("id", "name", "summary"), ("modules",), label, errors)
        bundle_id = data.get("id")
        if not isinstance(bundle_id, str) or not ID.fullmatch(bundle_id) or bundle_id != path.stem:
            errors.append(f"{label}: id는 파일 이름과 같은 영문 소문자, 숫자, 하이픈이어야 합니다.")
        entries = data.get("modules")
        if isinstance(entries, list):
            for module_id in entries:
                if isinstance(module_id, str) and module_id not in modules:
                    errors.append(f"{label}: 묶음에 적은 모듈이 없습니다 ({module_id}).")


def read_denylist(errors, release=False):
    path = Path.home() / ".config" / "staff-ai-kit" / "denylist.txt"
    try:
        words = tuple(
            line.strip().casefold() for line in path.read_text(encoding="utf-8-sig").splitlines()
            if line.strip()
        )
        if release and not words:
            errors.append("공개 점검에 필요한 저장소 밖 금지어 목록이 비어 있습니다.")
        return words
    except FileNotFoundError:
        if release:
            errors.append("공개 점검에 필요한 저장소 밖 금지어 목록이 없습니다.")
        else:
            print("경고: 금지어 점검 건너뜀 (저장소 밖 목록 없음).")
    except (OSError, UnicodeError):
        errors.append("저장소 밖 금지어 목록을 읽을 수 없습니다.")
    return ()


def private_address(line):
    for match in IPV6.finditer(line):
        try:
            address = ipaddress.IPv6Address(match.group())
        except ValueError:
            continue
        if address.is_link_local or int(address) >> 121 == 0b1111110:
            return True
    for match in IP.finditer(line):
        try:
            address = ipaddress.ip_address(match.group())
        except ValueError:
            continue
        before = line[:match.start()]
        after = line[match.end():]
        ip_context = IP_CONTEXT.search(before) or re.match(r"[:/]\d|\s*\(?(?:IP|주소)\b", after, re.I)
        if VERSION_CONTEXT.search(before) and not ip_context:
            continue
        if any(address in network for network in NONPUBLIC_NETWORKS):
            return True
    return False


def privacy_matches(line, denylist):
    found = []
    for match in EMAIL.finditer(line):
        domain = match[1].lower()
        if domain in {"example.com", "example.org", "invalid"} or domain.endswith(".invalid"):
            continue
        if match[0].lower() == "noreply@anthropic.com":
            continue
        found.append("이메일")
        break
    if PHONE.search(line):
        found.append("전화번호")
    if any(match[1].lower() not in {"me", "test"} for match in HOME.finditer(line)):
        found.append("개인 홈 경로")
    if private_address(line):
        found.append("사설 IP")
    if UNC.search(line):
        found.append("공유폴더 경로")
    if TOKEN.search(line):
        found.append("토큰 모양")
    if denylist and any(word in line.casefold() for word in denylist):
        found.append("금지어")
    return found


def decode_text(raw):
    for marker, encoding in (
        (codecs.BOM_UTF32_LE, "utf-32"), (codecs.BOM_UTF32_BE, "utf-32"),
        (codecs.BOM_UTF16_LE, "utf-16"), (codecs.BOM_UTF16_BE, "utf-16"),
    ):
        if raw.startswith(marker):
            return raw.decode(encoding, errors="replace")
    if b"\0" in raw:
        return None
    try:
        return raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        if any(byte < 32 and byte not in {9, 10, 12, 13, 27} for byte in raw):
            return None
        try:
            return raw.decode("cp949")
        except UnicodeDecodeError:
            return raw.decode("latin-1")


def safe_png(raw):
    if not raw.startswith(b"\x89PNG\r\n\x1a\n"):
        return False
    offset = 8
    seen = set()
    image_data = []
    strides = ()
    while offset + 12 <= len(raw):
        size, name = struct.unpack_from(">I4s", raw, offset)
        end = offset + 12 + size
        if end > len(raw) or name not in PNG_CHUNKS or (not seen and name != b"IHDR"):
            return False
        body = raw[offset + 4:end - 4]
        if zlib.crc32(body) != struct.unpack_from(">I", raw, end - 4)[0]:
            return False
        if name == b"IHDR":
            if size != 13 or name in seen:
                return False
            width, height, depth, color, compression, filtering, interlace = struct.unpack(">IIBBBBB", body[4:])
            formats = {0: (1, {1, 2, 4, 8, 16}), 2: (3, {8, 16}), 3: (1, {1, 2, 4, 8}),
                       4: (2, {8, 16}), 6: (4, {8, 16})}
            channels, depths = formats.get(color, (0, set()))
            if not width or not height or depth not in depths or compression or filtering or interlace not in (0, 1):
                return False
            passes = ((0, 0, 1, 1),)
            if interlace:
                passes = ((0, 0, 8, 8), (4, 0, 8, 8), (0, 4, 4, 8), (2, 0, 4, 4),
                          (0, 2, 2, 4), (1, 0, 2, 2), (0, 1, 1, 2))
            strides = tuple(
                (1 + (((width - x + dx - 1) // dx) * channels * depth + 7) // 8, (height - y + dy - 1) // dy)
                for x, y, dx, dy in passes if width > x and height > y
            )
        if name == b"IDAT":
            image_data.append(body[4:])
        if name == b"IEND":
            if size or end != len(raw) or not image_data:
                return False
            expected = sum(stride * rows for stride, rows in strides)
            # 압축 해제 크기도 확인해 PNG 이름으로 숨긴 다른 데이터를 거부합니다.
            if expected > 64 * 1024 * 1024:
                return False
            try:
                stream = zlib.decompressobj()
                pixels = stream.decompress(b"".join(image_data), expected + 1)
            except zlib.error:
                return False
            if len(pixels) != expected or not stream.eof or stream.unused_data:
                return False
            row = 0
            for stride, rows in strides:
                next_pass = row + stride * rows
                if any(byte > 4 for byte in pixels[row:next_pass:stride]):
                    return False
                row = next_pass
            return True
        seen.add(name)
        offset = end
    return False


def check_files(denylist, errors, release=False):
    scripts = []

    def safe_label(path):
        label = path.relative_to(ROOT)
        if any(privacy_matches(part, denylist) for part in label.parts):
            return "이름에 보호할 정보가 있는 경로"
        return label

    def walk_error(error):
        label = safe_label(Path(error.filename))
        errors.append(f"{label}: 파일 목록을 읽을 수 없습니다.")

    for folder, directories, names in os.walk(ROOT, onerror=walk_error):
        directories[:] = sorted(name for name in directories if name not in {".git", "__pycache__"})
        if Path(folder) == Path(ROOT):
            names = [name for name in names if name != ".git"]  # git worktree 의 .git 파일
        for name in [*directories, *sorted(names)]:
            path = Path(folder) / name
            found = privacy_matches(name, denylist)
            if found:
                errors.append(f"{safe_label(path)}: 파일 또는 폴더 이름에 개인정보나 기관 정보 흔적 ({', '.join(found)}).")
            if release and path.is_symlink():
                errors.append(f"{safe_label(path)}: 공개 파일에 연결된 경로를 사용할 수 없습니다.")
        for name in sorted(names):
            path = Path(folder) / name
            label = safe_label(path)
            extension = path.suffix.lower()
            if release and extension not in TEXT_EXTENSIONS | {".png"} and name not in TEXT_NAMES:
                errors.append(f"{label}: 공개할 수 있는 파일 종류가 아닙니다.")
                continue
            try:
                if path.is_symlink():
                    raw = os.readlink(path).encode("utf-8", errors="replace")
                elif path.is_file():
                    raw = path.read_bytes()
                else:
                    if release:
                        errors.append(f"{label}: 일반 파일이 아닙니다.")
                    continue
            except OSError:
                errors.append(f"{label}: 파일을 읽을 수 없습니다.")
                continue

            if extension in {".ps1", ".md", ".json"}:
                if raw.startswith(codecs.BOM_UTF8) != (extension == ".ps1"):
                    required = "BOM이 있는" if extension == ".ps1" else "BOM이 없는"
                    errors.append(f"{label}: {required} UTF-8로 저장해 주세요.")
                try:
                    raw.decode("utf-8-sig")
                except UnicodeDecodeError:
                    errors.append(f"{label}: UTF-8로 읽을 수 없습니다.")
            if extension == ".ps1":
                scripts.append(str(label))

            if release and extension == ".png":
                if not safe_png(raw):
                    errors.append(f"{label}: PNG 형식이 잘못되었거나 추가 정보가 들어 있습니다.")
                # 그림 속 글자·얼굴은 자동으로 못 본다. 사람이 보고 승인한 그림(해시)만 공개한다.
                digest = hashlib.sha256(raw).hexdigest()
                if APPROVED_IMAGES.get(path.relative_to(ROOT).as_posix()) != digest:
                    errors.append(
                        f"{label}: 사람이 그림 내용을 확인한 기록이 없습니다. 이름·얼굴·대화 목록이 없는지 보고 "
                        f"tests/approved_images.json 에 경로와 sha256({digest})을 적어 주세요."
                    )
                continue
            content = decode_text(raw)
            if release:
                try:
                    content = raw.decode("utf-8-sig")
                except UnicodeDecodeError:
                    content = None
                if content is None or re.search(r"[\x00-\x08\x0b\x0e-\x1f]", content):
                    errors.append(f"{label}: 공개 텍스트 파일은 UTF-8 글자로 저장해 주세요.")
                    continue
                if extension in {".svg", ".html"} and re.search(r"\bdata\s*:", content, re.I):
                    errors.append(f"{label}: 문서 안에 외부에서 확인할 수 없는 데이터가 들어 있습니다.")
            if content is None:
                continue
            for index, line in enumerate(content.splitlines(), 1):
                found = privacy_matches(line, denylist)
                if found:
                    errors.append(f"{label}:{index}: 개인정보 또는 기관 정보 흔적 ({', '.join(found)}).")
    return scripts


def run_powershell(pwsh, arguments, errors, label, env=None, timeout=180):
    try:
        result = subprocess.run(
            [pwsh, "-NoLogo", "-NoProfile", "-NonInteractive", *arguments],
            cwd=ROOT, env=env, capture_output=True, encoding="utf-8", errors="replace", timeout=timeout,
        )
    except subprocess.TimeoutExpired:
        errors.append(f"{label}: {timeout}초 안에 끝나지 않았습니다.")
        return
    except OSError:
        errors.append(f"{label}: PowerShell을 실행하지 못했습니다.")
        return
    if result.returncode:
        details = (result.stdout + result.stderr).strip()
        errors.append(f"{label} 실패 (종료 코드 {result.returncode}).\n{details}".rstrip())
    else:
        print(f"{label} 통과.")


def check_install_boxes(errors):
    """README 설치 상자와 설치 안내서 2단계 상자는 글자까지 같아야 한다."""
    pattern = r"```(?:text|prompt)\n(직원 AI 업무 도우미를 설치하고 싶어\..*?)```"
    try:
        readme = re.search(pattern, (ROOT / "README.md").read_text(encoding="utf-8"), re.S)
        guide = re.search(pattern, (ROOT / "guides" / "설치_안내서.md").read_text(encoding="utf-8"), re.S)
    except (OSError, UnicodeError):
        errors.append("README.md 또는 설치 안내서를 읽을 수 없습니다.")
        return
    if not readme or not guide:
        errors.append("README.md 또는 설치 안내서에서 설치 상자를 찾지 못했습니다.")
    elif readme.group(1) != guide.group(1):
        errors.append("README.md 설치 상자와 설치 안내서 2단계 상자가 다릅니다. 둘을 똑같이 맞춰 주세요.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--release", action="store_true", help="공개 전 필수 점검을 실행합니다.")
    options = parser.parse_args()
    errors = []
    try:
        kit_version = (ROOT / "VERSION").read_text(encoding="utf-8").strip()
        history = (ROOT / "CHANGELOG.md").read_text(encoding="utf-8")
        if not VERSION.fullmatch(kit_version) or f"## {kit_version}\n" not in history:
            errors.append("VERSION의 버전과 CHANGELOG.md의 해당 항목을 확인해 주세요.")
    except (OSError, UnicodeError):
        errors.append("VERSION 또는 CHANGELOG.md를 읽을 수 없습니다.")
    scripts = check_files(read_denylist(errors, options.release), errors, options.release)
    check_install_boxes(errors)
    if not errors:
        check_modules(ROOT / "modules", ROOT / "bundles", errors)
        check_modules(ROOT / "tests" / "fixtures" / "modules", ROOT / "tests" / "fixtures" / "bundles", errors)
    if errors:
        return show_errors(errors)
    local_pwsh = Path.home() / ".local" / "bin" / "pwsh"
    pwsh = shutil.which("pwsh") or (str(local_pwsh) if os.access(local_pwsh, os.X_OK) else None)
    if pwsh:
        env = dict(os.environ, STAFF_KIT_CHECK_PS1_PATHS=json.dumps(scripts, ensure_ascii=True))
        run_powershell(pwsh, ["-Command", PARSER], errors, f"PowerShell 구문과 5.1 호환 문법 점검 ({len(scripts)}개)", env)
        run_powershell(
            pwsh, ["-ExecutionPolicy", "Bypass", "-File", "tests/test_staffkit.ps1"],
            errors, "설치·업데이트·되돌리기·제거 시험", timeout=600,
        )
        for path in sorted((ROOT / "modules").glob("*/tests/*.ps1")):
            label = str(path.relative_to(ROOT))
            run_powershell(
                pwsh, ["-ExecutionPolicy", "Bypass", "-File", label], errors, f"모듈 시험 {label}",
                timeout={"Test-Roster-Change.ps1": 300, "Test-GroupAssign.ps1": 600}.get(path.name, 180),
            )
    elif options.release:
        errors.append("공개 점검은 pwsh가 있어야 PowerShell 구문과 설치·모듈 시험을 실행할 수 있습니다.")
    else:
        print("경고: pwsh가 없어 PowerShell 구문과 5.1 호환 문법 점검, 설치 시험과 모듈 시험을 건너뜁니다.")
    env = dict(os.environ)
    if pwsh:
        env["PATH"] = str(Path(pwsh).parent) + os.pathsep + env.get("PATH", "")
    result = subprocess.run(
        [sys.executable, "-m", "unittest", "discover", "-s", "tests", "-p", "test_check_kit.py"],
        cwd=ROOT, env=env, capture_output=True, encoding="utf-8", errors="replace", timeout=180,
    )
    if result.returncode:
        errors.append("공개 검사기 시험 실패.\n" + result.stdout + result.stderr)
    else:
        print("공개 검사기 시험 통과.")
    if errors:
        return show_errors(errors)
    print("키트 점검을 마쳤습니다.")
    return 0


def show_errors(errors):
    print(f"점검 실패 ({len(errors)}건)")
    for error in errors:
        print(f"- {error}")
    return 1


if __name__ == "__main__":
    sys.exit(main())
