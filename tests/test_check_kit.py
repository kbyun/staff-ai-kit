"""PowerShell 호환 문법, 공개 파일과 개인정보 점검을 합성 자료로 시험합니다."""

import json
import os
from pathlib import Path
import shutil
import hashlib
import struct
import subprocess
import tempfile
import unittest
from unittest.mock import patch
import zlib

import check_kit
from check_kit import PARSER, ROOT


@unittest.skipUnless(shutil.which("pwsh"), "pwsh가 필요합니다.")
class PowerShellCompatibilityTest(unittest.TestCase):
    def parse(self, sources):
        with tempfile.TemporaryDirectory(prefix="staff-ps51-") as folder:
            paths = []
            for name, source in sources.items():
                path = Path(folder) / name
                path.write_text(source, encoding="utf-8-sig")
                paths.append(str(path))
            result = subprocess.run(
                [shutil.which("pwsh"), "-NoLogo", "-NoProfile", "-NonInteractive", "-Command", PARSER],
                cwd=ROOT, env=dict(os.environ, STAFF_KIT_CHECK_PS1_PATHS=json.dumps(paths)),
                capture_output=True, text=True, timeout=60,
            )
            return result

    def test_rejects_new_syntax_and_parameters(self):
        forbidden = {
            "ternary.ps1": "$x = $true ? 1 : 0",
            "null.ps1": "$x = $null ?? 1",
            "null-assignment.ps1": "$x ??= 1",
            "and.ps1": "Get-Item a && Get-Item b",
            "or.ps1": "Get-Item a || Get-Item b",
            "parallel.ps1": "1 | ForEach-Object -Parallel { $_ }",
            "hashtable.ps1": "'{}' | ConvertFrom-Json -AsHashtable",
            "join.ps1": "Join-Path a b c",
            "join-named.ps1": "Join-Path -Path a -ChildPath b c -ErrorAction Stop",
            "join-additional.ps1": "Join-Path a b -AdditionalChildPath c",
            "bytes.ps1": "Get-Content a -AsByteStream",
        }
        result = self.parse(forbidden)
        self.assertEqual(result.returncode, 1, result.stdout + result.stderr)
        for name in forbidden:
            self.assertIn(name + ":1: PowerShell 5.1", result.stdout)

    def test_allows_51_syntax_strings_and_comments(self):
        result = self.parse({
            "valid.ps1": """
# ?? ?: && || -Parallel ConvertFrom-Json -AsHashtable
$text = 'Get-Content -AsByteStream; Join-Path a b c'
$pattern = '\\?|a|b'
$path = Join-Path (Join-Path a b) c
$path = Join-Path -Path a -ChildPath b -ErrorAction Stop
if ($true) { $x = 1 } else { $x = 0 }
'{}' | ConvertFrom-Json
""",
        })
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)

    def test_also_reports_parse_errors(self):
        result = self.parse({"broken.ps1": "if ($true) {"})
        self.assertEqual(result.returncode, 1)
        self.assertIn("PowerShell 구문 오류", result.stdout)


class ReleasePrivacyTest(unittest.TestCase):
    def test_private_examples(self):
        dotted = ".".join(("10", "0", "0", "1"))
        examples = {
            "연락" + "010-" + "1234-" + "5678로": "전화번호",
            "연락" + "02" + "1234" + "5678로": "전화번호",
            "//" + "가짜서버/팀자료": "공유폴더 경로",
            "\\\\" + "가짜서버\\팀자료": "공유폴더 경로",
            "확인할 IP 주소: " + dotted: "사설 IP",
            "https://" + dotted + "/자료": "사설 IP",
            "서버 " + "fc00" + "::1234": "사설 IP",
            "연결 " + "fd12:3456" + "::5": "사설 IP",
            "주소 [" + "fe80" + "::1%en0]": "사설 IP",
            "보호할" + "합성단어": "금지어",
        }
        for value, match in examples.items():
            with self.subTest(match=match):
                self.assertIn(match, check_kit.privacy_matches(value, ("합성" + "단어",)))

    def test_benign_examples(self):
        dotted = ".".join(("10", "0", "0", "1"))
        examples = (
            "업무 도우미 버전 " + dotted,
            "버전은 " + dotted,
            '"version": "' + dotted + '"',
            "installer-v" + dotted + ".txt",
            "빌드 번호 " + dotted,
            "다섯 자리 항목 1." + dotted,
            "https://example.com/팀자료",
            "IPv6 문서 예시 " + "2001:db8" + "::1",
            "목록 번호 AB01012345678",
        )
        for value in examples:
            self.assertEqual(check_kit.privacy_matches(value, ()), [], value)

    def test_release_requires_external_denylist(self):
        with tempfile.TemporaryDirectory() as folder, patch.object(Path, "home", return_value=Path(folder)):
            errors = []
            self.assertEqual(check_kit.read_denylist(errors, release=True), ())
            self.assertIn("목록이 없습니다", errors[0])

    def test_release_checks_names_and_rejects_opaque_files(self):
        def chunk(kind, data):
            body = kind + data
            return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body))

        header = chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 0, 0, 0, 0))
        pixels = chunk(b"IDAT", zlib.compress(b"\0\0"))
        end = chunk(b"IEND", b"")
        png = b"\x89PNG\r\n\x1a\n" + header + pixels
        with tempfile.TemporaryDirectory() as folder, patch.object(check_kit, "ROOT", Path(folder)):
            root = Path(folder)
            private_name = "연락" + "010-" + "1234-" + "5678"
            (root / (private_name + ".md")).write_text("내용", encoding="utf-8")
            (root / "가짜민감이름").mkdir()
            (root / "숨긴자료.zip").write_bytes(b"PK\x03\x04")
            (root / "숨긴자료.xlsx").write_bytes(b"PK\x03\x04")
            (root / "파일위장.txt").write_bytes(b"PK\x03\x04")
            (root / "그림에추가정보.png").write_bytes(png + chunk(b"tEXt", b"Comment\0synthetic") + end)
            (root / "그림위장.png").write_bytes(b"\x89PNG\r\n\x1a\n" + header + chunk(b"IDAT", b"PK\x03\x04") + end)
            (root / "정상그림.png").write_bytes(png + end)
            (root / "정상문서.md").write_text("공개 설명", encoding="utf-8")
            (root / "확인안한그림.png").write_bytes(png + chunk(b"IDAT", zlib.compress(b"\0\1")) + end)
            approved = {"정상그림.png": hashlib.sha256(png + end).hexdigest()}
            errors = []
            with patch.object(check_kit, "APPROVED_IMAGES", approved):
                check_kit.check_files(("가짜" + "민감이름",), errors, release=True)
            findings = "\n".join(errors)
            self.assertIn("확인안한그림.png: 사람이 그림 내용을 확인한 기록이 없습니다", findings)
            self.assertEqual(findings.count("파일 또는 폴더 이름"), 2)
            self.assertNotIn(private_name, findings)
            self.assertNotIn("가짜" + "민감이름", findings)
            self.assertIn("숨긴자료.zip", findings)
            self.assertIn("숨긴자료.xlsx", findings)
            self.assertIn("파일위장.txt", findings)
            self.assertIn("그림에추가정보.png", findings)
            self.assertIn("그림위장.png", findings)
            self.assertNotIn("정상", findings)

    def test_disallowed_install_destinations(self):
        with tempfile.TemporaryDirectory() as folder, patch.object(check_kit, "ROOT", Path(folder)):
            root = Path(folder)
            module = root / "modules" / "sample"
            module.mkdir(parents=True)
            (module / "예시.md").write_text("공개 설명", encoding="utf-8")
            manifest = {
                "id": "sample", "name": "예시", "summary": "시험", "version": "0.1.0",
                "after_install": "시험", "requires": [], "needs": [], "skills": [], "org_files": [],
                "work_files": [
                    {"from": "예시.md", "to": target, "overwrite": overwrite}
                    for target, overwrite in (
                        ("결과/예시.md", False), (".상태\\예시.md", False), ("기관설정", False),
                        ("내설정/예시.md", True), ("내설정/다른예시.md", False),
                    )
                ],
            }
            (module / "module.json").write_text(json.dumps(manifest), encoding="utf-8")
            errors = []
            check_kit.check_modules(root / "modules", root / "bundles", errors)
            self.assertEqual(len(errors), 4, errors)
            self.assertTrue(all("work_files" in error for error in errors))


if __name__ == "__main__":
    unittest.main()
