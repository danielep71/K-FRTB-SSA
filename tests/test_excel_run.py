"""What tools/devbuild/excel_run.py does without Excel.

The command runs only on Windows with Excel. These tests check the rest: the
host record it writes is accepted by check_excel_run.py and names the
project's references, the record of a run that stops early, the Windows
description, the Excel bitness and Trust access it reads, the evidence folder
it empties, the PowerShell script that drives Excel, which is faked, and how
it reports the end of the Excel instance it started.
"""

from __future__ import annotations

import base64
import contextlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import types
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools" / "devbuild"))
sys.path.insert(0, str(ROOT / "tools"))

import check_excel_run  # noqa: E402
import excel_run  # noqa: E402

POLICY = check_excel_run.working_policy(ROOT)
# What the PowerShell script prints once Excel has started.
EXCEL_OUTPUT = ("EXCEL-VERSION=16.0\nEXCEL-BUILD=17928\n"
                "EXCEL-PATH=C:\\Program Files\\Microsoft Office\\root\\Office16\n"
                "EXCEL-AUTOMATION-SECURITY=2\nEXCEL-AUTOMATION-SECURITY-RUN=1\n")
TIME = re.compile(r"^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d[+-]\d\d:\d\d$")


def pe_header(machine: int) -> bytes:
    """The start of a Windows executable whose PE header names ``machine``."""
    return b"MZ" + bytes(0x3A) + (0x40).to_bytes(4, "little") + b"PE\0\0" + \
        machine.to_bytes(2, "little")


def fake_winreg(values: dict[str, object], failures: dict[str, type[OSError]]) -> object:
    """A stand-in for winreg: each value is found by a part of its path
    (hive\\key\\name); a path holding a part of ``failures`` raises that error, and
    any other path is missing (FileNotFoundError), as winreg reports them."""
    def query(handle: str, name: str) -> tuple[object, int]:
        path = f"{handle}\\{name}"
        for part, error in failures.items():
            if part in path:
                raise error(5, "Access is denied")
        for part, value in values.items():
            if part in path:
                return value, 4
        raise FileNotFoundError(2, "The system cannot find the file specified")
    return types.SimpleNamespace(
        HKEY_CURRENT_USER="HKEY_CURRENT_USER", HKEY_LOCAL_MACHINE="HKEY_LOCAL_MACHINE",
        OpenKey=lambda hive, key: contextlib.nullcontext(f"{hive}\\{key}"), QueryValueEx=query)


def read_host(path: Path) -> dict[str, str]:
    return dict(line.split("=", 1) for line in path.read_text(encoding="utf-8").splitlines())


class HostRecordTest(unittest.TestCase):
    def test_the_built_references_are_the_policy_references(self) -> None:
        self.assertEqual(sorted(excel_run.built_references()), sorted(POLICY.references))

    def test_the_record_passes_the_check_only_with_identity_by_rebuild(self) -> None:
        record = excel_run.host_record({
            "operator": "someone", "started": "2026-11-03T14:05:09+01:00",
            "finished": "2026-11-03T14:07:41+01:00",
            "windows": "Windows 11 Pro, version 24H2, OS build 26100.4061",
            "excel": "16.0 build 17928", "bitness": "64-bit", "automation_security": "ByUI",
            "automation_security_run": "Low", "vba_project_access": "NOT_TRUSTED",
            "references": "; ".join(excel_run.built_references()),
            "compile": check_excel_run.COMPILE_ON_DEMAND, "outcome": "PASS"})
        self.assertIn("compile=ON_DEMAND", record)
        self.assertIn("automation_security=ByUI\nautomation_security_run=Low\n", record)
        self.assertEqual([line.split("=")[0] for line in record.splitlines()],
                         list(excel_run.RECORD_FIELDS))
        with tempfile.TemporaryDirectory() as temporary:
            folder = Path(temporary)
            (folder / POLICY.host).write_text(record, encoding="utf-8")
            for rebuilt, expected in ((True, []), (False, ["compile=ON_DEMAND"])):
                with self.subTest(rebuilt=rebuilt):
                    evidence = check_excel_run.Evidence()
                    check_excel_run.check_host(folder, evidence, POLICY, rebuilt)
                    self.assertEqual(len(evidence.findings), len(expected), evidence.findings)
                    for text, finding in zip(expected, evidence.findings):
                        self.assertIn(text, finding)

    def test_the_times_of_the_cases_are_summed_by_phase(self) -> None:
        # The cases suite saves the milliseconds of each phase of each case (#143); the
        # run prints them summed by phase, with the slowest cases first.
        text = ("case\tkeep_ms\trun_ms\ttotal_ms\r\n"
                "first\t10\t20\t30\r\n"
                "second\t5\t95\t100\r\n"
                "broken\t1,5\t2\t3\r\n")
        summary = check_excel_run.timing_summary(text)
        self.assertEqual(summary, {"cases": 2, "skipped": 1,
                                   "phases_ms": {"keep_ms": 15, "run_ms": 115,
                                                 "total_ms": 130},
                                   "slowest": ["second=100", "first=30"]})
        self.assertEqual(excel_run.timing_line(text),
                         "timing: 2 case(s); keep_ms=15; run_ms=115; total_ms=130; "
                         "slowest: second=100, first=30")
        self.assertEqual(check_excel_run.timing_summary("")["cases"], 0)
        self.assertEqual(excel_run.timing_line("case\ttotal_ms\n"),
                         "timing: 0 case(s); total_ms=0; slowest: none")

    def test_windows_is_described_as_winver_shows_it(self) -> None:
        values = {"ProductName": "Windows 10 Pro", "DisplayVersion": "24H2",
                  "CurrentBuild": "26100", "UBR": 4061}
        self.assertEqual(excel_run.describe_windows(values),
                         "Windows 11 Pro, version 24H2, OS build 26100.4061")
        older = {"ProductName": "Windows 10 Enterprise", "DisplayVersion": "22H2",
                 "CurrentBuild": "19045", "UBR": 5247}
        self.assertEqual(excel_run.describe_windows(older),
                         "Windows 10 Enterprise, version 22H2, OS build 19045.5247")
        self.assertEqual(excel_run.describe_windows({"ProductName": "Windows 10 Pro"}),
                         "Windows 10 Pro")

    def test_a_value_not_read_is_unknown(self) -> None:
        record = excel_run.host_record({"operator": "someone", "outcome": "UNAVAILABLE"})
        self.assertIn("excel=UNKNOWN\n", record)
        self.assertIn("automation_security=UNKNOWN\n", record)

    def test_the_bitness_is_read_from_the_executable_header(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            path = Path(temporary) / "EXCEL.EXE"
            for data, expected in ((pe_header(0x8664), "64-bit"), (pe_header(0x014C), "32-bit"),
                                   (pe_header(0x0200), "UNKNOWN"), (b"not a program", "UNKNOWN")):
                with self.subTest(expected=expected):
                    path.write_bytes(data)
                    self.assertEqual(excel_run.executable_bitness(path), expected)
            self.assertEqual(excel_run.executable_bitness(Path(temporary) / "absent.exe"),
                             "UNKNOWN")

    def test_trust_access_is_read_with_a_policy_first(self) -> None:
        user = r"HKEY_CURRENT_USER\Software\Microsoft\Office\16.0\Excel\Security\AccessVBOM"
        policy = (r"HKEY_CURRENT_USER\Software\Policies\Microsoft\Office\16.0\Excel"
                  r"\Security\AccessVBOM")
        for values, expected in (({}, "NOT_TRUSTED"), ({user: 1}, "TRUSTED"),
                                 ({user: 0}, "NOT_TRUSTED"), ({user: 1, policy: 0}, "NOT_TRUSTED")):
            with self.subTest(values=values):
                def read(hive: str, key: str, name: str,
                         values: dict[str, int] = values) -> object | None:
                    return values.get(f"{hive}\\{key}\\{name}")
                self.assertEqual(excel_run.vba_project_access("16.0", read), expected)

    def test_a_failed_registry_read_is_unknown_never_a_lower_setting(self) -> None:
        # Only a missing key or value falls through to the next location; a read that
        # fails at any of them leaves the setting unknown.
        for failing in ("HKEY_CURRENT_USER\\Software\\Policies", "HKEY_LOCAL_MACHINE",
                        "HKEY_CURRENT_USER\\Software\\Microsoft"):
            with self.subTest(failing=failing):
                with mock.patch.dict(sys.modules, {"winreg": fake_winreg(
                        {r"HKEY_CURRENT_USER\Software\Microsoft": 1},
                        {failing: PermissionError})}):
                    self.assertEqual(excel_run.vba_project_access("16.0"), "UNKNOWN")
        with mock.patch.dict(sys.modules, {"winreg": fake_winreg({}, {"HKEY": PermissionError})}):
            self.assertEqual(excel_run.vba_project_access("16.0"), "UNKNOWN")
        with mock.patch.dict(sys.modules, {"winreg": fake_winreg(
                {r"HKEY_CURRENT_USER\Software\Microsoft": 1}, {})}):
            self.assertEqual(excel_run.vba_project_access("16.0"), "TRUSTED")

    def test_a_failed_windows_read_is_unknown_not_a_shorter_description(self) -> None:
        values = {"ProductName": "Windows 10 Pro", "CurrentBuild": "26100", "UBR": 4061}
        with mock.patch.dict(sys.modules, {"winreg": fake_winreg(values, {})}):
            # A value that is absent is left out, as on a Windows without DisplayVersion.
            self.assertEqual(excel_run.windows_found(), "Windows 11 Pro, OS build 26100.4061")
        with mock.patch.dict(sys.modules, {"winreg": fake_winreg(
                values, {"UBR": PermissionError})}):
            self.assertEqual(excel_run.windows_found(), "UNKNOWN")

    def test_the_excel_fields_come_from_what_the_script_prints(self) -> None:
        with mock.patch.object(excel_run, "executable_bitness", return_value="64-bit") as bits, \
                mock.patch.object(excel_run, "vba_project_access", return_value="NOT_TRUSTED"):
            fields = excel_run.excel_host("noise\n" + EXCEL_OUTPUT)
        self.assertEqual(fields, {"excel": "16.0 build 17928", "bitness": "64-bit",
                                  "automation_security": "ByUI",
                                  "automation_security_run": "Low",
                                  "vba_project_access": "NOT_TRUSTED"})
        self.assertEqual(bits.call_args.args[0].name, "EXCEL.EXE")
        self.assertEqual(excel_run.excel_host("EXCEL-AUTOMATION-SECURITY=9"),
                         {"excel": "", "bitness": "", "automation_security": "",
                          "automation_security_run": ""})

    def test_how_excel_ended_comes_from_what_the_script_prints(self) -> None:
        for result in excel_run.QUIT_RESULTS:
            with self.subTest(result=result):
                output = EXCEL_OUTPUT + f"EXCEL-QUIT={result}\r\nEXCEL-RUN=DONE\n"
                self.assertEqual(excel_run.excel_quit(output), result)
                self.assertTrue(excel_run.quit_line(result).startswith(
                    f"excel-quit: {result} ("))
        # No line (Excel did not start, or PowerShell stopped first) or another value.
        self.assertEqual(excel_run.excel_quit(EXCEL_OUTPUT), "UNKNOWN")
        self.assertEqual(excel_run.excel_quit("EXCEL-QUIT=KILLED"), "UNKNOWN")
        self.assertIn("close it yourself", excel_run.quit_line("SURVIVED"))
        # The line is not a field of the host record.
        self.assertEqual(excel_run.excel_host("EXCEL-QUIT=STOPPED"),
                         {"excel": "", "bitness": "", "automation_security": "",
                          "automation_security_run": ""})

    def test_the_report_holds_how_excel_ended_after_the_outcome(self) -> None:
        report = "Candidate commit: abc\nOutcome: PASS\nBinding: VERIFIED\nexcel-run: PASS"
        self.assertEqual(excel_run.with_quit(report, "STOPPED").splitlines(),
                         ["Candidate commit: abc", "Outcome: PASS",
                          excel_run.quit_line("STOPPED"), "Binding: VERIFIED",
                          "excel-run: PASS"])

    def test_the_tool_reads_the_macro_settings_and_never_writes_them(self) -> None:
        source = (ROOT / "tools/devbuild/excel_run.py").read_text(encoding="utf-8")
        for call in ("SetValue", "CreateKey", "DeleteValue", "DeleteKey"):
            self.assertNotIn(call, source)


class EvidenceFolderTest(unittest.TestCase):
    def test_a_folder_under_test_results_is_emptied(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            folder = root / "test-results" / "excel-run"
            (folder / "exported").mkdir(parents=True)
            (folder / "examples.log").write_text("old", encoding="utf-8")
            excel_run.prepare(folder, root)
            self.assertEqual(list(folder.iterdir()), [])

    def test_another_non_empty_folder_is_refused_and_kept(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            folder = root / "elsewhere"
            folder.mkdir()
            (folder / "keep.txt").write_text("mine", encoding="utf-8")
            with self.assertRaisesRegex(excel_run.RunError, "not empty"):
                excel_run.prepare(folder, root)
            self.assertTrue((folder / "keep.txt").is_file())
            new = root / "new"
            excel_run.prepare(new, root)
            self.assertTrue(new.is_dir())


class PowerShellTest(unittest.TestCase):
    script = excel_run.powershell_script(Path(r"C:\Dev\it's\Workbook-development.xlsm"),
                                         Path(r"C:\Dev\run"), Path(r"C:\Dev\tests\fixtures"),
                                         [f"TEST_Examples.{POLICY.entry_point}"],
                                         "TEST_Harness.LastResult", 300)

    def test_the_workbook_is_opened_read_only_and_never_saved(self) -> None:
        self.assertIn("$excel.Workbooks.Open($workbookPath, 0, $true)", self.script)
        self.assertIn("$book.Close($false)", self.script)
        self.assertIn("$excel.Quit()", self.script)
        self.assertNotIn(".Save", self.script)
        # Nothing reaches the VBA project, so no Trust access is needed.
        self.assertNotIn("VBProject", self.script)

    def test_macros_are_enabled_in_its_own_instance_only(self) -> None:
        # A policy may open the workbook with macros disabled (HB-02). The script reads
        # AutomationSecurity for the host record, then sets it to Low in the instance it
        # started, before it opens the workbook, so nobody clicks Enable Content (HB-18).
        # That is its only assignment: it writes no registry value or other setting.
        found = self.script.index('Write-Output ("EXCEL-AUTOMATION-SECURITY=" + [int]$excel.'
                                  'AutomationSecurity)')
        assignments = re.findall(r"^\s*(\S*AutomationSecurity)\s*=\s*(\S+)\s*$", self.script,
                                 re.I | re.M)
        self.assertEqual(assignments, [("$excel.AutomationSecurity", "1")])
        assigned = self.script.index("$excel.AutomationSecurity = 1")
        printed = self.script.index('Write-Output ("EXCEL-AUTOMATION-SECURITY-RUN=" + '
                                    '[int]$excel.AutomationSecurity)')
        self.assertLess(found, assigned)
        self.assertLess(assigned, printed)
        self.assertLess(printed, self.script.index("$excel.Workbooks.Open("))
        for name in ("Set-ItemProperty", "New-ItemProperty", "HKCU:", "HKLM:", "reg add"):
            self.assertNotIn(name, self.script)

    def test_a_person_can_still_enable_the_macros(self) -> None:
        # Where the macros are still disabled, the script waits for Enable Content.
        self.assertNotIn("AccessVBOM", self.script)
        probe = self.script.index("[void]$excel.Run($prefix + 'TEST_Harness.LastResult')")
        opened = self.script.index("$excel.Workbooks.Open(")
        run = self.script.index(f"$excel.Run($prefix + 'TEST_Examples.{POLICY.entry_point}'")
        self.assertLess(opened, probe)
        self.assertLess(probe, run)
        self.assertIn("$deadline = (Get-Date).AddSeconds(300)", self.script)
        self.assertIn("Start-Sleep -Seconds 2", self.script)
        self.assertIn('$failure = "NOT-ENABLED"', self.script)
        self.assertIn("exit 4", self.script)

    def test_a_picture_of_the_cover_is_saved_before_the_suites_run(self) -> None:
        # Once the macros run, the script prints the sheet the workbook opened on and
        # exports the Cover as PDF into the evidence folder, before the first suite
        # writes its outputs; a failure of the export is printed and stops nothing.
        probe = self.script.index("[void]$excel.Run($prefix + 'TEST_Harness.LastResult')")
        opened = self.script.index('Write-Output ("EXCEL-OPENED-ON=" + $sheet.Name)')
        export = self.script.index(f"$cover.ExportAsFixedFormat(0, (Join-Path $evidence "
                                   f"'{excel_run.COVER_PICTURE}'))")
        run = self.script.index(f"$excel.Run($prefix + 'TEST_Examples.{POLICY.entry_point}'")
        self.assertLess(probe, opened)
        self.assertLess(opened, export)
        self.assertLess(export, run)
        self.assertIn(f"$book.Worksheets.Item('{excel_run.COVER_SHEET}')", self.script)
        block = self.script[opened:run]
        self.assertIn('Write-Output ("EXCEL-COVER=FAILED; " + $_.Exception.Message)', block)
        self.assertNotIn("$failure", block)

    def test_the_sheets_of_the_cover_picture_are_released_before_the_suites_run(self) -> None:
        # Excel does not exit after Quit while the script holds one of its objects, so
        # the sheet it opened on and the Cover are released in a finally, saved or not,
        # and no variable still refers to them when the suites run and Excel quits.
        opened = self.script.index("$sheet = $book.ActiveSheet")
        cover = self.script.index(f"$cover = $book.Worksheets.Item('{excel_run.COVER_SHEET}')")
        release = self.script.index(
            "[void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($held)")
        run = self.script.index(f"$excel.Run($prefix + 'TEST_Examples.{POLICY.entry_point}'")
        quit = self.script.index("$excel.Quit()")
        self.assertLess(opened, cover)
        self.assertLess(cover, release)
        self.assertLess(release, run)
        self.assertLess(run, quit)
        block = self.script[self.script.rindex("} finally {", 0, release):run]
        self.assertIn("foreach ($held in @($sheet, $cover))", block)
        for name in ("$held", "$sheet", "$cover"):
            self.assertIn(f"{name} = $null", block)
        self.assertNotIn("$book.ActiveSheet.Name", self.script)

    def test_the_cover_line_says_where_the_workbook_opened_and_the_picture_is(self) -> None:
        self.assertEqual(excel_run.cover_line("EXCEL-OPENED-ON=Cover\nEXCEL-COVER=SAVED\n"),
                         f"cover: opened on Cover; picture saved as {excel_run.COVER_PICTURE}: "
                         "look at it")
        self.assertEqual(excel_run.cover_line("EXCEL-OPENED-ON=Home\nEXCEL-COVER=FAILED; no\n"),
                         "cover: opened on Home; no picture (FAILED; no)")
        self.assertEqual(excel_run.cover_line(EXCEL_OUTPUT), "")

    def test_each_way_the_run_ends_has_its_exit_code(self) -> None:
        for code in excel_run.OUTCOME_BY_EXIT:
            if code:
                self.assertIn(f"exit {code}", self.script)
        self.assertEqual(set(excel_run.OUTCOME_BY_EXIT.values()) - set(check_excel_run.OUTCOMES),
                         set())
        self.assertIn('if ($null -eq $excel) { "UNAVAILABLE" } else { "INCOMPLETE" }',
                      self.script)

    def test_the_process_of_the_instance_it_starts_is_recorded(self) -> None:
        # From the window of the instance New-Object created, never by a process name,
        # and before the workbook opens.
        created = self.script.index("$excel = New-Object -ComObject Excel.Application")
        window = self.script.index("$window = [IntPtr][int64]$excel.Hwnd")
        found = self.script.index(
            "[void][ExcelRunWindow]::GetWindowThreadProcessId($window, [ref]$windowProcess)")
        start = self.script.index(
            "$excelStart = (Get-Process -Id ([int]$windowProcess)).StartTime")
        opened = self.script.index("$excel.Workbooks.Open(")
        self.assertLess(created, window)
        self.assertLess(window, found)
        self.assertLess(found, start)
        self.assertLess(start, opened)
        self.assertIn("public static extern uint GetWindowThreadProcessId(IntPtr window, "
                      "out uint processId);", self.script)
        # A failure to read them leaves them unknown and does not stop the run.
        self.assertIn("} catch {\n        $excelId = $null\n        $excelStart = $null\n"
                      "    }", self.script)

    def test_after_quit_only_the_recorded_process_is_ended_past_the_wait(self) -> None:
        quit_ = self.script.index("$excel.Quit()")
        released = self.script.index("FinalReleaseComObject($excel)")
        wait = self.script.index(f"$process.WaitForExit({excel_run.QUIT_WAIT * 1000})")
        guard = self.script.index("if ($process.ProcessName -ne 'EXCEL' -or "
                                  "$process.StartTime -ne $excelStart) {")
        stop = self.script.index("Stop-Process -InputObject $process -Force")
        self.assertLess(quit_, released)
        self.assertLess(released, wait)
        self.assertLess(wait, guard)
        self.assertLess(guard, stop)
        self.assertIn("$process = Get-Process -Id $excelId -ErrorAction SilentlyContinue",
                      self.script)
        self.assertIn("$process.Refresh()", self.script)
        self.assertIn(f"$ended = $process.WaitForExit({excel_run.STOP_WAIT * 1000})",
                      self.script)
        # The workbook is released too, so that no reference keeps Excel running.
        self.assertIn("FinalReleaseComObject($book)", self.script)
        # The wait runs even when closing failed.
        self.assertIn("    } finally {\n        # Runs even when closing failed.", self.script)
        # One process, by its id: never by a name, never all Excel processes.
        self.assertEqual(self.script.count("Stop-Process"), 1)
        for call in ("-Name", "taskkill", "Get-Process EXCEL", "Get-Process -ProcessName",
                     ".Kill("):
            self.assertNotIn(call, self.script)
        self.assertIn('if ($started) { Write-Output ("EXCEL-QUIT=" + $quit) }', self.script)

    def test_the_wait_after_quit_is_bounded_by_its_argument(self) -> None:
        script = excel_run.powershell_script(Path(r"C:\Dev\Workbook-development.xlsm"),
                                             Path(r"C:\Dev\run"), Path(r"C:\Dev\fixtures"),
                                             ["TEST_Examples.CertifyExamples"],
                                             "TEST_Harness.LastResult", 300, quit_wait=5)
        self.assertIn("$process.WaitForExit(5000)", script)
        self.assertNotIn(f"WaitForExit({excel_run.QUIT_WAIT * 1000})", script)

    def test_the_guides_state_the_wait_after_quit(self) -> None:
        for guide in ("SECURITY.md", "INSTALLATION.md"):
            with self.subTest(guide=guide):
                text = " ".join((ROOT / guide).read_text(encoding="utf-8").split())
                self.assertIn(f"still running {excel_run.QUIT_WAIT} seconds", text)

    def test_every_result_the_script_prints_is_known(self) -> None:
        tail = self.script[self.script.index('$quit = "UNKNOWN"'):]
        printed = set(re.findall(r'\$quit = "([A-Z]+)"', tail)) | set(
            re.findall(r'\{ "([A-Z]+)" \}', tail))
        # The script that ends the instance after a timeout prints the others.
        ending = excel_run.end_script(1, 2)
        printed |= set(re.findall(r'"EXCEL-QUIT=([A-Z]+)"', ending)) | set(
            re.findall(r'\{ "([A-Z]+)" \}', ending))
        self.assertEqual(printed, set(excel_run.QUIT_RESULTS))

    def test_the_script_prints_the_process_it_may_have_to_end(self) -> None:
        # Printed once the id and the start time are known, before anything can stop the
        # run, so that a timeout, which ends PowerShell, leaves them in its output.
        printed = self.script.index(
            'Write-Output ("EXCEL-PROCESS=" + $excelId + ";" + '
            '$excelStart.ToUniversalTime().Ticks)')
        self.assertLess(self.script.index("$excelStart = (Get-Process"), printed)
        self.assertLess(printed, self.script.index('Write-Output ("EXCEL-VERSION="'))
        self.assertLess(printed, self.script.index("$excel.Workbooks.Open"))
        self.assertIn("if ($null -ne $excelId -and $null -ne $excelStart) {\n        "
                      'Write-Output ("EXCEL-PROCESS="', self.script)

    def test_the_process_of_the_run_is_read_from_what_the_script_prints(self) -> None:
        output = EXCEL_OUTPUT + "EXCEL-PROCESS=15880;639000000000000000\r\n"
        self.assertEqual(excel_run.excel_process(output), (15880, 639000000000000000))
        self.assertIsNone(excel_run.excel_process(EXCEL_OUTPUT))
        for line in ("EXCEL-PROCESS=;1", "EXCEL-PROCESS=1;", "EXCEL-PROCESS=1", "EXCEL-PROCESS=a;1",
                     "EXCEL-PROCESS=-1;1", "EXCEL-PROCESS=1;2;3"):
            with self.subTest(line=line):
                self.assertIsNone(excel_run.excel_process(line))
        # The process is not a field of the host record.
        self.assertNotIn("PROCESS", excel_run.excel_host("EXCEL-PROCESS=1;2"))

    def test_after_a_timeout_only_the_recorded_process_is_ended(self) -> None:
        script = excel_run.end_script(15880, 639000000000000000)
        guard = script.index("$process.ProcessName -ne 'EXCEL'")
        ticks = script.index("$process.StartTime.ToUniversalTime().Ticks -ne 639000000000000000")
        stop = script.index("Stop-Process -InputObject $process -Force")
        self.assertIn("Get-Process -Id 15880 -ErrorAction SilentlyContinue", script)
        self.assertLess(guard, stop)
        self.assertLess(ticks, stop)
        self.assertIn(f"$process.WaitForExit({excel_run.STOP_WAIT * 1000})", script)
        # One process, by its id and its start time: never by a name, never every Excel.
        self.assertEqual(script.count("Stop-Process"), 1)
        for call in ("-Name", "taskkill", "Get-Process EXCEL", "Get-Process -ProcessName",
                     ".Kill("):
            self.assertNotIn(call, script)

    def test_progress_records_do_not_reach_the_output(self) -> None:
        self.assertIn("$ProgressPreference = 'SilentlyContinue'", self.script)

    def test_the_entry_point_runs_with_both_folders(self) -> None:
        self.assertIn(f"$excel.Run($prefix + 'TEST_Examples.{POLICY.entry_point}', $evidence, "
                      "$fixtures)", self.script)
        self.assertIn(r"$evidence = 'C:\Dev\run'", self.script)
        self.assertIn(r"$fixtures = 'C:\Dev\tests\fixtures'", self.script)
        # A quote in a path is doubled, so a path cannot end the literal.
        self.assertIn(r"$workbookPath = 'C:\Dev\it''s\Workbook-development.xlsm'", self.script)

    def test_every_suite_runs_even_after_one_fails(self) -> None:
        script = excel_run.powershell_script(Path(r"C:\Dev\Workbook-development.xlsm"),
                                             Path(r"C:\Dev\run"), Path(r"C:\Dev\fixtures"),
                                             ["TEST_Examples.CertifyExamples",
                                              "TEST_Project.CertifyProject"],
                                             "TEST_Harness.LastResult", 300)
        first = script.index("$excel.Run($prefix + 'TEST_Examples.CertifyExamples'")
        second = script.index("$excel.Run($prefix + 'TEST_Project.CertifyProject'")
        self.assertLess(first, second)
        # Each call has its own catch, and only the first failure is kept.
        self.assertEqual(script.count("if (-not $failure) { $failure = "), 2)
        # Added after the suites the working policy already lists, whatever they are.
        data = json.loads((ROOT / check_excel_run.POLICY).read_text(encoding="utf-8"))
        listed = [f"{Path(item['source']).stem}.{item['certification_entry_point']}"
                  for item in data["suites"]]
        data["suites"].append({
            "name": "added-project", "source": "tests/modules/TEST_AddedProject.bas",
            "certification_entry_point": "CertifyAddedProject", "expected_cases": 1,
            "expected_assertions": 1, "log": "added-project.log",
            "certification_log": "added-project-certification.log"})
        policy = check_excel_run.parse_policy(json.dumps(data))
        self.assertEqual(excel_run.entry_points(policy),
                         [f"{Path(POLICY.suite_source).stem}.{POLICY.entry_point}", *listed,
                          "TEST_AddedProject.CertifyAddedProject"])

    def test_the_command_is_encoded_and_skips_the_profile(self) -> None:
        text = excel_run.encoded(self.script)
        self.assertEqual(base64.b64decode(text).decode("utf-16-le"), self.script)
        with mock.patch.object(subprocess, "run") as run:
            run.return_value = subprocess.CompletedProcess([], 0, "EXCEL-RUN=DONE", "")
            self.assertEqual(excel_run.run_excel(self.script, 5), (0, "EXCEL-RUN=DONE"))
        command = run.call_args.args[0]
        self.assertEqual(command[:4], ["powershell.exe", "-NoProfile", "-NonInteractive",
                                       "-EncodedCommand"])
        self.assertNotIn("Bypass", command)


class CommandTest(unittest.TestCase):
    def stopped(self, run: mock.Mock, error: str, outcome: str,
                quit: str = "UNKNOWN") -> dict[str, str]:
        """The host record a run that stops early leaves, with PowerShell faked by ``run``;
        the output says how Excel ended (``quit``)."""
        built = mock.Mock(commit="a" * 40, clean=True)
        folder = ROOT / "test-results" / "excel-run-unit-test"
        try:
            with mock.patch("excel_run.build_workbook.build", return_value=built), \
                    mock.patch.object(subprocess, "run", run), \
                    mock.patch.object(excel_run, "windows_version",
                                      return_value="Windows 11 Pro, version 24H2"), \
                    mock.patch.object(excel_run, "executable_bitness", return_value="64-bit"), \
                    mock.patch.object(excel_run, "vba_project_access",
                                      return_value="NOT_TRUSTED"), \
                    mock.patch("excel_run.check_excel_run.check") as check, \
                    redirect_stdout(io.StringIO()) as output:
                with self.assertRaisesRegex(excel_run.RunError, error):
                    excel_run.record(ROOT, folder, 600, 300, "Operator Name")
            check.assert_not_called()
            self.assertIn("click Enable Content", output.getvalue())
            self.assertIn(f"outcome={outcome}", output.getvalue())
            self.assertIn(excel_run.quit_line(quit), output.getvalue())
            host = read_host(folder / POLICY.host)
            evidence = check_excel_run.Evidence()
            check_excel_run.check_host(folder, evidence, POLICY, rebuilt=True)
        finally:
            shutil.rmtree(folder, ignore_errors=True)
        self.assertEqual(list(host), list(excel_run.RECORD_FIELDS))
        self.assertEqual((host["outcome"], host["operator"]), (outcome, "Operator Name"))
        self.assertRegex(host["started"], TIME)
        self.assertRegex(host["finished"], TIME)
        self.assertEqual(host["windows"], "Windows 11 Pro, version 24H2")
        # The record is valid, and evidence of its outcome only.
        self.assertEqual(evidence.findings, [f"host.txt: outcome={outcome}: the record is "
                                             f"evidence of a run that ended {outcome}, never "
                                             "of a pass"])
        return host

    def test_macros_never_enabled_leave_a_record_of_that_outcome(self) -> None:
        run = mock.Mock(return_value=subprocess.CompletedProcess(
            [], excel_run.NOT_ENABLED,
            EXCEL_OUTPUT + "EXCEL-QUIT=EXITED\nEXCEL-RUN=NOT-ENABLED", ""))
        host = self.stopped(run, "not enabled within 300 s", "NOT_ENABLED", "EXITED")
        self.assertEqual((host["excel"], host["bitness"], host["automation_security"],
                          host["vba_project_access"]),
                         ("16.0 build 17928", "64-bit", "ByUI", "NOT_TRUSTED"))

    def test_a_timeout_leaves_a_record_of_that_outcome(self) -> None:
        run = mock.Mock(side_effect=subprocess.TimeoutExpired([], 600, output=EXCEL_OUTPUT))
        host = self.stopped(run, "did not finish within 600 s", "EXECUTION_TIMEOUT")
        self.assertEqual(host["automation_security"], "ByUI")

    def timed_out(self, answer: object) -> tuple[mock.Mock, str]:
        """A run that reaches its timeout after printing its process, then the answer of
        the second PowerShell, which ends that process: the calls made, and the quit line."""
        printed = EXCEL_OUTPUT + "EXCEL-PROCESS=15880;639000000000000000\n"
        run = mock.Mock(side_effect=[subprocess.TimeoutExpired([], 600, output=printed),
                                     answer])
        self.stopped(run, "did not finish within 600 s", "EXECUTION_TIMEOUT",
                     quit="TIMEDOUT")
        return run, printed

    def test_a_timeout_ends_the_excel_the_run_started_and_says_so(self) -> None:
        run, _ = self.timed_out(subprocess.CompletedProcess(
            [], 0, "EXCEL-QUIT=TIMEDOUT\n", ""))
        self.assertEqual(run.call_count, 2)
        command = run.call_args.args[0]
        ending = base64.b64decode(command[-1]).decode("utf-16-le")
        self.assertEqual(ending, excel_run.end_script(15880, 639000000000000000))
        self.assertIn("ended the process of the instance it started, and no other",
                      excel_run.quit_line("TIMEDOUT"))

    def test_a_timeout_says_when_excel_could_not_be_ended_or_was_not_found(self) -> None:
        for answer, quit in (("EXCEL-QUIT=SURVIVED", "SURVIVED"),
                             ("EXCEL-QUIT=EXITED", "EXITED"), ("", "UNKNOWN")):
            with self.subTest(quit=quit):
                printed = EXCEL_OUTPUT + "EXCEL-PROCESS=15880;639000000000000000\n"
                run = mock.Mock(side_effect=[subprocess.TimeoutExpired([], 600, output=printed),
                                             subprocess.CompletedProcess([], 0, answer, "")])
                self.stopped(run, "did not finish within 600 s", "EXECUTION_TIMEOUT",
                             quit=quit)
        # The second PowerShell may not start or may not answer: nothing is claimed.
        for error in (FileNotFoundError("powershell.exe"),
                      subprocess.TimeoutExpired([], 60)):
            with self.subTest(error=type(error).__name__):
                run = mock.Mock(side_effect=[subprocess.TimeoutExpired(
                    [], 600, output=EXCEL_OUTPUT + "EXCEL-PROCESS=1;2\n"), error])
                self.stopped(run, "did not finish within 600 s", "EXECUTION_TIMEOUT",
                             quit="UNKNOWN")

    def test_a_timeout_before_the_process_is_known_ends_nothing(self) -> None:
        run = mock.Mock(side_effect=subprocess.TimeoutExpired([], 600, output=EXCEL_OUTPUT))
        self.stopped(run, "did not finish within 600 s", "EXECUTION_TIMEOUT")
        self.assertEqual(run.call_count, 1)

    def test_a_run_that_ends_without_a_timeout_ends_no_process_itself(self) -> None:
        run = mock.Mock(return_value=subprocess.CompletedProcess(
            [], excel_run.NOT_ENABLED,
            EXCEL_OUTPUT + "EXCEL-PROCESS=1;2\nEXCEL-QUIT=EXITED\nEXCEL-RUN=NOT-ENABLED", ""))
        self.stopped(run, "not enabled within 300 s", "NOT_ENABLED", "EXITED")
        self.assertEqual(run.call_count, 1)

    def test_excel_or_powershell_unavailable_leaves_a_record(self) -> None:
        missing = mock.Mock(side_effect=FileNotFoundError("powershell.exe"))
        host = self.stopped(missing, "PowerShell could not be started", "UNAVAILABLE")
        self.assertEqual(host["excel"], "UNKNOWN")
        no_excel = mock.Mock(return_value=subprocess.CompletedProcess(
            [], 5, "EXCEL-RUN=UNAVAILABLE; class not registered", ""))
        self.stopped(no_excel, "exit 5, outcome UNAVAILABLE", "UNAVAILABLE")
        opened = mock.Mock(return_value=subprocess.CompletedProcess(
            [], 6, EXCEL_OUTPUT + "EXCEL-RUN=INCOMPLETE; cannot open", ""))
        self.stopped(opened, "exit 6, outcome INCOMPLETE", "INCOMPLETE")

    def test_a_completed_run_prints_and_saves_how_excel_ended(self) -> None:
        built = mock.Mock(commit="a" * 40, clean=True)
        folder = ROOT / "test-results" / "excel-run-quit-unit-test"
        saved = folder.parent / f"{folder.name}-report.txt"
        run = mock.Mock(return_value=subprocess.CompletedProcess(
            [], 0, EXCEL_OUTPUT + "EXCEL-QUIT=STOPPED\nEXCEL-RUN=DONE", ""))
        evidence = check_excel_run.Evidence(host={"outcome": "PASS"}, binding="VERIFIED")
        try:
            with mock.patch("excel_run.build_workbook.build", return_value=built), \
                    mock.patch.object(subprocess, "run", run), \
                    mock.patch.object(excel_run, "windows_version", return_value="Windows 11"), \
                    mock.patch.object(excel_run, "executable_bitness", return_value="64-bit"), \
                    mock.patch.object(excel_run, "vba_project_access",
                                      return_value="NOT_TRUSTED"), \
                    mock.patch("excel_run.check_excel_run.check", return_value=evidence), \
                    redirect_stdout(io.StringIO()) as output:
                self.assertEqual(excel_run.record(ROOT, folder, 600, 300, "Operator Name"), 0)
            report = saved.read_text(encoding="utf-8").splitlines()
        finally:
            shutil.rmtree(folder, ignore_errors=True)
            saved.unlink(missing_ok=True)
        line = excel_run.quit_line("STOPPED")
        self.assertIn(line, output.getvalue())
        self.assertEqual(report[report.index(line) - 1], "Outcome: PASS")
        self.assertTrue(report[-1].startswith("excel-run: PASS"))

    def test_the_wait_for_enable_content_is_shorter_than_the_run(self) -> None:
        with redirect_stdout(io.StringIO()), mock.patch("sys.stderr", io.StringIO()), \
                self.assertRaises(SystemExit):
            excel_run.main(["--timeout", "300", "--enable-timeout", "300"])

    @unittest.skipIf(sys.platform == "win32", "checks the refusal off Windows")
    def test_off_windows_it_records_nothing(self) -> None:
        output = io.StringIO()
        with redirect_stdout(output):
            self.assertEqual(excel_run.main([]), 2)
        self.assertIn("SKIP", output.getvalue())

    def test_a_build_that_is_not_evidence_grade_stops_before_excel(self) -> None:
        built = mock.Mock(commit="a" * 40, clean=False)
        with mock.patch("excel_run.build_workbook.build", return_value=built), \
                mock.patch.object(excel_run, "run_excel") as run, \
                redirect_stdout(io.StringIO()):
            with self.assertRaisesRegex(excel_run.RunError, "local changes"):
                excel_run.record(ROOT, ROOT / "test-results" / "excel-run-test", 5)
        run.assert_not_called()


class SmokeTest(unittest.TestCase):
    """The smoke run: the suites it leaves out, how its logs are judged and what it reports."""

    def write_logs(self, folder: Path, count_change: int = 0, certified: bool = True) -> None:
        """The logs a smoke run leaves, which smoke_findings reads."""
        folder.mkdir(parents=True, exist_ok=True)
        status = "PASS" if certified else "FAIL"
        suites = [(POLICY.suite, POLICY.certification, None),
                  *((item.name, item.certification, item) for item in POLICY.project_suites
                    if item.smoke)]
        for name, certification, item in suites:
            (folder / certification).write_text(
                f"CERTIFY={name}\nCERTIFICATION={status}; suite={name}; "
                "completeness=COMPLETE; modes=1; failures=0\n", encoding="utf-8")
            if item is not None:
                (folder / item.log).write_text(
                    f"RESULT=PASS; suite={name}; operation=PASS; completeness=COMPLETE; "
                    f"cases={item.expected_cases + count_change}; "
                    f"assertions={item.expected_assertions}; failures=0; cleanup=PASS; "
                    "recovery=NONE\n", encoding="utf-8")

    def test_a_smoke_run_leaves_out_the_cases_suite_and_a_full_run_leaves_out_none(self) -> None:
        smoke = excel_run.entry_points(POLICY, smoke=True)
        full = excel_run.entry_points(POLICY)
        self.assertEqual([item for item in full if item not in smoke],
                         ["TEST_Cases.CertifyCases"])
        self.assertEqual(full, excel_run.entry_points(POLICY, smoke=False))
        self.assertEqual(smoke[:2], ["TEST_Examples.CertifyExamples", "TEST_Suite.CertifyCore"])

    def test_the_smoke_folder_is_not_the_folder_of_the_release_run(self) -> None:
        self.assertNotEqual(excel_run.SMOKE_EVIDENCE, excel_run.DEFAULT_EVIDENCE)
        self.assertEqual(excel_run.SMOKE_EVIDENCE.parts[0], "test-results")

    def test_a_smoke_run_that_passes_has_no_finding(self) -> None:
        folder = Path(tempfile.mkdtemp())
        try:
            self.write_logs(folder)
            self.assertEqual(excel_run.smoke_findings(folder, POLICY), [])
        finally:
            shutil.rmtree(folder, ignore_errors=True)

    def test_each_way_a_smoke_run_fails_is_a_finding(self) -> None:
        folder = Path(tempfile.mkdtemp())
        try:
            self.write_logs(folder, certified=False)
            failed = excel_run.smoke_findings(folder, POLICY)
            self.assertEqual(len(failed), 1 + len([i for i in POLICY.project_suites if i.smoke]))
            self.write_logs(folder, count_change=-1)
            counted = excel_run.smoke_findings(folder, POLICY)
            self.assertTrue(counted)
            self.assertTrue(all("cases=" in finding for finding in counted))
            (folder / POLICY.project_suites[-2].certification).unlink()
            self.assertTrue(any("not written" in finding
                                for finding in excel_run.smoke_findings(folder, POLICY)))
        finally:
            shutil.rmtree(folder, ignore_errors=True)

    def test_the_cases_suite_is_not_judged_by_a_smoke_run(self) -> None:
        folder = Path(tempfile.mkdtemp())
        try:
            self.write_logs(folder)
            self.assertFalse((folder / "cases.log").exists())
            self.assertEqual(excel_run.smoke_findings(folder, POLICY), [])
            evidence = check_excel_run.Evidence()
            runs = [(check_excel_run.Suite([], [], [], [], 1, 1), "cases",
                     {"NORMAL": "cases.log"})]
            check_excel_run.check_logs(folder, runs, evidence)
            # The check of the release needs the log of every suite, so this folder fails it.
            self.assertTrue(evidence.findings)
        finally:
            shutil.rmtree(folder, ignore_errors=True)

    def test_the_report_says_it_is_not_release_evidence(self) -> None:
        passed = excel_run.smoke_report([], ["cases"], 61.4, "PASS").splitlines()
        self.assertIn("SMOKE", passed[0])
        self.assertIn("not release evidence", passed[0])
        self.assertIn("Suites not run: cases", passed)
        self.assertTrue(passed[-1].startswith("excel-smoke: PASS"))
        failed = excel_run.smoke_report(["x: wrong"], [], 5, "FAIL").splitlines()
        self.assertIn("FAIL: x: wrong", failed)
        self.assertTrue(failed[-1].startswith("excel-smoke: FAIL"))

    def test_the_defaults_of_a_smoke_run_and_of_a_full_run_pass_the_argument_check(self) -> None:
        for arguments, expected in ((["--smoke"], (300, 120, True)), ([], (600, 300, False)),
                                    (["--smoke", "--timeout", "200"], (200, 120, True))):
            with self.subTest(arguments=arguments), \
                    mock.patch.object(os, "name", "nt"), \
                    mock.patch.object(excel_run, "record", return_value=0) as record:
                self.assertEqual(excel_run.main(arguments), 0)
            _, _, timeout, enable_timeout, _, smoke = record.call_args.args
            self.assertEqual((timeout, enable_timeout, smoke), expected)

    def test_an_enable_timeout_that_is_not_shorter_than_the_run_is_refused(self) -> None:
        for arguments in (["--smoke", "--enable-timeout", "300"],
                          ["--enable-timeout", "600"]):
            with self.subTest(arguments=arguments), \
                    mock.patch.object(os, "name", "nt"), \
                    redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()), \
                    self.assertRaises(SystemExit) as raised:
                excel_run.main(arguments)
            self.assertEqual(raised.exception.code, 2)

    def test_a_smoke_run_records_its_report_and_skips_the_full_check(self) -> None:
        built = mock.Mock(commit="a" * 40, clean=True)
        folder = ROOT / "test-results" / "excel-smoke-unit-test"
        saved = folder.parent / f"{folder.name}-report.txt"
        calls: list[str] = []

        def run(command: list[str], **_: object) -> subprocess.CompletedProcess[str]:
            calls.append(" ".join(command))
            self.write_logs(folder)
            return subprocess.CompletedProcess(
                [], 0, EXCEL_OUTPUT + "EXCEL-QUIT=EXITED\nEXCEL-RUN=DONE", "")
        try:
            with mock.patch("excel_run.build_workbook.build", return_value=built), \
                    mock.patch.object(subprocess, "run", run), \
                    mock.patch.object(excel_run, "windows_version", return_value="Windows 11"), \
                    mock.patch.object(excel_run, "executable_bitness", return_value="64-bit"), \
                    mock.patch.object(excel_run, "vba_project_access",
                                      return_value="NOT_TRUSTED"), \
                    mock.patch("excel_run.check_excel_run.check") as check, \
                    redirect_stdout(io.StringIO()) as output:
                self.assertEqual(excel_run.record(ROOT, folder, 300, 120, "Operator Name",
                                                  smoke=True), 0)
            report = saved.read_text(encoding="utf-8")
        finally:
            shutil.rmtree(folder, ignore_errors=True)
            saved.unlink(missing_ok=True)
        check.assert_not_called()
        self.assertIn("SMOKE RUN: not release evidence", report)
        self.assertIn(excel_run.quit_line("EXITED"), report)
        self.assertNotIn("CertifyCases", output.getvalue().splitlines()[1])
        self.assertTrue(report.rstrip().endswith("not an Excel run of the whole certification)"))


if __name__ == "__main__":
    unittest.main()
