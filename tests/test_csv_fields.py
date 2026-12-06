"""Run the production CsvField function in LibreOffice Basic VBA compatibility mode."""

import csv
import subprocess
import tempfile
from pathlib import Path
from xml.sax.saxutils import escape

MODULE = Path(__file__).resolve().parents[1] / "src" / "TableCsv.bas"
RUNNER = '''
Private Function PreserveLineBreaks(ByVal text As String) As String
    PreserveLineBreaks = Replace(Replace(text, vbCr, "{CR}"), vbLf, "{LF}")
End Function

Sub RunCases()
    Dim fileNumber As Integer
    Dim emptyCell As Variant

    fileNumber = FreeFile
    Open "{output}" For Output As #fileNumber
    Print #fileNumber, CsvField("plain") & "," & CsvField("a,b") & "," & _
        CsvField("He said ""hi""") & "," & PreserveLineBreaks(CsvField("first" & vbCrLf & "second"))
    Print #fileNumber, CsvField(emptyCell)
    Print #fileNumber, CsvField("0012") & "," & CsvField(CDbl(-12.5)) & "," & _
        CsvField(True) & "," & CsvField(False) & "," & CsvField(Null)
    Print #fileNumber, CsvField(ChrW(26085) & ChrW(26412)) & "," & _
        PreserveLineBreaks(CsvField("left" & vbCr & "right")) & "," & _
        PreserveLineBreaks(CsvField("left" & vbLf & "right"))
    On Error GoTo CellError
    Print #fileNumber, CsvField(CVErr(2042))
    Close #fileNumber
    Exit Sub

CellError:
    Print #fileNumber, Err.Description
    Close #fileNumber
End Sub
'''
XML_HEADER = '<?xml version="1.0" encoding="UTF-8"?>\n'
EXPECTED = [
    ["plain", "a,b", 'He said "hi"', "first\r\nsecond"],
    [""],
    ["0012", "-12.5", "TRUE", "FALSE", ""],
    ["日本", "left\rright", "left\nright"],
    ["Correct the cell errors in the table before exporting."],
]


def check_csv_fields():
    source = MODULE.read_text(encoding="ascii")
    field_function = source[source.index("Private Function CsvField") :]
    with tempfile.TemporaryDirectory() as directory:
        work = Path(directory)
        profile = work / "profile"
        office = ["soffice", f"-env:UserInstallation={profile.as_uri()}", "--headless"]
        subprocess.run(office + ["--terminate_after_init"], check=True, timeout=30)
        library = profile / "user" / "basic" / "Standard"
        result = work / "fields.csv"
        # LibreOffice omits Excel VBA's built-in vbObjectError constant.
        macro = (
            "Option VBASupport 1\nOption Explicit\n"
            "Private Const vbObjectError As Long = -2147221504\n"
            + field_function
        )
        macro += RUNNER.replace("{output}", result.as_posix())
        (library / "Module1.xba").write_text(
            XML_HEADER
            + '<script:module xmlns:script="http://openoffice.org/2000/script" '
            'script:name="Module1" script:language="StarBasic">'
            + escape(macro)
            + "</script:module>",
            encoding="utf-8",
        )
        subprocess.run(
            office + ["macro:///Standard.Module1.RunCases()"],
            check=True,
            timeout=30,
        )
        with result.open(encoding="utf-8", newline="") as output:
            actual = [
                [field.replace("{CR}", "\r").replace("{LF}", "\n") for field in row]
                for row in csv.reader(output, strict=True)
            ]
        if actual != EXPECTED:
            raise AssertionError(f"Expected {EXPECTED!r}, got {actual!r}")
    print(f"Passed {len(EXPECTED)} CSV field checks.")


if __name__ == "__main__":
    check_csv_fields()
