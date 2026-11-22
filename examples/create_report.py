"""Weekly report: build a small docx from a structure and print its description."""

import os
import sys
import tempfile

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from docforge import create_docx, describe  # noqa: E402

with tempfile.TemporaryDirectory() as tmp:
    out = os.path.join(tmp, "report.docx")
    create_docx({
        "title": "Weekly report",
        "author": "Alfredo Ramos",
        "sections": [
            {"heading": "Summary", "level": 1,
             "paragraphs": ["All good this week. The pipeline ran green every day."]},
            {"heading": "Tasks", "level": 1,
             "paragraphs": ["What got done:"],
             "table": [["Task", "Status"], ["Build docforge", "Done"], ["Write tests", "Done"]]},
            {"heading": "Next week", "level": 2,
             "paragraphs": ["Ship the next forge project."]},
        ],
    }, out)
    print(describe(out))
