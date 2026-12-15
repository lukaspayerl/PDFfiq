import subprocess
import shutil
from pathlib import Path


class OfficeConverter:

    @staticmethod
    def is_available():
        return shutil.which("soffice") is not None

    @staticmethod
    def convert(input_path, output_folder, output_format):
        executable = shutil.which("soffice")

        if not executable:
            raise RuntimeError(
                "LibreOffice is required for this conversion."
            )

        supported = {"doc", "docx", "pptx", "pdf", "odt"}

        if output_format.lower() not in supported:
            raise ValueError("Unsupported output format.")

        output_folder = Path(output_folder)
        output_folder.mkdir(parents=True, exist_ok=True)

        result = subprocess.run(
            [
                executable,
                "--headless",
                "--convert-to",
                output_format.lower(),
                "--outdir",
                str(output_folder),
                str(input_path)
            ],
            capture_output=True,
            text=True,
            timeout=180,
            check=False
        )

        if result.returncode != 0:
            raise RuntimeError(
                result.stderr or result.stdout
            )

        output = output_folder / (
            Path(input_path).stem + "." + output_format.lower()
        )

        if not output.exists():
            raise RuntimeError(
                "The converted document was not created."
            )

        return str(output)
