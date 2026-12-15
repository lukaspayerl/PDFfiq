import json
import zipfile
import shutil
import tempfile

from pathlib import Path


class ProjectFormat:

    VERSION = 1

    @staticmethod
    def save_project(project_data, output_path):
        output_path = Path(output_path)

        if output_path.suffix.lower() != ".pdffiq":
            output_path = output_path.with_suffix(".pdffiq")

        output_path.parent.mkdir(parents=True, exist_ok=True)

        with tempfile.TemporaryDirectory() as temp:
            temp = Path(temp)
            files_dir = temp / "documents"
            files_dir.mkdir()

            data = dict(project_data)
            documents = []

            for index, document in enumerate(
                data.get("documents", [])
            ):
                source = Path(document["path"])

                if not source.exists():
                    raise FileNotFoundError(source)

                destination = files_dir / (
                    f"document_{index + 1}.pdf"
                )

                shutil.copy2(source, destination)

                documents.append({
                    **document,
                    "path": f"documents/{destination.name}"
                })

            data["documents"] = documents
            data["version"] = ProjectFormat.VERSION

            manifest = temp / "project.json"
            manifest.write_text(
                json.dumps(data, indent=2),
                encoding="utf-8"
            )

            with zipfile.ZipFile(
                output_path, "w",
                compression=zipfile.ZIP_DEFLATED
            ) as archive:
                archive.write(manifest, "project.json")

                for file in files_dir.iterdir():
                    archive.write(
                        file,
                        f"documents/{file.name}"
                    )

        return str(output_path)

    @staticmethod
    def load_project(project_path, workspace_dir):
        workspace_dir = Path(workspace_dir)
        workspace_dir.mkdir(parents=True, exist_ok=True)

        with zipfile.ZipFile(project_path, "r") as archive:
            for info in archive.infolist():
                target = (workspace_dir / info.filename).resolve()

                if not target.is_relative_to(
                    workspace_dir.resolve()
                ):
                    raise ValueError("Unsafe project archive.")

            archive.extractall(workspace_dir)

        manifest = workspace_dir / "project.json"

        data = json.loads(manifest.read_text(encoding="utf-8"))

        for document in data.get("documents", []):
            document["path"] = str(
                workspace_dir / document["path"]
            )

        return data
