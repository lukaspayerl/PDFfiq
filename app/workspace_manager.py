from app.document_manager import DocumentManager
from app.storage.project_format import ProjectFormat


class WorkspaceManager:

    def __init__(self):
        self.manager = DocumentManager()
        self.project_name = "Untitled"
        self.annotations = []
        self.text_edits = []
        self.image_edits = []

    def add_pdf(self, path):
        return self.manager.add_document(path)

    def create_project_data(self):
        return {
            "name": self.project_name,
            "documents": [
                {"path": path}
                for path in self.manager.documents
            ],
            "pages": [
                {
                    "path": path,
                    "page_number": number
                }
                for path, number in self.manager.pages
            ],
            "annotations": self.annotations,
            "text_edits": self.text_edits,
            "image_edits": self.image_edits
        }

    def save(self, output_path):
        return ProjectFormat.save_project(
            self.create_project_data(),
            output_path
        )

    def load(self, project_path, workspace_dir):
        data = ProjectFormat.load_project(
            project_path,
            workspace_dir
        )

        self.project_name = data.get(
            "name", "Untitled"
        )

        self.manager.clear()

        for document in data.get("documents", []):
            self.manager.add_document(document["path"])

        self.manager.pages = [
            (page["path"], page["page_number"])
            for page in data.get("pages", [])
        ]

        self.annotations = data.get("annotations", [])
        self.text_edits = data.get("text_edits", [])
        self.image_edits = data.get("image_edits", [])

        return data
