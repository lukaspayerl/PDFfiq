import json
from pathlib import Path


class Autosave:

    def __init__(self, save_path):
        self.save_path = Path(save_path)

    def save(self, data):
        self.save_path.parent.mkdir(
            parents=True, exist_ok=True
        )

        temporary = self.save_path.with_suffix(".tmp")

        temporary.write_text(
            json.dumps(data, indent=2),
            encoding="utf-8"
        )

        temporary.replace(self.save_path)

    def load(self):
        if not self.save_path.exists():
            return None

        return json.loads(
            self.save_path.read_text(encoding="utf-8")
        )

    def clear(self):
        if self.save_path.exists():
            self.save_path.unlink()
