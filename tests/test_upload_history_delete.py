import gc
import os
import tempfile
import unittest

from fastapi import HTTPException

from app.api import server
from domain.historical.repository import HistoricalRepository


class TestUploadHistoryDelete(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.project_root = self.temp_dir.name
        self.uploads_dir = os.path.join(self.project_root, "uploads")
        os.makedirs(self.uploads_dir)
        self.repository = HistoricalRepository(
            os.path.join(self.project_root, "data", "history.db")
        )
        self.original_project_root = server.PROJECT_ROOT
        self.original_repository = server.orchestrator.repository
        server.PROJECT_ROOT = self.project_root
        server.orchestrator.repository = self.repository

    def tearDown(self):
        server.PROJECT_ROOT = self.original_project_root
        server.orchestrator.repository = self.original_repository
        self.repository = None
        gc.collect()
        self.temp_dir.cleanup()

    def _record_upload(self, saved_filename, saved_path):
        return self.repository.record_upload(
            original_filename="source.xlsx",
            saved_filename=saved_filename,
            saved_path=saved_path,
            file_size=1,
            detected_periods=["2026-07"],
            upserted_count=1,
        )

    def test_delete_removes_only_the_selected_stored_file_and_history(self):
        filename = "source_20261203_120000.xlsx"
        file_path = os.path.join(self.uploads_dir, filename)
        with open(file_path, "wb") as saved_file:
            saved_file.write(b"x")
        upload_id = self._record_upload(filename, os.path.join("uploads", filename))

        result = server.delete_upload_history(upload_id)

        self.assertTrue(result["success"])
        self.assertFalse(os.path.exists(file_path))
        self.assertIsNone(self.repository.get_upload_history_record(upload_id))

    def test_delete_rejects_files_outside_uploads_directory(self):
        filename = "outside.xlsx"
        file_path = os.path.join(self.project_root, filename)
        with open(file_path, "wb") as saved_file:
            saved_file.write(b"x")
        upload_id = self._record_upload(filename, filename)

        with self.assertRaises(HTTPException) as error:
            server.delete_upload_history(upload_id)

        self.assertEqual(error.exception.status_code, 400)
        self.assertTrue(os.path.exists(file_path))
        self.assertIsNotNone(self.repository.get_upload_history_record(upload_id))


if __name__ == "__main__":
    unittest.main()
