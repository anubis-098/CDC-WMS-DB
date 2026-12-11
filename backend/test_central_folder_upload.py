from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase, main
from unittest.mock import AsyncMock, patch

from fastapi import HTTPException
from fastapi.testclient import TestClient
from openpyxl import Workbook

import main as backend


def make_workbook(value: str = "data") -> bytes:
    workbook = Workbook()
    workbook.active["A1"] = value
    buffer = BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


class EditAccessTests(TestCase):
    def setUp(self):
        self.client = TestClient(backend.app)
        self.audit = patch.object(backend, "record_audit_event").start()
        backend.edit_tokens.clear()
        backend.pin_failures.clear()
        backend.pin_lockouts.clear()

    def tearDown(self):
        patch.stopall()

    def unlock(self, ip: str = "10.0.0.1") -> dict[str, str]:
        response = self.client.post("/auth/edit-pin", json={"pin": backend.EDIT_MODE_PIN}, headers={"X-Real-IP": ip})
        self.assertEqual(response.status_code, 200)
        return {"Authorization": f"Bearer {response.json()['access_token']}"}

    def test_changes_are_refused_without_a_pin_token(self):
        for method, url in [
            ("put", "/workspace/layout"),
            ("put", "/workspace/excel-sheet"),
            ("put", "/settings/dashboard"),
            ("put", "/dashboard/widgets"),
            ("post", "/file-server/sync"),
            ("post", "/file-server/upload"),
            ("post", "/upload/excel"),
            ("put", "/uploads/excel/some-id"),
            ("delete", "/uploads/excel/some-id"),
        ]:
            response = getattr(self.client, method)(url, headers={"Authorization": "Bearer forged"})
            self.assertEqual(response.status_code, 401, url)

    def test_reading_endpoints_stay_open_for_the_tv(self):
        with patch.object(backend, "read_excel_upload_data", side_effect=HTTPException(status_code=404)):
            response = self.client.post("/uploads/excel/x/cells", json={"sheet": "S", "cells": ["A1"]})
        self.assertNotEqual(response.status_code, 401)

    def test_repeated_wrong_pins_lock_out_that_address_only(self):
        for _ in range(backend.PIN_MAX_FAILURES):
            response = self.client.post("/auth/edit-pin", json={"pin": "0000"}, headers={"X-Real-IP": "10.0.0.9"})
            self.assertEqual(response.status_code, 401)
        blocked = self.client.post("/auth/edit-pin", json={"pin": backend.EDIT_MODE_PIN}, headers={"X-Real-IP": "10.0.0.9"})
        self.assertEqual(blocked.status_code, 429)
        self.unlock("10.0.0.10")

    def test_logout_revokes_the_token(self):
        headers = self.unlock()
        self.client.post("/auth/logout", headers=headers)
        self.assertEqual(self.client.put("/workspace/layout", headers=headers, json={}).status_code, 401)

    def test_upload_writes_into_central_folder_keeps_history_and_imports(self):
        headers = self.unlock()
        with TemporaryDirectory() as folder, \
                patch.multiple(backend, FILE_SERVER_SYNC_ENABLED=True, FILE_SERVER_PATH=folder, FILE_SERVER_MIRROR_URL=""), \
                patch.object(backend, "run_file_server_sync", new_callable=AsyncMock) as sync:
            sync.return_value = {"changed": True, "upload_id": "managed", "filename": "Daily.xlsx"}
            first = make_workbook("first")
            response = self.client.post("/file-server/upload", headers=headers, files={"file": ("Daily.xlsx", first, XLSX)})
            self.assertEqual(response.status_code, 200, response.text)
            self.assertEqual((Path(folder) / "Daily.xlsx").read_bytes(), first)
            sync.assert_awaited_with(force=True)

            second = make_workbook("second")
            response = self.client.post("/file-server/upload", headers=headers, files={"file": ("Daily.xlsx", second, XLSX)})
            self.assertEqual(response.status_code, 200, response.text)
            self.assertEqual((Path(folder) / "Daily.xlsx").read_bytes(), second)
            history = list((Path(folder) / backend.CENTRAL_HISTORY_DIRNAME).iterdir())
            self.assertEqual(len(history), 1)
            self.assertEqual(history[0].read_bytes(), first)
            self.assertEqual({p.name for p in Path(folder).iterdir()}, {backend.CENTRAL_HISTORY_DIRNAME, "Daily.xlsx"})

    def test_upload_rejects_files_that_are_not_workbooks(self):
        headers = self.unlock()
        with TemporaryDirectory() as folder, \
                patch.multiple(backend, FILE_SERVER_SYNC_ENABLED=True, FILE_SERVER_PATH=folder, FILE_SERVER_MIRROR_URL=""), \
                patch.object(backend, "run_file_server_sync", new_callable=AsyncMock) as sync:
            for name, data in [("fake.xlsx", b"not a zip"), ("notes.txt", make_workbook()), ("~$lock.xlsx", make_workbook())]:
                response = self.client.post("/file-server/upload", headers=headers, files={"file": (name, data, XLSX)})
                self.assertEqual(response.status_code, 400, name)
            self.assertEqual(list(Path(folder).iterdir()), [])
            sync.assert_not_awaited()

    def test_upload_waits_for_a_running_scheduled_sync(self):
        headers = self.unlock()
        with TemporaryDirectory() as folder, \
                patch.multiple(backend, FILE_SERVER_SYNC_ENABLED=True, FILE_SERVER_PATH=folder, FILE_SERVER_MIRROR_URL=""), \
                patch.object(backend, "run_file_server_sync", new_callable=AsyncMock) as sync, \
                patch.object(backend.asyncio, "sleep", new_callable=AsyncMock):
            sync.side_effect = [backend.SyncBusyError("busy"), {"changed": True, "upload_id": "managed", "filename": "a.xlsx"}]
            response = self.client.post("/file-server/upload", headers=headers, files={"file": ("a.xlsx", make_workbook(), XLSX)})
            self.assertEqual(response.status_code, 200, response.text)
            self.assertEqual(sync.await_count, 2)

    def test_filenames_are_reduced_to_a_safe_base_name(self):
        self.assertEqual(backend.sanitize_central_filename(r"..\..\Windows\evil.xlsx"), "evil.xlsx")
        self.assertEqual(backend.sanitize_central_filename("../a:b?.XLSX"), "a_b_.xlsx")
        self.assertEqual(backend.sanitize_central_filename("CON.xlsx"), "_CON.xlsx")


if __name__ == "__main__":
    main()
