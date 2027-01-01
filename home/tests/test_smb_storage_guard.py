import json
from types import SimpleNamespace

import openpyxl
import pytest
from site_apps.central.src.services import flexible_billing_service as billing

from site_apps.central.src.services import client_contract_store as service
from site_apps.central.src.services.smb_statement_exporter import export_smb_statement_excel


@pytest.fixture
def smb(tmp_path, monkeypatch):
    path = tmp_path / "clients_contracts.json"
    monkeypatch.setattr(service, "get_client_contract_store_path", lambda profile: str(path))
    return SimpleNamespace(site_type="smb_general"), path


@pytest.mark.parametrize("raw", [
    "{", "{}", '{"clients":[{}],"contracts":[]}',
    '{"clients":[{"client_id":"A"},{"client_id":"A"}],"contracts":[]}',
])
def test_invalid_source(smb, raw):
    profile, path = smb
    path.write_text(raw)
    with pytest.raises(ValueError):
        service.upsert_client({"name": "A"}, profile=profile)
    assert path.read_text() == raw


def test_conflict_and_backup(smb):
    profile, path = smb
    service.upsert_client({"name": "A"}, profile=profile)
    first = path.read_bytes()
    stale = service.load_client_contract_store(profile)
    service.upsert_client({"name": "B"}, profile=profile)
    assert next((path.parent / "backups").glob("*.json")).read_bytes() == first
    with pytest.raises(ValueError):
        service.save_client_contract_store(stale, profile)
    assert len(json.loads(path.read_bytes())["clients"]) == 2


def test_lock_and_failed_replace(smb, monkeypatch):
    profile, path = smb
    service.upsert_client({"name": "A"}, profile=profile)
    before = path.read_bytes()
    lock = path.with_suffix(".json.lock")
    lock.mkdir()
    with pytest.raises(OSError):
        service.upsert_client({"name": "B"}, profile=profile)
    lock.rmdir()

    def fail(*args):
        raise PermissionError()

    monkeypatch.setattr(service.os, "replace", fail)
    with pytest.raises(PermissionError):
        service.upsert_client({"name": "B"}, profile=profile)
    assert path.read_bytes() == before
    assert not lock.exists()


def test_statement_no_overwrite(tmp_path):
    path = tmp_path / "statement.xlsx"
    export_smb_statement_excel(None, path, protect_existing=True)
    before = path.read_bytes()
    openpyxl.load_workbook(path).close()
    with pytest.raises(FileExistsError):
        export_smb_statement_excel(None, path, protect_existing=True)
    assert path.read_bytes() == before


def test_contract_statement_no_overwrite(tmp_path):
    path = tmp_path / "contract.xlsx"
    path.write_bytes(b"original")
    result = billing.calculate_flexible_billing({}, [])
    with pytest.raises(FileExistsError):
        billing.export_flexible_billing_excel({}, None, result, path, protect_existing=True)
    assert path.read_bytes() == b"original"
    assert list(tmp_path.iterdir()) == [path]
