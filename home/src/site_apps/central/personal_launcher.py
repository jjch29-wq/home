"""Entry point for the local, per-Windows-user Central build."""
from io import BytesIO
import sys

from openpyxl import Workbook

from site_apps.central.src.runtime_profile import personal_data_root


def initialize_inventory():
    inventory = personal_data_root() / "data" / "Material_Inventory.xlsx"
    inventory.parent.mkdir(parents=True, exist_ok=True)
    if inventory.exists():
        return
    workbook = Workbook()
    workbook.active.title = "Materials"
    workbook.create_sheet("Transactions")
    contents = BytesIO()
    workbook.save(contents)
    try:
        with inventory.open("xb") as stream:
            stream.write(contents.getbuffer())
    except FileExistsError:
        pass


if __name__ == "__main__":
    sys.central_personal_build = True
    if sys.argv[1:] == ["--self-test"]:
        from site_apps.central.main import CentralMaterialManager
        from site_apps.central.src.data_sync import get_external_data_root
        from site_apps.central.src.runtime_profile import sync_disabled

        assert get_external_data_root() == str(personal_data_root())
        assert sync_disabled()
    else:
        initialize_inventory()
        from site_apps.central.main import main

        main()
