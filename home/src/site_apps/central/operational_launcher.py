"""Entry point for the production Central executable."""
import sys
from pathlib import Path


def self_test():
    from site_apps.central.src.data_sync import get_business_data_dir, get_data_dir
    from site_apps.central.src.runtime_profile import is_development, is_personal_build

    assert not is_personal_build()
    assert not is_development()
    root = Path(get_data_dir())
    inventory = Path(get_business_data_dir()) / "Material_Inventory.xlsx"
    assert root.is_dir(), root
    assert inventory.is_file(), inventory


if __name__ == "__main__":
    if sys.argv[1:] == ["--self-test"]:
        self_test()
    else:
        from site_apps.central.main import main

        main()
