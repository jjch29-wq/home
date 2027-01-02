"""Workbook paths and change detection shared by the reader and the writer."""
import hashlib
import os


def resolve_workbooks(app):
    inventory = os.path.abspath(app.db_path)
    profile = getattr(app, 'site_profile', None)
    if profile is None:
        from ..site_profile import get_active_profile
        profile = get_active_profile()
    if not profile.is_central and getattr(profile, 'inventory_mode', 'shared') == 'shared':
        from ..site_profile import resolve_operations_db_path
        operations = os.path.abspath(resolve_operations_db_path(profile, app.db_path))
        return inventory, operations, operations != inventory
    return inventory, inventory, False


def version(path):
    try:
        with open(path, 'rb') as stream:
            digest = hashlib.sha256()
            for block in iter(lambda: stream.read(1024 * 1024), b''):
                digest.update(block)
            return digest.hexdigest()
    except FileNotFoundError:
        return None


def dataframe_signature(df):
    if df is None:
        return None
    try:
        content = df.to_csv(index=False)
    except (TypeError, ValueError, OverflowError):
        content = repr(df.to_dict(orient='list'))
    return hashlib.sha256(content.encode('utf-8', errors='replace')).hexdigest()


def inventory_signature(app):
    return (dataframe_signature(getattr(app, 'materials_df', None)),
            dataframe_signature(getattr(app, 'transactions_df', None)))
