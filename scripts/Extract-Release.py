"""Read CAB streams from a pinned upstream MSI without installing it (Windows)."""
import ctypes as c
import sys
from pathlib import Path

source, destination = map(lambda p: Path(p).resolve(), sys.argv[1:3])
destination.mkdir(parents=True, exist_ok=True)
msi = c.WinDLL('msi')
database, view = c.c_uint(), c.c_uint()
def check(status):
    if status:
        raise OSError(f'Windows Installer database error: {status}')
check(msi.MsiOpenDatabaseW(str(source), None, c.byref(database)))
try:
    check(msi.MsiDatabaseOpenViewW(database, 'SELECT `Name`, `Data` FROM `_Streams`', c.byref(view)))
    check(msi.MsiViewExecute(view, 0))
    while True:
        record = c.c_uint()
        status = msi.MsiViewFetch(view, c.byref(record))
        if status == 259:
            break
        check(status)
        try:
            name, size = c.create_unicode_buffer(1024), c.c_uint(1023)
            check(msi.MsiRecordGetStringW(record, 1, name, c.byref(size)))
            if not name.value.lower().endswith('.cab'):
                continue
            with (destination / Path(name.value).name).open('wb') as output:
                while True:
                    data, count = c.create_string_buffer(65536), c.c_uint(65536)
                    check(msi.MsiRecordReadStream(record, 2, data, c.byref(count)))
                    if not count.value:
                        break
                    output.write(data.raw[:count.value])
        finally:
            msi.MsiCloseHandle(record)
finally:
    if view.value:
        msi.MsiCloseHandle(view)
    msi.MsiCloseHandle(database)
