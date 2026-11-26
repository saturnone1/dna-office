"""Read-only checks of the generated MSI's actual actions, files and license UI."""
import ctypes as c
import sys
import struct
from pathlib import Path

msi = c.WinDLL('msi')
database = c.c_uint()
passed = 0
def check(condition, name):
    global passed
    if not condition:
        raise AssertionError(name)
    passed += 1
def status(code):
    if code:
        raise OSError(f'MSI API error {code}')
def query(sql, count):
    view = c.c_uint()
    status(msi.MsiDatabaseOpenViewW(database, sql, c.byref(view)))
    try:
        status(msi.MsiViewExecute(view, 0))
        rows = []
        while True:
            record = c.c_uint()
            code = msi.MsiViewFetch(view, c.byref(record))
            if code == 259:
                return rows
            status(code)
            try:
                row = []
                for column in range(1, count + 1):
                    size = c.c_uint(131071)
                    buffer = c.create_unicode_buffer(131072)
                    status(msi.MsiRecordGetStringW(record, column, buffer, c.byref(size)))
                    row.append(buffer.value)
                rows.append(row)
            finally:
                msi.MsiCloseHandle(record)
    finally:
        msi.MsiCloseHandle(view)

def read_stream(sql):
    view = c.c_uint()
    record = c.c_uint()
    status(msi.MsiDatabaseOpenViewW(database, sql, c.byref(view)))
    try:
        status(msi.MsiViewExecute(view, 0))
        status(msi.MsiViewFetch(view, c.byref(record)))
        data = bytearray()
        while True:
            buffer, size = c.create_string_buffer(65536), c.c_uint(65536)
            status(msi.MsiRecordReadStream(record, 1, buffer, c.byref(size)))
            if not size.value:
                return bytes(data)
            data.extend(buffer.raw[:size.value])
    finally:
        if record.value:
            msi.MsiCloseHandle(record)
        msi.MsiCloseHandle(view)

status(msi.MsiOpenDatabaseW(str(Path(sys.argv[1]).resolve()), None, c.byref(database)))
try:
    actions = {row[0]: row[1:] for row in query('SELECT `Action`, `Type`, `Source`, `Target` FROM `CustomAction`', 4)}
    check('PrepareOfficeJs' not in actions and 'RemoveOfficeJs' not in actions, 'no Office.js installation or registration action')
    cleanup = actions['CleanupLegacyWebAddin']
    check('ExecutionPolicy' not in cleanup[2], 'cleanup does not bypass company script policy')
    sequence = {row[0]: (row[1], int(row[2])) for row in query('SELECT `Action`, `Condition`, `Sequence` FROM `InstallExecuteSequence`', 3)}
    check(sequence['CleanupLegacyWebAddin'][1] > sequence['InstallFinalize'][1], 'legacy cleanup only after successful installation')
    properties = dict(query('SELECT `Property`, `Value` FROM `Property`', 2))
    check('DNA_OFFICEJS_SETUP' not in properties, 'no web setup option remains')
    files = [row[0].split('|')[-1] for row in query('SELECT `FileName` FROM `File`', 1)]
    check('Remove-LegacyWebAddin.ps1' in files, 'migration cleanup is packaged')
    check(not any('officejs' in name.lower() or name in ['manifest.xml', 'manifest-excel.xml', 'manifest-word.xml'] for name in files), 'no Office.js companion, bundle, setup or manifests')
    check(properties['ProductVersion'] == Path(sys.argv[1]).stem.removeprefix('DnAOffice-'), 'expected new package version')
    license_text = query("SELECT `Text` FROM `Control` WHERE `Dialog_`='WelcomeEulaDlg' AND `Control`='LicenseText'", 1)
    check(bool(license_text) and 'GNU AFFERO GENERAL PUBLIC LICENSE' in license_text[0][0], 'original AGPL license included')
    check('COM / VSTO' in license_text[0][0], 'COM-only installation disclosed')
    check(properties['ARPPRODUCTICON'] == 'ProductIcon', 'installed-app list uses the product icon')
    icon = read_stream("SELECT `Data` FROM `Icon` WHERE `Name`='ProductIcon'")
    check(icon == (Path(__file__).resolve().parents[1] / 'src/Resources/agent-office.ico').read_bytes(), 'LIG icon bytes are embedded in the MSI')
    header = struct.unpack_from('<HHH', icon)
    sizes = []
    valid = header == (0, 1, 7)
    for i in range(header[2]):
        width, height, _, _, _, _, length, offset = struct.unpack_from('<BBBBHHII', icon, 6 + 16*i)
        width, height = width or 256, height or 256
        png = icon[offset:offset+length]
        valid = valid and png.startswith(b'\x89PNG\r\n\x1a\n') and struct.unpack_from('>II', png, 16) == (width, height)
        sizes.append(width)
    check(valid and sizes == [16, 24, 32, 48, 64, 128, 256], 'seven valid icon resolutions cover Windows display scaling')
    print(f'{passed} MSI structure checks passed; installation was not executed.')
finally:
    msi.MsiCloseHandle(database)
