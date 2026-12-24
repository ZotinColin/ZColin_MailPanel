"""Build and test the in-process Windows add-in and its per-user NSIS package."""
from pathlib import Path
import hashlib
import json
import os
import shutil
import struct
import subprocess
import sys
import urllib.request
import zipfile

ROOT = Path(__file__).resolve().parent.parent
os.chdir(ROOT)
windows = sys.platform == 'win32'
version = json.loads(Path('internal/buildinfo/version.json').read_text())
cache = Path('.cache/downloads')
cache.mkdir(parents=True, exist_ok=True)
payload = Path('build/payload')
payload.mkdir(parents=True, exist_ok=True)
Path('dist').mkdir(exist_ok=True)


def run(*args):
    subprocess.run([str(a) for a in args], check=True)


def package(name, release, digest):
    path = cache / (name + '.zip')
    if not path.exists():
        url = f'https://api.nuget.org/v3-flatcontainer/{name}/{release}/{name}.{release}.nupkg'
        with urllib.request.urlopen(url, timeout=90) as remote, path.open('wb') as local:
            shutil.copyfileobj(remote, local)
    if hashlib.sha256(path.read_bytes()).hexdigest() != digest:
        raise RuntimeError(f'Package hash mismatch. Check {path} and download again.')
    return zipfile.ZipFile(path)


run('node', 'scripts/prepare-bridge.mjs', '--preview')
shutil.copyfile('LICENSE', payload / 'LICENSE.txt')
with package('microsoft.web.webview2', '1.0.3650.58', '911a472128c82ac8baa0c486c23342cc9dd6e7dc50d754e676726642ca065c60') as web, \
     package('sqlitepclraw.lib.e_sqlite3', '3.53.3', '72cb724779218e024833a21e2903c795a9e90c0bfa01520f27990c36413f32d4') as sql:
    for lib in ('Core', 'WinForms'):
        name = f'Microsoft.Web.WebView2.{lib}.dll'
        (payload / name).write_bytes(web.read('lib/net462/' + name))
    for license in ('LICENSE.txt', 'NOTICE.txt'):
        (payload / ('WebView2.' + license)).write_bytes(web.read(license))
    (payload / 'SQLite.LICENSE.txt').write_bytes(sql.read('LICENSE.txt'))
    for arch, machine in (('x86', 0x14c), ('x64', 0x8664)):
        (payload / arch).mkdir(exist_ok=True)
        for archive, source, target in ((web, 'WebView2Loader', 'WebView2Loader'), (sql, 'e_sqlite3', 'MailPanelSQLite')):
            binary = archive.read(f'runtimes/win-{arch}/native/{source}.dll')
            offset, = struct.unpack_from('<I', binary, 60)
            if struct.unpack_from('<H', binary, offset + 4)[0] != machine:
                raise RuntimeError(f'Wrong architecture {source} {arch}')
            (payload / arch / (target + '.dll')).write_bytes(binary)

if windows:
    compiler = [Path(os.environ['WINDIR']) / 'Microsoft.NET/Framework/v4.0.30319/csc.exe', '-codepage:65001']
    runner = []
    makensis = shutil.which('makensis') or Path(os.environ['ProgramFiles(x86)']) / 'NSIS/makensis.exe'
elif Path('.cache/mono/usr/bin/mono-sgen').exists():
    mono = ROOT / '.cache/mono/usr'
    os.environ.update(MONO_CFG_DIR=str(mono.parent/'etc'), MONO_GAC_PREFIX=str(mono),
                      MONO_PATH=str(mono/'lib/mono/4.5'), LD_LIBRARY_PATH=f'{mono}/lib:{mono}/lib/x86_64-linux-gnu')
    runner = [mono / 'bin/mono-sgen']
    compiler = runner + [mono / 'lib/mono/4.5/mcs.exe']
    makensis = 'makensis'
else:
    compiler, runner, makensis = ['mcs'], ['mono'], 'makensis'

compiler.extend(['-nologo', '-optimize+', '-langversion:5', '-platform:anycpu', '-r:System.Windows.Forms.dll'])
references = ['-r:Microsoft.CSharp.dll', '-r:System.Drawing.dll', '-r:System.Web.Extensions.dll',
              '-r:System.Xml.Linq.dll']
references.extend('-r:' + str(f) for f in sorted(payload.glob('Microsoft.Web.WebView2.*.dll')))
sources = sorted(Path('addin').glob('*.cs'))
dll = payload / 'ZColin.MailPanel.dll'
resource = '-resource:' + str(Path('build/panel.html')) + ',panel.html'
run(*compiler, '-target:library', '-out:' + str(dll), resource, *references, *sources)
maintenance = Path('setup/Maintenance.cs')
run(*compiler, '-target:winexe', '-out:' + str(Path('build/Maintenance.exe')), maintenance, Path('addin/BuildInfo.cs'))
tests = Path('build/MailPanel.Tests.exe')
test_dll = tests.parent / dll.name
for lib in payload.glob('Microsoft.Web.WebView2.*.dll'):
    shutil.copy2(lib, tests.parent)
if windows:
    shutil.copy2(dll, test_dll)
    arch = 'x64' if 'ProgramFiles(x86)' in os.environ else 'x86'
    for native in ('MailPanelSQLite.dll', 'WebView2Loader.dll'):
        shutil.copy2(payload / arch / native, tests.parent)
else:
    # Local Linux tests need system SQLite. Only Windows builds are used for releases.
    run(*compiler, '-target:library', '-define:PORTABLE', '-out:' + str(test_dll), resource, *references, *sources)
    os.environ['HOME'] = str((ROOT / 'build/test-home').resolve())
    Path(os.environ['HOME']).mkdir(exist_ok=True)
run(*compiler, '-target:exe', '-main:MailPanelTests', '-out:' + str(tests),
    '-r:' + str(test_dll), *references, maintenance, *sorted(Path('addin/tests').glob('*.cs')))
run(*runner, tests, dll)
if '--test-only' in sys.argv:
    sys.exit(0)
run(makensis, '-V2', '-INPUTCHARSET', 'UTF8', Path('setup/MailPanel.nsi'))
artifact = Path(f'dist/MailPanel-{version["app"]}-Setup.exe')
digest = hashlib.sha256(artifact.read_bytes()).hexdigest()
print(artifact, artifact.stat().st_size, 'bytes', digest)
(artifact.parent / (artifact.name + '.sha256')).write_bytes(f'{digest}  {artifact.name}\n'.encode('ascii'))
