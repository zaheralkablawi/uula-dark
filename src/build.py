# UULA Dark — builds the tool page from this folder (src/).
# Output: ../build/app.html (not kept in git).
# With --publish it is also copied to ../app.html, the file GitHub Pages serves
# (and the file UULA Toolkit loads live).
import pathlib, shutil, sys

SRC = pathlib.Path(__file__).resolve().parent
ROOT = SRC.parent
OUT = ROOT / 'build' / 'app.html'

t = (SRC / 'app.template.html').read_text(encoding='utf8')
# standalone UULA Dark: both parts shown (UULA Toolkit sets the mode to 'dark' or 'cover' when it opens this page)
for key, val in [('MODE', ''), ('TITLE', 'UULA Dark'), ('SUB', 'Dark')]:
    t = t.replace('/*' + key + '*/', val)
# one self-contained file, so the update check (ETag of app.html) covers everything
for key, f in [('I18N', 'i18n.js'), ('JSZIP', 'jszip.min.js'), ('ENGINE', 'engine.js'), ('APP', 'app.js')]:
    code = (SRC / f).read_text(encoding='utf8').replace('</script', '<\\/script')
    t = t.replace('/*' + key + '*/', code)

OUT.parent.mkdir(exist_ok=True)
OUT.write_text(t, encoding='utf8')
print('build/app.html', len(t))
if '--publish' in sys.argv:
    shutil.copyfile(OUT, ROOT / 'app.html')
    print('copied to app.html (published file)')
