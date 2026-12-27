"""Black-box checks for the built offline CLI. Python 3.9+ standard library."""
from pathlib import Path
from tempfile import TemporaryDirectory
import hashlib
import json
import subprocess
import sys
import zipfile

root = Path(__file__).resolve().parents[1]
cli = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else root / 'Tools/ManuGuide.Cli/bin/Release/ManuGuide.Cli.exe'


def run(code, *args):
    proc = subprocess.run([str(cli), *map(str, args)], encoding='utf-8', capture_output=True, timeout=25)
    assert proc.returncode == code, (proc.returncode, proc.stdout, proc.stderr)
    assert 'SECRET' not in proc.stdout + proc.stderr
    return proc.stdout


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def check(work):
    main = work / 'PRIVATE-SECRET.txt'
    main.write_text('Title: SECRET\nAuthors: user@example.org\nIntroduction\nData are shown in Fig. 1 and Fig. 2.\n'
                    'Additional experiments appear in Fig. S1. Compare [1].\nReferences\n[1] Test, 2022.\n', encoding='utf-8')
    caption = work / 'captions.txt'
    caption.write_text('Figure 1. Data.\nFigure 2. Measurements.\n', encoding='utf-8')
    supplement = work / 'support.txt'
    supplement.write_text('Figure S1. Control.\n', encoding='utf-8')
    originals = {f: digest(f) for f in (main, caption, supplement)}
    target = work / 'audit.html'
    options = ('package', main, '--captions', caption, '--supplement', supplement)
    run(0, *options, '--out', target)
    report = target.read_text(encoding='utf-8')
    assert all(v not in report for v in ('SECRET', 'example.org', '<script', str(work)))
    saved = digest(target)
    run(3, *options, '--out', target)
    assert digest(target) == saved
    run(3, *options, '--out', main)
    run(2, *options, '--response', work / 'missing-SECRET.txt')
    run(1, 'package', main, '--supplement', supplement)
    run(3, 'package', main, '--unrecognized', caption)
    assert all(digest(f) == value for f, value in originals.items())
    print('PASS  CLI roles, numbering, incomplete input, privacy, unchanged originals and refusal to overwrite')

    policy = work / 'journal.json'
    profile = {'Id': '1'*32, 'Name': 'SECRET', 'Rules': [], 'Formats': {}, 'ScriptEnabled': True,
               'ScriptAllowFix': False, 'RuleScript': 'limit body_words 2\nrequire funding'}
    packet = {'Schema': 'ManuGuide.JournalStandard', 'Version': 2, 'Journal': profile}
    policy.write_text(json.dumps(packet), encoding='utf-8')
    html = work / 'audit-text.html'
    run(1, 'text', main, '--journal', policy, '--out', html)
    report = html.read_text(encoding='utf-8')
    assert 'length.words' in report and 'blind.email' in report and 'word.offline' in report
    assert all(v not in report for v in ('SECRET', 'user@example.org', '<script', str(work)))
    unnumbered = work / 'unnumbered.txt'
    unnumbered.write_text(main.read_text(encoding='utf-8').replace('Compare [1].', ''), encoding='utf-8')
    run(2, 'text', unnumbered, '--journal', policy)
    profile['RuleScript'] = 'limit body_words 0'
    policy.write_text(json.dumps(packet), encoding='utf-8')
    run(3, 'text', main, '--journal', policy)
    print('PASS  CLI journal limits, script bounds, blind report and offline scope')

    profile['RuleScript'] = 'rule "SECRET science" ["afm", "shg"] -> upper upright word nocase'
    policy.write_text(json.dumps(packet), encoding='utf-8')
    draft = work / 'draft.txt'
    draft.write_text("Read AFM. See Fig. 1.\nClick or tap here to enter text.\n[REF]\n错误! 未定义书签。", encoding="utf-8")
    figures = work / 'figs.txt'
    figures.write_text("Figure 1. afm and SHG.", encoding="utf-8")
    result = work / 'terms.html'
    run(1, 'package', draft, '--captions', figures, '--journal', policy, '--out', result)
    visible = result.read_text(encoding="utf-8")
    assert all(key in visible for key in ('交叉引用报错','模板提示语','草稿标记','期刊用词','脚本第 1 行','独立图注 #2','推荐写法见 主稿 #1'))
    assert all(key not in visible for key in ('SECRET','AFM','afm','SHG','[REF]','未定义书签','draft.txt',str(work)))
    run(3, 'package', draft, '--journal', policy, '--journal', policy)
    run(3, 'package', draft, '--journal', draft)
    run(2, 'package', draft, '--journal', policy, '--captions', work / "missing.txt")
    single = work / 'markers.html'
    run(2, 'text', draft, '--out', single)
    content = single.read_text(encoding="utf-8")
    assert all(key in content for key in ('readiness.reference','readiness.draft','readiness.template'))
    assert all(key not in content for key in ('[REF]', '未定义书签','Click or tap'))
    draft.write_text('Read AFM. See Fig. 1.', encoding='utf-8')
    run(0, 'package', draft, '--captions', figures)
    run(1, 'package', draft, '--captions', figures, '--journal', policy)
    figures.write_text("Figure 1. AFM and SHG.", encoding="utf-8")
    run(0, 'package', draft, '--captions', figures, '--journal', policy)
    print('PASS  CLI cross-file terminology, explicit opt-in, hidden rule text, markers and correction recheck')

    for i, field in enumerate(['<w:fldSimple w:instr="REF"/>',
                               '<w:fldChar w:fldCharType="begin"/><w:fldChar w:fldCharType="end"/>',
                               '<w:ins><w:r><w:t>revision</w:t></w:r></w:ins>']):
        word = work / ('sample%d.docx' % i)
        with zipfile.ZipFile(word, 'w') as z:
            z.writestr('word/document.xml',
                       '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                       '<w:body><w:p><w:r><w:t>See Fig. 1.</w:t>' + field + '</w:r></w:p></w:body></w:document>')
        run(3, 'text', word)
        run(2, 'package', word)
    print('PASS  CLI refuses unresolved DOCX field results and tracked changes')


if __name__ == '__main__':
    with TemporaryDirectory(prefix='manuguide-cli-', dir=sys.argv[2] if len(sys.argv) > 2 else None) as directory:
        check(Path(directory))
