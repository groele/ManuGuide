"""Black-box checks for the built offline CLI. Python 3.9+ standard library."""
from html import escape, unescape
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
    proc = subprocess.run([str(cli), *map(str, args)], encoding='utf-8', capture_output=True, timeout=90)
    assert proc.returncode == code, (proc.returncode, proc.stdout, proc.stderr)
    assert 'SECRET' not in proc.stdout + proc.stderr
    return proc.stderr if code == 3 else proc.stdout


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def write_journal(path, profile, version=4):
    packet = {'Schema': 'ManuGuide.JournalStandard', 'Version': version, 'Journal': profile}
    path.write_text(json.dumps(packet), encoding='utf-8')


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
    rejected = work / 'SECRET-unsupported.json'
    denied = work / 'unsupported.html'
    for version in (1, 2, 3, 5):
        write_journal(rejected, profile, version)
        before = digest(rejected)
        for command in (('profile', rejected), ('text', main, '--journal', rejected),
                        (*options, '--journal', rejected), ('submit', main, '--journal', rejected)):
            run(3, *command, '--out', denied)
            assert not denied.exists() and digest(rejected) == before
    print('PASS  CLI rejects legacy and unknown journal versions without creating reports')
    write_journal(policy, profile)
    html = work / 'audit-text.html'
    run(1, 'text', main, '--journal', policy, '--out', html)
    report = html.read_text(encoding='utf-8')
    assert 'length.words' in report and 'blind.email' in report and 'word.offline' in report
    assert all(v not in report for v in ('SECRET', 'user@example.org', '<script', str(work)))
    unnumbered = work / 'unnumbered.txt'
    unnumbered.write_text(main.read_text(encoding='utf-8').replace('Compare [1].', ''), encoding='utf-8')
    run(2, 'text', unnumbered, '--journal', policy)
    profile['RuleScript'] = 'limit body_words 0'
    write_journal(policy, profile)
    run(3, 'text', main, '--journal', policy)
    print('PASS  CLI journal limits, script bounds, blind report and offline scope')

    profile['RuleScript'] = 'rule "SECRET science" ["afm", "shg"] -> upper upright word nocase'
    write_journal(policy, profile)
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
    print('PASS  CLI refuses unresolved DOCX fields and malformed nested revision markup')

    def word_fixture(key, story):
        docx = work / (key + '-SECRET.docx')
        with zipfile.ZipFile(docx, 'w') as z:
            z.writestr('word/document.xml',
                       '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                       'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
                       '<w:body>' + story + '</w:body></w:document>')
        return docx

    xml = ('<w:p><w:ins><w:r><w:t>See Fig. 1.</w:t></w:r></w:ins>'
           '<w:del><w:r><w:delText>SECRET Fig. 9</w:delText></w:r></w:del></w:p>'
           '<w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr>'
           '<w:r><w:rPr><w:lang w:val="en-US"/></w:rPr><w:t>Figure 1. SECRET.</w:t></w:r></w:p>'
           '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>SECRET</w:t></w:r></w:p></w:tc></w:tr></w:tbl>')
    revised = word_fixture('revised', xml)
    before = digest(revised)
    html = work / 'revised.html'
    assert '待确认 1' in run(1, 'package', revised, '--out', html)
    report = html.read_text(encoding='utf-8')
    assert all(key in report for key in ('修订标记 2', '题注样式 1', '表内段落 1', '显式语言标记文本片段 1',
                                         '1 · 待确认', 'href="#review"', '未决修订'))
    assert all(key not in report for key in ('SECRET', str(work), 'en-US', '<script', '图 9'))
    assert digest(revised) == before
    print('PASS  CLI revision review, structural evidence, ordered report and unchanged source')

    alternate = ('<mc:AlternateContent><mc:Choice Requires="x"><w:p><w:r><w:t>SECRET</w:t></w:r></w:p>'
                 '</mc:Choice><mc:Fallback><w:p><w:r><w:t>Other</w:t></w:r></w:p></mc:Fallback></mc:AlternateContent>')
    for i, prefix in enumerate(('', '<w:p><w:r><w:t>See Fig. 9.</w:t></w:r></w:p>')):
        ambiguous = word_fixture('uncertain' + str(i), prefix + alternate)
        for mode in ('text', 'package'):
            dest = work / ('unknown-' + mode + str(i) + '.html')
            run(2, mode, ambiguous, '--out', dest)
            data = dest.read_text(encoding='utf-8')
            assert '部分正文无法确定可见版本' in data and 'SECRET' not in data
            assert '引用未找到对应图表标题' not in data and '表格 0' not in data
    run(3, 'text', word_fixture('empty', '<w:p/>'))
    print('PASS  Ambiguous DOCX returns 2, including an entirely conditional story; empty input returns 3')

    # One profile, three independent actions. Neither the source nor earlier settings are write targets.
    candidate = work / 'SECRET-candidate.json'
    current = work / 'SECRET-current.json'
    trial = work / 'SECRET-sample.txt'
    def profile_file(path, source, enabled=True):
        obj = {'Id': '3' * 32, 'Name': 'SECRET_NAME', 'Rules': [], 'Formats': {},
               'RuleScript': source, 'ScriptEnabled': enabled, 'ScriptAllowFix': False}
        write_journal(path, obj)
    profile_file(candidate, 'rule "SECRET_TYPE" "afm" -> upper word nocase')
    profile_file(current, 'rule "SECRET_TYPE" "sem" -> upper word nocase')
    trial.write_text('SECRET_AUTHOR\nWe used afm in this measurement.', encoding='utf-8')
    before = {f: digest(f) for f in (candidate, current, trial)}
    assert '未提供样稿' in run(0, 'profile', candidate)
    params = ['profile', candidate, '--sample', trial, '--compare', current]
    output = work / 'profile.html'
    run(1, *params, '--out', output)
    data = output.read_text(encoding='utf-8')
    assert all(v in data for v in ['副本', '当前', '待确认 1 项', '待确认 0 项', '脚本第 1 行'])
    assert not any(v in data for v in ['SECRET', 'afm', 'AFM', 'We used', str(work), '<script'])
    frozen = digest(output)
    run(3, *params, '--out', output)
    run(3, 'profile', candidate, '--compare', current)
    run(3, 'profile', candidate, '--journal', current)
    run(3, 'text', trial, '--sample', trial)
    run(3, *params, '--sample', trial)
    assert digest(output) == frozen and all(digest(f) == v for f,v in before.items())
    trial.write_text('We used AFM in this measurement.',encoding='utf-8')
    run(0, *params)
    print('PASS  CLI isolated profile trial, redacted comparison, corrected copy and no overwrite')

    trial.write_text('a' * 50001, encoding='utf-8')
    run(3, *params)
    run(2, 'profile', candidate, '--sample', ambiguous)
    run(1, 'profile', candidate, '--sample', revised)
    profile_file(candidate, '', False)
    assert '文件格式 v4' in run(1, 'profile', candidate)
    profile_file(candidate, '# comment\nunknown SECRET_TERM', False)
    assert '第 2 行' in run(1, 'profile', candidate)
    profile_file(candidate, '# comment\nunknown SECRET_TERM')
    assert '副本规范脚本第 2 行' in run(3, 'profile', candidate)
    assert '当前规范脚本第 2 行' in run(3, 'profile', current, '--sample', revised, '--compare', candidate)
    profile_file(candidate, 'rule "SECRET" "afm" -> upper word nocase\nrule "SECOND" "afm" -> upper word nocase')
    assert '重复 1 条' in run(1, 'profile', candidate)
    profile_file(candidate, 'scope include_captions')
    summary = run(0, 'profile', candidate)
    assert '文件格式 v4' in summary and '投稿要求 1 项' in summary
    print('PASS  CLI profile limits, revision and partial evidence, duplicate lint and draft diagnostics')

    # Revision submission with an explicit journal profile. No user documents or live Word instance.
    main37 = work / 'SECRET-revision.txt'
    letter = work / 'SECRET-reply.txt'
    plan = work / 'SECRET-plan.json'
    main37.write_text('Introduction\nA short synthetic report [1].\nResults\nSee Fig. 1.\nFigure 1. Synthetic result.\nReferences\n[1] Fictional article, 2025.', encoding='utf-8')
    letter.write_text('Response to reviewers\nThank you for the comments.\nFunding\nNo funding was received.', encoding='utf-8')
    profile_file(plan, 'article research\nstudy humans unknown\nfile response 1 1\nrequire funding\nchecks configured')
    summary = run(0, 'profile', plan)
    assert '文件格式 v4' in summary and '投稿要求 4 项' in summary
    run(2, 'profile', plan, '--sample', main37)
    first = work / 'missing-reply.html'
    run(1, 'package', main37, '--journal', plan, '--out', first)
    assert '回复信' in first.read_text(encoding='utf8')
    args = ['submit', main37, '--response', letter, '--journal', plan]
    sources = (main37, letter, plan)
    saved = [digest(file) for file in sources]
    target = work / 'combined.html'
    run(2, *args, '--out', target)
    data = target.read_text(encoding='utf8')
    assert '投稿核验范围' in data and '资助信息' in data and '未核验' in data
    assert all(v not in data for v in ['SECRET', 'Thank you', 'A short synthetic', 'Fictional article', str(work), '<script'])
    run(3, *args, '--out', target)
    assert [digest(file) for file in sources] == saved
    print('PASS  CLI combined submission keeps statements in a response separate from the manuscript and flags incomplete applicability')

    pending = work / 'pending-only.html'
    run(2, *args, '--view', 'pending', '--out', pending)
    only = pending.read_text(encoding='utf-8')
    assert '仅列待办' in only and '未核验' in only and '资助信息' in only and '投稿核验范围' not in only
    assert all(v not in only for v in ['SECRET','Thank you','Fictional article','<script','class="Info"'])
    full = work / 'explicit-full.html'
    run(2, *args, '--out', full, '--view', 'full')
    assert full.read_bytes() == target.read_bytes()
    run(3, *args, '--view', 'pending')
    for mode in [('text', main37), ('profile', plan), (*args, '--view', 'full')]:
        run(3, *mode, '--view', 'pending', '--out', work/'denied.html')
    assert not (work/'denied.html').exists()
    print('PASS  CLI outstanding-only handoff preserves unknown status, redaction and full-view compatibility')

    profile_file(plan, 'study humans no\nfile response 1 1\nchecks configured')
    complete = work / 'roles.html'
    run(0, 'package', main37, '--journal', plan, '--response', letter, '--out', complete)
    dupe = work / 'copy.txt'
    dupe.write_bytes(main37.read_bytes())
    run(1, 'package', main37, '--journal', plan, '--response', dupe)
    run(2, 'submit', ambiguous, '--journal', plan, '--response', letter)
    run(3, 'submit', main37, '--compare', current)
    run(3, 'submit', main37, '--sample', main37)
    for bad in ['file response 2 1','study humans yes\nstudy humans no','article unknown','file supplement 2 2 fix']:
        profile_file(plan, bad)
        assert '规范脚本第' in run(3, 'submit', main37, '--journal', plan)
    print('PASS  CLI submit rejects invalid modifiers and oversized policies, detects duplicate role content and handles partial documents')

    # An identified reply can be legitimate. It must stay out of a main-only privacy review.
    signed = work / 'SECRET-signed.txt'
    signed.write_text(letter.read_text(encoding='utf-8') +
                      '\nCorresponding author: SECRET Signer\nSECRET_mail@example.test', encoding='utf-8')
    before = {f: digest(f) for f in (main37, letter, signed, plan)}
    denied = work / 'privacy-denied.html'
    for invalid in [('package', main37, '--privacy', 'auto'), ('submit', main37, '--privacy', 'none'),
                    ('package', main37, '--privacy', 'main', '--privacy', 'all'),
                    ('submit', main37, '--privacy', 'all', '--privacy', 'all'),
                    ('text', main37, '--privacy', 'all'), ('profile', plan, '--privacy', 'main')]:
        run(3, *invalid, '--out', denied)
        assert not denied.exists()
    run(3, 'submit', main37, '--privacy')
    for mode in ('package', 'submit'):
        for scope, label in [('main', '仅主稿'), ('all', '全部文件')]:
            dest = work / f'{mode}-{scope}.html'
            code = 0 if mode == 'package' and scope == 'main' else 1
            summary = run(code, mode, main37, '--response', signed, '--privacy', scope, '--out', dest)
            report = unescape(dest.read_text(encoding='utf-8'))
            assert all('文件隐私复查 · ' + label in part for part in (summary, report))
            for item in ('邮箱线索', '作者与单位线索'):
                assert ('回复信 #2 · ' + item in report) == (scope == 'all')
            assert all(key not in summary + report for key in
                       ('SECRET', 'example.test', 'Signer', 'A short synthetic', 'Thank you', str(work.resolve())))
    assert all(digest(f) == value for f, value in before.items())
    print('PASS  CLI package and submit validate privacy options and isolate a signed reply from main-only review')

    # Minimal OPC package with linked comments, core properties and an address split by Word formatting.
    def privacy_docx(broken):
        docx = work / ('SECRET-broken.docx' if broken else 'SECRET-saved.docx')
        w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        rels = 'http://schemas.openxmlformats.org/package/2006/relationships'
        cp = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties'
        mime = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
        body = ''.join(f'<w:p><w:r><w:t>{escape(line)}</w:t></w:r></w:p>'
                       for line in main37.read_text(encoding='utf-8').splitlines())
        core = (f'<cp:coreProperties xmlns:cp="{cp}" xmlns:dc="http://purl.org/dc/elements/1.1/">'
                '<dc:creator>SECRET Creator</dc:creator><cp:lastModifiedBy>SECRET Editor</cp:lastModifiedBy>')
        with zipfile.ZipFile(docx, 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr('[Content_Types].xml',
                       '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                       '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                       '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
                       f'<Override PartName="/word/document.xml" ContentType="{mime}document.main+xml"/>'
                       f'<Override PartName="/word/comments.xml" ContentType="{mime}comments+xml"/>'
                       f'<Override PartName="/word/header1.xml" ContentType="{mime}header+xml"/></Types>')
            z.writestr('_rels/.rels', f'<Relationships xmlns="{rels}">'
                       f'<Relationship Id="rId1" Type="{r}/officeDocument" Target="word/document.xml"/>'
                       f'<Relationship Id="rId2" Type="{rels}/metadata/core-properties" Target="docProps/core.xml"/>'
                       '</Relationships>')
            z.writestr('word/_rels/document.xml.rels', f'<Relationships xmlns="{rels}">'
                       f'<Relationship Id="rId1" Type="{r}/header" Target="header1.xml"/>'
                       f'<Relationship Id="rId2" Type="{r}/comments" Target="comments.xml"/></Relationships>')
            z.writestr('word/document.xml', f'<w:document xmlns:w="{w}" xmlns:r="{r}"><w:body>{body}'
                       '<w:p><w:r><w:commentReference w:id="0"/></w:r></w:p>'
                       '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr></w:body></w:document>')
            z.writestr('docProps/core.xml', core + ('' if broken else '</cp:coreProperties>'))
            z.writestr('word/comments.xml', f'<w:comments xmlns:w="{w}"><w:comment w:id="0" w:author="SECRET Reviewer">'
                       '<w:p><w:r><w:t>SECRET Annotation</w:t></w:r></w:p></w:comment></w:comments>')
            z.writestr('word/header1.xml', f'<w:hdr xmlns:w="{w}"><w:p><w:r><w:t>SECRET_header@</w:t></w:r>'
                       '<w:r><w:rPr><w:b/></w:rPr><w:t>example.test</w:t></w:r></w:p></w:hdr>')
        return docx

    for broken in (False, True):
        docx = privacy_docx(broken)
        before = digest(docx)
        assert '文件隐私复查' not in run(0, 'package', docx)
        dest = docx.with_suffix('.html')
        summary = run(2 if broken else 1, 'package', docx, '--privacy', 'main', '--view', 'pending', '--out', dest)
        report = unescape(dest.read_text(encoding='utf-8'))
        assert '已读取 1/1' in summary and '仅列待办' in report
        assert ('未核验' if broken else '待确认') + '</span>主稿 #1 · 文档作者属性' in report
        assert all('待确认</span>主稿 #1 · ' + title in report for title in ('文档批注', '页眉身份线索'))
        assert '1 条含作者或姓名缩写' in report and '邮箱或邮件链接' in report
        assert all(key not in summary + report for key in
                   ('SECRET', 'Creator', 'Editor', 'Reviewer', 'Annotation', 'example.test', 'Fictional article', str(work.resolve())))
        assert digest(docx) == before
    print('PASS  CLI saved DOCX privacy redacts properties, comments and split-run headers, preserving evidence on damaged metadata')


if __name__ == '__main__':
    with TemporaryDirectory(prefix='manuguide-cli-', dir=sys.argv[2] if len(sys.argv) > 2 else None) as directory:
        check(Path(directory))
