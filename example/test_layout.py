#!/usr/bin/env python3
"""可选的实际排版回归：需要 LibreOffice 和 pdfplumber，不影响转换器标准库依赖。

python3 example/test_layout.py --output-dir /tmp/nsfc-layout
输出保留 DOCX/PDF，便于人工查看；断言基于实际 PDF 字符坐标和图片像素。
"""
import argparse
import json
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
from xml.dom import minidom
import zipfile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from md2docx import which_soffice


def run(command):
    result = subprocess.run(command, capture_output=True, encoding='utf-8')
    if result.returncode:
        raise AssertionError(result.stdout + result.stderr)
    return result


def check_bounds(page, left=1797 / 20, right=1797 / 20, top=1440 / 20, bottom=1440 / 20):
    assert page.chars, 'PDF 中没有文字'
    bad = [c for c in page.chars if c['x0'] < left - 2 or c['x1'] > page.width - right + 2
           or c['top'] < top - 2 or c['bottom'] > page.height - bottom + 2]
    assert not bad, '文字越过版心: ' + repr([(c['text'], c['x0'], c['top'], c['bottom']) for c in bad[:5]])


def check_page(pdf, expected_terms, left, right, numbered):
    import pdfplumber
    with pdfplumber.open(pdf) as document:
        assert len(document.pages) == 1, '意外分页'
        page = document.pages[0]
        chars = page.chars
        check_bounds(page, left, right)
        terms = [c for c in chars if c['text'] == 'a']
        assert len(terms) == expected_terms, '公式项缺失或重复: %d/%d' % (len(terms), expected_terms)
        lines = sorted(set(round(c['top'] / 3) * 3 for c in terms))
        assert len(lines) > 1, '长公式没有实际换行'
        if numbered:
            labels = [c for c in chars if c['text'].isdigit() and c['x0'] > page.width - right - 30]
            assert labels, '右侧编号缺失'
            # 取最后一个编号；它应在多行公式高度内，而不是落到公式下方。
            label = max(labels, key=lambda c: c['top'])
            assert min(c['top'] for c in terms) - 3 <= label['top'] <= max(c['bottom'] for c in terms) + 3, '编号掉到公式之外'
            assert max(c['x1'] for c in terms) < label['x0'] - 8, '公式与编号重叠'
        return {'pages': len(document.pages), 'terms': len(terms), 'lines': len(lines),
                'rightmost_pt': round(max(c['x1'] for c in chars), 2),
                'right_boundary_pt': round(page.width - right, 2)}


def check_images(pdf, expected_widths, table=False):
    """PDF 对象仍记录被裁掉的宽度，需从实际渲染的纯蓝色图片中间行测可见宽度。"""
    import pdfplumber
    with zipfile.ZipFile(pdf.with_suffix('.docx')) as archive:
        doc = minidom.parseString(archive.read('word/document.xml'))
        for drawing in doc.getElementsByTagName('wp:inline'):
            frame = drawing.getElementsByTagName('wp:extent')[0]
            shape = drawing.getElementsByTagName('a:xfrm')[0].getElementsByTagName('a:ext')[0]
            assert all(frame.getAttribute(k) == shape.getAttribute(k) for k in ('cx', 'cy')), '图片与外框尺寸不一致'
    with pdfplumber.open(pdf) as document:
        assert len(document.pages) == 1, '图片意外分页'
        page = document.pages[0]
        check_bounds(page)
        images = sorted(page.images, key=lambda img: img['top'])
        assert len(images) == len(expected_widths), '图片丢失或重复'
        raster = page.to_image(resolution=144).original.convert('RGB')
        right = page.width / 2 if table else page.width - 1797 / 20
        widths, heights = [], []
        for img, expected in zip(images, expected_widths):
            assert img['x0'] >= 1797 / 20 - 1 and img['x1'] <= right + 1, '图片越过版心或单元格边界'
            assert abs(img['width'] - expected) < 1, '图片宽度不符合预期'
            assert abs(img['width'] - 2 * img['height']) < 1, '图片比例被改变'
            row = int(img['top'] + img['bottom'])  # 144 dpi，每 pt 对应 2 px。
            pixels = (raster.getpixel((x, row)) for x in range(raster.width))
            visible = sum(b - r > 50 for r, _, b in pixels) / 2
            assert abs(visible - img['width']) < 1, '图片被裁切: %.1f / %.1f pt' % (visible, img['width'])
            widths.append(visible)
            col = int(img['x0'] + img['x1'])
            rows = range(int(img['top'] * 2), int(img['bottom'] * 2))
            height = sum(b - r > 50 for r, _, b in (raster.getpixel((col, y)) for y in rows)) / 2
            assert abs(height - img['height']) < 1, '图片上下被裁切'
            heights.append(height)
        if not table:
            assert 'Tail 123.' in page.extract_text(), '图文混排时尾文丢失'
            assert any(link.get('uri') == 'https://example.com/source' for link in page.hyperlinks), '图文混排时链接丢失'
        return {'visible_widths_pt': widths, 'visible_heights_pt': heights}


def check_tall_image(pdf, footnote=False):
    """核对整张长图的可见高度，PDF 对象本身可能比页面还高。"""
    import pdfplumber
    with pdfplumber.open(pdf) as document:
        if footnote:
            assert len(document.pages) == 1, '短正文和脚注长图应同页'
            assert 'Start.' in document.pages[0].extract_text(), '正文丢失'
        images = [(p, img) for p in document.pages for img in p.images]
        assert len(images) == 1, '长图丢失或重复'
        page, img = images[0]
        assert img['top'] >= 71 and img['bottom'] <= page.height - 71, '长图越出版心'
        assert 600 < img['height'] < 698 and abs(img['width'] - img['height'] * .2) < 1, '长图缩放错误'
        raster = page.to_image(resolution=144).original.convert('RGB')
        col = int(img['x0'] + img['x1'])
        visible = sum(b - r > 50 for r, _, b in (raster.getpixel((col, y)) for y in range(raster.height))) / 2
        assert abs(visible - img['height']) < 1, '长图底部被裁切'
        return {'height_pt': round(img['height'], 2), 'visible_pt': visible}


def check_picture_links(pdf):
    import pdfplumber
    with pdfplumber.open(pdf) as document:
        page = document.pages[0]
        pics = sorted(page.images, key=lambda img: img['top'])
        assert len(pics) == 3
        for pic, url in zip(pics, ('https://example.org/a', 'https://example.org/b', None)):
            matches = [a for a in page.annots if all(abs(a[key] - pic[key]) < 1
                       for key in ('x0', 'x1', 'top', 'bottom'))]
            assert any(a.get('uri') == url if url else a['data'].get('Dest') for a in matches), '图片链接缺失或错位'
        label = next(w for w in page.extract_words() if w['text'] == 'Details')
        assert any(a.get('uri') == 'https://example.org/b' and a['x0'] <= label['x0'] + 1
                   and a['x1'] >= label['x1'] - 1 for a in page.hyperlinks), '图片旁的链接文字不可点击'
        return {'images_with_links': len(pics)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--output-dir', required=True)
    args = parser.parse_args()
    try:
        import pdfplumber  # noqa: F401
    except ImportError:
        sys.exit('排版测试需要 pdfplumber；普通转换和结构回归不需要此依赖')
    soffice = which_soffice()
    if not soffice:
        sys.exit('排版测试需要 LibreOffice')
    out = Path(args.output_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='nsfc-layout-') as temp:
        repo = Path(temp) / 'repo'
        repo.mkdir()
        for path in ROOT.glob('*.py'):
            shutil.copy2(path, repo / path.name)
        reference = out / 'reference.docx'
        run([sys.executable, str(repo / 'make_reference.py'), str(reference)])
        narrow = out / 'narrow-reference.docx'
        with zipfile.ZipFile(reference) as z, zipfile.ZipFile(narrow, 'w') as target:
            for name in z.namelist():
                data = z.read(name)
                if name == 'word/document.xml':
                    data = re.sub(rb'w:w="11906"', b'w:w="8500"', data)
                target.writestr(name, data)
        polynomial = 'y=' + '+'.join('a_{%d}x^{%d}' % (i, i) for i in range(1, 21))
        fractions = 'y=' + '+'.join(r'\frac{a_{%d}}{\sqrt{x_{%d}+1}}' % (i, i) for i in range(1, 13))
        # 渲染夹具只用西文标题，隔离本机中文字体缺失，不掩盖数学布局问题。
        cases = [
            ('default', '# Expression\n\n$$x=1$$\n\n$$' + polynomial + '$$\n', reference, 'all', 20),
            ('unnumbered', '# Expression\n\n$$' + polynomial + '$$\n', reference, 'none', 20),
            ('narrow', '# Reduced width\n\n$$' + polynomial + '$$\n', narrow, 'all', 20),
            ('fractions', '# Quotients\n\n$$' + fractions + '$$\n', reference, 'all', 12),
            ('table', '| Model | Expr |\n|---|---|\n| A | $$' + polynomial + '$$ |\n', reference, 'all', 20),
            ('aligned', '# Aligned\n\n$$\\begin{aligned}' + polynomial + r'\\z&=1\end{aligned}$$' + '\n', reference, 'all', 20),
        ]
        results = {}

        def convert_render(name, content, ref=reference, numbering='all', mode='omml'):
            src, docx = out / (name + '.md'), out / (name + '.docx')
            src.write_text(content, encoding='utf-8')
            pdf = out / (name + '.pdf')
            if pdf.exists():
                pdf.unlink()
            run([sys.executable, str(repo / 'md2docx.py'), str(src), '-o', str(docx),
                 '--reference', str(ref), '--number', numbering, '--math-mode', mode, '--pdf'])
            assert pdf.is_file(), 'LibreOffice 没有生成 PDF'
            return pdf

        shutil.copy2(ROOT / 'example/fixtures/assets/plot.png', out / 'plot.png')
        pdf = convert_render('image_table', '| Alpha | Beta |\n|---|---|\n'
                             '| ![](plot.png) | Text |\n| ![](plot.png){width=350px} | Large |\n'
                             '| ![](plot.png){width=180px} | Small |\n')
        # 默认列宽 198 pt，左右内边距各 5.4 pt。180 px 的小图应保留原宽。
        results['image_table'] = check_images(pdf, [187.2, 187.2, 135], table=True)
        pdf = convert_render('image_body', 'Figure results.\n\n![](plot.png){width=800px}\n\n'
                             '[Source](https://example.com/source) ![](plot.png){width=80px} Tail 123.\n')
        results['image_body'] = check_images(pdf, [415, 60])
        # 每级列表正文再缩进 36 pt，悬挂序号和正文样式的首行缩进都不能重复扣除。
        pdf = convert_render('image_list', '1. ![](plot.png){width=80px}\n'
                             '    1. ![](plot.png){width=800px}\n'
                             '        1. Nested\n'
                             '            1. ![](plot.png){width=800px}\n\n'
                             '[Source](https://example.com/source) Tail 123.\n')
        results['image_list'] = check_images(pdf, [60, 343.6, 271.6])
        # 普通 Word 模板缺少 Pandoc 首段和表格样式，BodyText 只设段距，从 Normal 继承固定行距。
        fixed = out / 'fixed-line-reference.docx'
        with zipfile.ZipFile(reference) as z, zipfile.ZipFile(fixed, 'w') as target:
            for name in z.namelist():
                data = z.read(name)
                if name == 'word/styles.xml':
                    styles = minidom.parseString(data)
                    by_id = {s.getAttribute('w:styleId'): s for s in styles.getElementsByTagName('w:style')}
                    for sid in ('FirstParagraph', 'Compact'):
                        styles.documentElement.removeChild(by_id[sid])
                    normal = by_id['Normal'].getElementsByTagName('w:spacing')[0]
                    normal.setAttribute('w:lineRule', 'exact')
                    normal.setAttribute('w:line', '400')
                    body = by_id['BodyText'].getElementsByTagName('w:spacing')[0]
                    body.removeAttribute('w:lineRule')
                    body.removeAttribute('w:line')
                    data = styles.toxml(encoding='utf-8')
                target.writestr(name, data)
        pdf = convert_render('image_fixed_line', '![](plot.png)\n\nText.\n\n![](plot.png)\n\n'
                             '| Figure | Name |\n|---|---|\n| ![](plot.png) | Sample |\n', fixed)
        results['image_fixed_line'] = check_images(pdf, [200, 200, 187.2], table=True)
        # 两种图都要触发按高度缩放。表格里的图即使先缩到列宽，仍会超过页高。
        tall = '![](plot.png){width=360px height=1800px}'
        results['image_tall'] = check_tall_image(convert_render('image_tall', 'Start.\n\n' + tall + '\n\nEnd.'))
        results['table_tall'] = check_tall_image(convert_render(
            'table_tall', '| Step | Diagram |\n|---|---|\n| ' + tall + ' | Text |\n'))
        results['footnote_tall'] = check_tall_image(convert_render(
            'footnote_tall', 'Start.[^image]\n\n[^image]: ' + tall + '\n'), footnote=True)
        results['image_links'] = check_picture_links(convert_render(
            'image_links', '[![](plot.png)](https://example.org/a)\n\n'
            '[![](plot.png) Details](https://example.org/b)\n\n[![](plot.png)](#target)\n\n# Target'))
        for name in ('image_table', 'image_body', 'image_list', 'image_fixed_line',
                     'image_tall', 'table_tall', 'footnote_tall', 'image_links'):
            print('PASS', name, results[name], flush=True)

        for name, content, ref, numbering, terms in cases:
            pdf = convert_render(name, content, ref, numbering)
            results[name] = check_page(pdf, terms, 1797 / 20, 1797 / 20, numbering == 'all')
            if name == 'table':
                # 公式所在第二列的左边界；防止只在整页内、却越过自身单元格。
                with pdfplumber.open(pdf) as document:
                    page = document.pages[0]
                    formula_chars = [c for c in page.chars if c['text'] == 'a']
                    assert min(c['x0'] for c in formula_chars) >= page.width / 2 - 2, '公式越过单元格左边界'
            print('PASS', name, results[name], flush=True)

        # 高但可容纳的公式，以及正文占满当前页后自动移到下一页的场景。
        tall = 'y=' + '+'.join('a_{%d}x^{%d}' % (i, i) for i in range(1, 101))
        pdf = convert_render('tall_supported', '$$' + tall + '$$\n')
        results['tall_supported'] = check_page(pdf, 100, 1797 / 20, 1797 / 20, True)
        pdf = convert_render('page_flow', 'Intro.\n\n' * 30 + '$$' + tall + '$$\n')
        with pdfplumber.open(pdf) as document:
            assert len(document.pages) == 2, '公式应整体移到下一页'
            for page in document.pages:
                check_bounds(page)
            terms = [sum(c['text'] == 'a' for c in page.chars) for page in document.pages]
            assert terms == [0, 100], '跨页时公式被裁切或拆散'
            results['page_flow'] = {'pages': 2, 'terms_by_page': terms}

        for mode in ('omml', 'latex'):
            name = 'boxed_link_' + mode
            pdf = convert_render(name, '[Source](https://example.com/source) $$y=\\boxed{x+1}^2$$ Tail 123.\n', mode=mode)
            with pdfplumber.open(pdf) as document:
                assert len(document.pages) == 1
                page = document.pages[0]
                check_bounds(page)
                assert 'Tail 123.' in page.extract_text(), '公式后的尾文丢失'
                assert any(link.get('uri') == 'https://example.com/source' for link in page.hyperlinks), '链接丢失'
                results[name] = {'pages': 1, 'tail_and_link': 'preserved'}

            # 列表序号实际取决于 Word 的编号定义，单查 numPr 是否存在不够。
            for numbering in ('all', 'none'):
                name = 'list_' + mode + '_' + numbering
                pdf = convert_render(name, '1. $$x=1$$\n2. $$y=2$$\n3. Conclusion.\n'
                                     '4. Before $$z=3$$ after.\n5. End.\n',
                                     mode=mode, numbering=numbering)
                with pdfplumber.open(pdf) as document:
                    page = document.pages[0]
                    check_bounds(page)
                    labels = [w for w in page.extract_words() if re.fullmatch(r'\d+\.', w['text'])]
                    assert [w['text'] for w in labels] == ['1.', '2.', '3.', '4.', '5.'], page.extract_text()
                    assert max(abs(w['x0'] - labels[2]['x0']) for w in labels) < 2, '列表序号未对齐'
                    for label, var in zip(labels, 'xy'):
                        assert any(c['text'] == var and abs(c['top'] - label['top']) < 3
                                   for c in page.chars), '列表序号与公式分行'
                    results[name] = {'items': len(labels)}
                    print('PASS', name, results[name], flush=True)

        # 200 项已在旧版实测裁切；新版本必须拒绝，且不能发布新的 DOCX/PDF。
        src, docx, pdf = (out / ('too_tall.' + suffix) for suffix in ('md', 'docx', 'pdf'))
        src.write_text('$$y=' + '+'.join('a_{%d}x^{%d}' % (i, i) for i in range(1, 201)) + '$$\n')
        docx.write_bytes(b'previous DOCX')
        pdf.write_bytes(b'previous PDF')
        result = subprocess.run([sys.executable, str(repo / 'md2docx.py'), str(src), '-o', str(docx), '--pdf'],
                                capture_output=True, encoding='utf-8')
        assert result.returncode != 0 and '公式高度超过' in result.stdout + result.stderr
        assert docx.read_bytes() == b'previous DOCX' and pdf.read_bytes() == b'previous PDF'
        # 哨兵用于失败原子性断言，不作为可打开的文档交付。
        docx.unlink()
        pdf.unlink()
        results['too_tall'] = {'rejected': True, 'previous_outputs_preserved': True}
        for name in ('tall_supported', 'page_flow', 'boxed_link_omml', 'boxed_link_latex', 'too_tall'):
            print('PASS', name, results[name], flush=True)
        (out / 'results.json').write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding='utf-8')
    return 0


if __name__ == '__main__':
    sys.exit(main())
