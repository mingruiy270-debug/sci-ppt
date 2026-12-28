"""Offline regression tests using synthetic documents and diagrams only."""
import json
import sys
import unittest
from contextlib import redirect_stdout
from io import BytesIO, StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from PIL import Image, ImageDraw
from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT/'scripts'))
import build_deck
import check_delivery
import prepare_defense
import read_paper
from evidence_layout import compose, white_margins


class Workflow(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.d = Path(temp.name)
        self.path = self.d/'source.pptx'
        self.out = self.d/'defense.pptx'
        self.theme = dict(font='Arial',accent='23476A')
        self.pages = []
        for i,(w,h) in enumerate(((500,140),(220,350),(290,240)),1):
            im=Image.new('RGB',(w,h),'white')
            ImageDraw.Draw(im).rectangle((20,12,w-20,h-12),fill='#254876')
            im.save(self.d/f'{i}.png')
            self.pages.append(dict(title=f'Example {i}',layout='auto',
                                   images=[dict(path=f'{i}.png',trim_white=True)],
                                   insights=[dict(heading='Question',body='Synthetic observation')],
                                   anchors=[f'L{i}'],notes=f'Observation {i}'))
        (self.d/'paper.md').write_text('A\nB\nC\n',encoding='utf8')

    def make(self, pages=None, width=40/3):
        spec = self.d/'deck.json'
        spec.write_text(json.dumps(dict(paper='paper.md',size=[width,7.5],
                                      slides=pages or self.pages)),encoding='utf8')
        with redirect_stdout(StringIO()):
            build_deck.build(spec,self.path)
        return Presentation(self.path)

    def test_standard_and_wide_automatic_frames(self):
        for width in (10,40/3):
            deck = self.make(width=width)
            self.assertEqual(3,len(deck.slides))
            for i,s in enumerate(deck.slides,1):
                self.assertIn(f'paper.md · L{i}',s.notes_slide.notes_text_frame.text)
                img=next(o for o in s.shapes if o.shape_type==13)
                self.assertGreater(img.crop_left,0)
                self.assertEqual((self.d/f'{i}.png').read_bytes(),img.image.blob)
            self.assertEqual([],check_delivery.check(self.path,layout=True)['errors'])

    def test_relative_layout_and_projection(self):
        for mode in ('auto','bottom','side'):
            for n in range(1,4):
                slide = dict(self.pages[0],layout=mode,images=[p['images'][0] for p in self.pages[:n]])
                prepared = compose(slide,self.d,40/3,7.5,self.theme)
                boxes=[i['box'] for i in prepared['images']+prepared['texts']]
                self.assertEqual(n,len(prepared['images']))
                for i,(x,y,w,h) in enumerate(boxes):
                    self.assertGreater(min(w,h),0)
                    for a,b,c,d in boxes[:i]:
                        self.assertTrue(x+w<=a+.001 or a+c<=x+.001 or y+h<=b+.001 or b+d<=y+.001)
        wide=compose(self.pages[0],self.d,40/3,7.5,self.theme)
        tall=compose(self.pages[1],self.d,40/3,7.5,self.theme)
        self.assertGreater(wide['images'][0]['box'][2],11)
        self.assertGreater(tall['images'][0]['box'][3],5)

    def test_trim_is_conservative(self):
        im=Image.new('RGBA',(100,100),'white')
        im.putpixel((3,7),(254,254,254,255))
        l,t,r,b=white_margins(im)
        self.assertLess(l,.03)
        self.assertLess(t,.07)
        self.assertLessEqual(max(r,b),.28)

    def test_manuscript_docx(self):
        path=self.d/'text.docx'
        with ZipFile(path,'w') as z:
            z.writestr('word/document.xml','<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/><w:p><w:r><w:t>Fig.</w:t></w:r><w:r><w:t> 2</w:t></w:r></w:p></w:body></w:document>')
        self.assertEqual({'P2':'Fig. 2'},read_paper.read(path))

    def test_manuscript_pdf(self):
        try:
            import pymupdf
        except ImportError:
            self.skipTest('optional PyMuPDF unavailable')
        path=self.d/'text.pdf'
        with pymupdf.open() as doc:
            doc.new_page().insert_text((50,70),'Example 1')
            doc.new_page().insert_text((50,70),'Figure 2')
            doc.save(path)
        self.assertIn('Figure 2',read_paper.read(path)['p2'])

    def test_reject_invalid_sources_and_layout(self):
        for page in (dict(self.pages[0],anchors=['L7']),dict(self.pages[0],anchors=[]),
                     dict(self.pages[0],insights=['A'*800]),dict(self.pages[0],texts=[{}])):
            with self.assertRaises(ValueError):
                self.make([page])
        self.assertFalse(self.path.exists())

    def test_delivery_and_navigation(self):
        p=self.make()
        guide=self.d/'talk.md'
        with redirect_stdout(StringIO()):
            prepare_defense.build(p,dict(main=[[3,50],[1,25]],backup=[[2,'Other']],minutes=2),self.out,guide)
        doc=Presentation(self.out)
        self.assertEqual(4,len(doc.slides))
        self.assertEqual('Example 3',prepare_defense.title(doc.slides[0]))
        self.assertEqual('0',doc.slides[3]._element.get('show'))
        self.assertEqual(doc.slides[3],doc.slides[2].shapes[-1].click_action.target_slide)
        self.assertEqual(doc.slides[2],doc.slides[3].shapes[-1].click_action.target_slide)
        self.assertIn('01:15',guide.read_text(encoding='utf8'))
        self.assertEqual('PASS',check_delivery.check(self.out,baseline=self.path)['status'])
        self.assertEqual(3,len(Presentation(self.path).slides))

    def test_invalid_plans_do_not_write(self):
        for plan in (dict(main=[[1,1]]),dict(main=[[1,5],[2,5],[2,5]]),
                     dict(main=[[1,5],[2,60],[3,5]],minutes=1)):
            with self.assertRaises(ValueError):
                prepare_defense.build(self.make(),plan,self.out)
            self.assertFalse(self.out.exists())

    def test_corruption_and_overlap(self):
        with ZipFile(self.out,'w') as z:
            z.writestr('ppt/presentation.xml','<invalid/>')
            z.writestr('ppt/slides/slide1.xml','<empty/>')
        self.assertEqual('FAIL',check_delivery.check(self.out)['status'])
        deck=self.make()
        slide=deck.slides[0]
        pic=next(o for o in slide.shapes if o.shape_type==13)
        slide.shapes.add_textbox(pic.left,pic.top,pic.width,pic.height).text='Overlap'
        deck.save(self.out)
        self.assertTrue(any('overlap' in w for w in check_delivery.check(self.out,layout=True)['warnings']))

    def test_missing_picture_or_relationship_fails(self):
        self.make()
        with ZipFile(self.path) as source, ZipFile(self.out,'w') as broken:
            for name in source.namelist():
                if not name.startswith('ppt/media/'):
                    broken.writestr(name,source.read(name))
        self.assertEqual('FAIL',check_delivery.check(self.out)['status'])

    def test_blank_panel_rejected_before_output(self):
        Image.new('RGB',(180,120),'white').save(self.d/'1.png')
        with self.assertRaisesRegex(ValueError,'Blank figure'):
            self.make()
        self.assertFalse(self.path.exists())

    def test_legacy_manual_example(self):
        with redirect_stdout(StringIO()):
            build_deck.build(ROOT/'examples'/'synthetic_deck.json',self.path)
        self.assertEqual('PASS',check_delivery.check(self.path)['status'])

    def test_word_math_and_split_figure_caption(self):
        p=self.d/'equation.docx'
        with ZipFile(p,'w') as z:
            z.writestr('word/document.xml','''<w:document
                xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
                <w:body>
                <w:p><w:r><w:t>See Fig. 2B.</w:t><w:tab/></w:r><m:oMath>
                <m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e>
                <m:sup><m:r><m:t>3</m:t></m:r></m:sup></m:sSup></m:oMath></w:p>
                <w:p><w:r><w:t>Figure 20. Unrelated</w:t></w:r></w:p>
                <w:p><w:r><w:t>Figure 2. Example</w:t></w:r></w:p>
                <w:p><w:r><w:t>(A) First. (B) Second.</w:t></w:r></w:p>
                </w:body></w:document>''')
        doc=read_paper.read(p)
        self.assertEqual('See Fig. 2B. x^(3)',doc['P1'])
        self.assertEqual(['P1','P3','P4'],read_paper.figure_context(doc,2))

    def test_shifted_anchor_fails(self):
        self.make([dict(self.pages[0],anchor_checks={'L1':'A'})])
        with self.assertRaisesRegex(ValueError,'L1'):
            self.make([dict(self.pages[0],anchor_checks={'L1':'Wrong result'})])
        with self.assertRaises(ValueError):
            read_paper.check_anchors({'P1':'0.123'},['P1'],{'P1':'0.12'})

    def test_worksheet_header_offset_and_missing_values(self):
        try:
            import openpyxl
        except ImportError:
            self.skipTest('optional openpyxl unavailable')
        p=self.d/'supplement.xlsx'
        b=openpyxl.Workbook()
        s=b.active
        s.append(['Example']); s.append(['Group','Value'])
        s.append(['A',None]);s.append(['B',0])
        b.save(p)
        rows=dict(read_paper.table_rows(p,s.title,2))
        self.assertIsNone(rows[3]['Value'])
        self.assertEqual(0,rows[4]['Value'])
        with self.assertRaises(ValueError):
            list(read_paper.table_rows(p,s.title,1))

    def test_panel_view_preserves_aspect_and_full_tiff(self):
        p=self.d/'large.tiff'
        with Image.open(self.d/'1.png') as im:
            im.save(p)
        item=dict(path=p.name,panel=[.25,0,.75,1])
        d=self.make([dict(self.pages[0],images=[item])])
        img=next(o for o in d.slides[0].shapes if o.shape_type==13)
        self.assertEqual(img.image.blob,p.read_bytes())
        self.assertAlmostEqual(img.width/img.height,250/140,places=5)
        self.assertEqual(['left','right'],check_delivery.cropped_edges(img))
        self.assertEqual('UNVERIFIED',check_delivery.check(self.path,panel_edges=True)['status'])
        safe=dict(item,panel=[.01,0,.99,1],box=[.4,2,10,4])
        d=self.make([dict(title='Manual',images=[safe],anchors=['L2'])])
        img=next(o for o in d.slides[0].shapes if o.shape_type==13)
        self.assertEqual([],check_delivery.cropped_edges(img))
        self.assertAlmostEqual(img.crop_left,.01)
        self.assertEqual('PASS',check_delivery.check(self.path,panel_edges=True)['status'])
        for window in ([0,0,1,1.1],[.2,0,.1,1],[0,.5,1,.5]):
            with self.assertRaises(ValueError):
                self.make([dict(self.pages[0],images=[dict(item,panel=window)])])

    def test_guide_uses_original_sources_after_reordering(self):
        guide=self.d/'notes.md'
        plan=dict(main=[[2,25],[1,35]],backup=[[3,'Extra']],
                  sources={'2':'Fig. B','3':'Dataset C'},closing_notes='Thank you')
        with redirect_stdout(StringIO()):
            prepare_defense.build(self.make(),plan,self.out,guide)
        doc=guide.read_text(encoding='utf8')
        self.assertLess(doc.index('Fig. B'),doc.index('Observation 2'))
        self.assertLess(doc.index('Thank you'),doc.index('Dataset C'))
        self.assertIn('第 4 页',doc)

    def test_group_titles_and_full_backup_questions(self):
        deck=self.make()
        guide=self.d/'talk.md'
        for slide in deck.slides:
            t=next(o for o in slide.shapes if o.name=='title')
            g=slide.shapes.add_group_shape([t])
            slide.shapes.add_group_shape([g])
        plan=dict(main=[[2,30],[3,50]],backup=[[1,'Short']],discussion='Questions',
                  sources={'1':'Table 1','3':'Figure 3'})
        with redirect_stdout(StringIO()):
            prepare_defense.build(deck,plan,self.out,guide)
        text=guide.read_text(encoding='utf-8')
        self.assertIn('## 01　Example 2',text)
        self.assertIn('## 03　Questions',text)
        self.assertIn('### 01　Example 1　·　放映文件第 4 页',text)
        self.assertEqual([],check_delivery.check(self.out,guide=guide,layout=True)['errors'])

    def test_guide_detects_stale_notes_titles_times_and_targets(self):
        guide=self.d/'talk.md'
        with redirect_stdout(StringIO()):
            prepare_defense.build(self.make(),dict(main=[[1,35],[2,15]],backup=[[3,'Short']]),self.out,guide)
        raw=guide.read_text(encoding='utf-8')
        self.assertEqual([],check_delivery.check(self.out,guide=guide)['errors'])
        for before,after in [('Observation 1','Observation 2'),('Example 2','Other'),
                             ('00:35–00:50','00:32–00:50'),('第 4 页','第 3 页'),
                             ('## 01　','## 02　'),('### 01　','## 04　')]:
            with self.subTest(before=before):
                self.assertIn(before,raw)
                guide.write_text(raw.replace(before,after),encoding='utf-8')
                self.assertEqual('FAIL',check_delivery.check(self.out,guide=guide)['status'])
        guide.write_text(raw,encoding='utf-8')
        doc=Presentation(self.out)
        doc.slides[-1].notes_slide.notes_text_frame.clear()
        doc.save(self.out)
        self.assertTrue(any('empty speaker' in e for e in check_delivery.check(self.out,guide=guide)['errors']))

    def test_guide_checks_final_links_after_editing(self):
        guide=self.d/'talk.md'
        plan=dict(main=[[1,35]],backup=[[2,'A'],[3,'B']],sources={2:'Fig. 1\nTable 2'})
        with redirect_stdout(StringIO()):
            prepare_defense.build(self.make(),plan,self.out,guide)
        self.assertEqual([],check_delivery.check(self.out,guide=guide)['errors'])
        doc=Presentation(self.out)
        doc.slides[2].shapes[-1].click_action.target_slide=doc.slides[0]
        doc.save(self.out)
        self.assertTrue(any('return links' in e for e in check_delivery.check(self.out,guide=guide)['errors']))

    def test_nested_group_projection_coordinates(self):
        from pptx.util import Inches
        p=Presentation()
        s=p.slides.add_slide(p.slide_layouts[6])
        obj=s.shapes.add_textbox(Inches(2),Inches(1),Inches(1),Inches(1))
        obj.text='Caption'
        inner=s.shapes.add_group_shape([obj])
        outer=s.shapes.add_group_shape([inner])
        outer.left,outer.top,outer.width=Inches(5),Inches(4),Inches(2)
        box=next(check_delivery.layout_objects(s.shapes))[1]
        self.assertEqual(tuple(map(Inches,[5,4,2,1])),box)
        s.shapes.add_textbox(Inches(6),Inches(4),Inches(1),Inches(1)).text='Overlap'
        p.save(self.out)
        self.assertTrue(any('overlap' in w for w in check_delivery.check(self.out,layout=True)['warnings']))
        outer.rotation=90
        p.save(self.out)
        self.assertTrue(any('transformed group' in w for w in check_delivery.check(self.out,layout=True)['warnings']))


if __name__=='__main__':
    unittest.main()
