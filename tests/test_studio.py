"""Offline smoke tests. No desktop app is started."""
from pathlib import Path
import json
import subprocess
import sys
import tempfile
import unittest
from PIL import Image
from pptx import Presentation

ROOT=Path(__file__).resolve().parents[1]


class StudioSmoke(unittest.TestCase):
    def test_editable(self):
        with tempfile.TemporaryDirectory() as folder:
            def render(tag,*args):
                dest=Path(folder)/tag
                subprocess.run([sys.executable,str(ROOT/'scripts/studio.py'),
                                '--targets','pptx','--out',str(dest),*map(str,args)],check=True)
                self.assertEqual(json.loads((dest/'studio.json').read_text())['executed'],['pptx'])
                return dest/'figure.pptx'
            first=render('figure','--svg',ROOT/'assets/mechanism.svg')
            original=first.read_bytes()
            page=Presentation(str(first)).slides[0]
            texts=[s.text for s in page.shapes if s.has_text_frame and s.text]
            self.assertIn("Receptor",texts)
            self.assertEqual(len(texts),7)
            self.assertEqual(len(page.shapes),18)
            second=render('append','--spec',ROOT/'assets/steps.json','--deck',first)
            self.assertEqual(len(Presentation(str(second)).slides),2)
            self.assertEqual(first.read_bytes(),original)

    def test_gifs(self):
        for name in ('Illustrator','WPS','PowerPoint'):
            with Image.open(ROOT/'demos'/(name+'.gif')) as im:
                self.assertGreater(im.n_frames,4)
                for i in range(im.n_frames):
                    im.seek(i)
                    im.load()

if __name__=='__main__':
    unittest.main()
