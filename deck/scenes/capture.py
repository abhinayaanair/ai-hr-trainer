"""Render scene HTML files to MP4 + still PNG next to the deck. Usage: python3 capture.py masking scoring"""
import os, subprocess, sys, shutil, tempfile
from playwright.sync_api import sync_playwright

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.dirname(HERE)
FPS = 30
scenes = sys.argv[1:] or ['masking', 'scoring']

with sync_playwright() as p:
    b = p.chromium.launch()
    for name in scenes:
        pg = b.new_page(viewport={'width': 1920, 'height': 1080})
        pg.goto('file://' + os.path.join(HERE, name + '.html'))
        pg.evaluate('document.fonts.ready')
        pg.wait_for_timeout(800)
        dur = pg.evaluate('window.DURATION')
        frames = tempfile.mkdtemp(prefix=name + '_')
        n = int(dur * FPS)
        for i in range(n):
            pg.evaluate(f'render({i / FPS})')
            pg.screenshot(path=os.path.join(frames, f'{i:05d}.jpg'), type='jpeg', quality=92)
        pg.screenshot(path=os.path.join(OUT, name + '_still.png'))
        subprocess.run(['ffmpeg', '-y', '-loglevel', 'error', '-framerate', str(FPS), '-i', os.path.join(frames, '%05d.jpg'),
                        '-c:v', 'libx264', '-pix_fmt', 'yuv420p', '-crf', '22', '-preset', 'medium', '-movflags', '+faststart',
                        os.path.join(OUT, name + '.mp4')], check=True)
        shutil.rmtree(frames, ignore_errors=True)
        print(name, n, 'frames', os.path.getsize(os.path.join(OUT, name + '.mp4')) // 1024, 'KB', flush=True)
        pg.close()
    b.close()
