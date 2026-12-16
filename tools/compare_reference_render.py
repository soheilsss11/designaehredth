"""Report page-by-page pixel differences between two same-size PDF renders.

Usage: python tools/compare_reference_render.py reference.pdf candidate.pdf
This detects obvious visual regressions, not semantic/typographic equivalence.
"""
import sys
import pymupdf

if len(sys.argv) != 3:
    raise SystemExit(__doc__)
reference, candidate = (pymupdf.open(path) for path in sys.argv[1:])
if len(reference) != len(candidate):
    raise SystemExit(f'Page count mismatch: {len(reference)} vs {len(candidate)}')
print('page,mean_absolute_rgb_difference,changed_pixels_percent')
for i, (source, actual) in enumerate(zip(reference, candidate), 1):
    if any(abs(x-y) > 0.1 for x,y in zip(source.rect, actual.rect)):
        raise SystemExit(f'Page {i}: dimensions differ: {source.rect}, {actual.rect}')
    a = source.get_pixmap(matrix=pymupdf.Matrix(.5,.5), colorspace=pymupdf.csRGB, alpha=False)
    b = actual.get_pixmap(matrix=pymupdf.Matrix(.5,.5), colorspace=pymupdf.csRGB, alpha=False)
    if (a.width, a.height) != (b.width, b.height):
        raise SystemExit(f'Page {i}: render sizes differ')
    left, right = a.samples, b.samples
    total = sum(abs(x-y) for x,y in zip(left,right))
    changed = sum(any(abs(left[j+k]-right[j+k]) > 16 for k in range(3))
                  for j in range(0,len(left),3))
    print(f'{i},{total/len(left):.2f},{100*changed/(len(left)//3):.2f}')
