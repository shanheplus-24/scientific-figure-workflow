"""Affine and Bezier helpers for SVG primitives (SVG user coordinates)."""

IDENT = (1., 0., 0., 1., 0., 0.)


def compose(x, y):
    """Apply x, then y."""
    a, b, c, d, e, f = x
    A, B, C, D, E, F = y
    return (a*A+b*C, a*B+b*D, c*A+d*C, c*B+d*D,
            e*A+f*C+E, e*B+f*D+F)


def apply(m, x, y):
    return (m[0]*x + m[2]*y + m[4], m[1]*x + m[3]*y + m[5])


def flatten(cmds, steps=12):
    out = []
    cx = cy = 0.
    for c in cmds:
        if c[0] in ('M', 'L'):
            cx, cy = c[1:]
            out.append((cx, cy))
        elif c[0] == 'C':
            x1, y1, x2, y2, x3, y3 = c[1:]
            for k in range(1, steps + 1):
                t = k / steps
                u = 1 - t
                out.append((u**3*cx + 3*u*u*t*x1 + 3*u*t*t*x2 + t**3*x3,
                            u**3*cy + 3*u*u*t*y1 + 3*u*t*t*y2 + t**3*y3))
            cx, cy = x3, y3
    return out
