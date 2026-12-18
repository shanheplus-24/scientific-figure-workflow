import io
import math

from shapely.affinity import affine_transform
from shapely.geometry import box


class NativePictures:
    def add_image(self, p):
        clip = self.clip_of(p)
        p0, p1, p2 = p["p0"], p["p1"], p["p2"]
        x, y = p0
        ux, uy = p1[0] - x, p1[1] - y
        vx, vy = p2[0] - x, p2[1] - y
        det = ux * vy - uy * vx
        if det == 0:
            raise ValueError('degenerate bitmap destination')
        # A srcRect represents a rectangle in image coordinates, not its device bounds.
        l, t, r, b = 0., 0., 1., 1.
        if clip is not None:
            local = affine_transform(clip, (vy/det, -vx/det, -uy/det, ux/det,
                                            (vx*y-vy*x)/det, (uy*x-ux*y)/det))
            visible = box(0, 0, 1, 1).intersection(local)
            if visible.is_empty or visible.area == 0:
                return
            l, t, r, b = visible.bounds
            if not visible.equals(box(l, t, r, b)):
                raise ValueError('bitmap clip is not rectangular in image coordinates')
        # Decompose the two transformed axes in final DrawingML parent units.
        ax, ay = self.sx * ux, self.sy * uy
        bx, by = self.sx * vx, self.sy * vy
        w, h = math.hypot(ax, ay), math.hypot(bx, by)
        if abs(ax * bx + ay * by) > 1e-7 * w * h:
            raise ValueError('sheared bitmap cannot be represented by a picture transform')
        u, v = (l + r) / 2, (t + b) / 2
        cx, cy = self.E(x + ux*u + vx*v, y + uy*u + vy*v)
        w, h = w * (r - l), h * (b - t)
        if min(round(w), round(h)) < 1:
            raise ValueError('bitmap extent below DrawingML resolution')
        rot = round(math.degrees(math.atan2(ay, ax)) * 60000) % 21600000
        self.items.append({'k': 'pic', 'im': p['rgba'], 'offset': (cx-w/2, cy-h/2),
                           'extent': (w, h), 'rot': rot, 'flipV': ax*by-ay*bx < 0,
                           'crop': (l, t, 1-r, 1-b), 'alpha': p.get('alpha', 1)})

    def xml_pic(self, it):
        X0, Y0 = it['offset']
        w, h = it['extent']
        buf = io.BytesIO()
        it["im"].save(buf, "PNG", optimize=True)
        rid = self.media_cb(buf.getvalue())
        sid = self.next_id()
        self.stats["pics"] += 1
        c = it["crop"]
        src = ""
        if any(v > 1e-5 for v in c):
            src = '<a:srcRect l="%d" t="%d" r="%d" b="%d"/>' % tuple(int(round(v * 100000)) for v in c)
        fl = ' rot="%d"' % it['rot'] if it['rot'] else ''
        if it["flipV"]:
            fl += ' flipV="1"'
        alpha = '<a:alphaModFix amt="%d"/>' % round(it['alpha'] * 100000) if it['alpha'] != 1 else ''
        return ('<p:pic><p:nvPicPr><p:cNvPr id="%d" name="Picture %d"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
                '<p:blipFill><a:blip r:embed="%s">%s</a:blip>%s<a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                '<p:spPr><a:xfrm%s><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>') % (
            sid, sid, rid, alpha, src, fl, round(X0), round(Y0), round(w), round(h))

