"""Parametric Sculpted Ergonomic Wireless Vertical Mouse builder for SOLIDWORKS 2026."""

import math
import os
import struct
import sys
import traceback
import pythoncom
import win32com.client


OUT_DIR = os.environ.get("SW_OUT_DIR", os.path.dirname(os.path.abspath(__file__)))
FALLBACK_TEMPLATE = r"C:\ProgramData\SOLIDWORKS\SOLIDWORKS 2026\templates\Part.PRTDOT"
PART_BASENAME = "Vertical_Ergonomic_Mouse"

# swconst.tlb verified constants
SW_PLANE_DIST = 8
SW_PLANE_FLIP = 256
SW_END_BLIND = 0
SW_END_THROUGH_ALL = 1
SW_END_MID_PLANE = 6
SW_DISPLAY_PLANES = 5
SW_THIS_CONFIG = 1

# Stations along +Z (mm): (z, x_L, x_R, x_peak, y_peak, w_crest, scoop_in, palm_bulge)
STATIONS = [
    (  1.5, -10.0, 12.0,   1.0, 12.0, 4.0,  0.0, 2.0),  # rear heel tip
    ( 11.0, -21.0, 24.0,   1.0, 28.0, 5.5,  2.5, 5.0),  # rear heel
    ( 26.0, -29.0, 33.0,  -1.5, 46.0, 6.5,  6.5, 7.0),  # lower palm dome
    ( 44.0, -32.0, 34.0,  -5.5, 61.0, 6.5, 10.5, 6.5),  # widest palm & mid thumb rest
    ( 62.0, -31.0, 33.0,  -9.5, 71.0, 6.0, 13.5, 4.5),  # deepest thumb cave
    ( 79.0, -29.0, 31.0, -12.0, 75.0, 5.5, 12.5, 3.0),  # dorsal crest peak / DPI zone
    ( 95.0, -23.5, 26.0, -10.5, 65.0, 5.0,  8.5, 2.5),  # scroll wheel & click mid
    (110.0, -15.5, 18.0,  -6.0, 42.0, 4.0,  3.0, 2.0),  # front button tips
    (121.0,  -6.5,  8.5,  -1.0, 14.0, 2.5,  0.0, 1.0),  # rounded front nose
]

MAT_MATTE_BLACK = [0.13, 0.13, 0.14, 0.50, 0.70, 0.25, 0.35, 0.0, 0.0]
MAT_DARK_RUBBER = [0.06, 0.06, 0.07, 0.50, 0.65, 0.18, 0.25, 0.0, 0.0]
MAT_SILVER = [0.82, 0.84, 0.87, 0.40, 0.85, 0.90, 0.85, 0.0, 0.0]


def mm(val_mm: float) -> float:
    return float(val_mm) / 1000.0


def vr8(seq):
    return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(x) for x in seq])


def station_pts(st):
    """Return 16 counter-clockwise (x, y) points in mm for a station tuple."""
    _, xL, xR, xp, yp, wc, sc, pb = st
    yb = -0.6
    h = yp - yb
    xr = xp - wc
    return [
        (xL + 2.8, yb),
        (0.5 * (xL + xR), yb),
        (xR - 3.2, yb),
        (xR, yb + 2.2),
        (xR - 0.12 * (xR - xp) + 0.35 * pb, yb + 0.24 * h),
        (xR - 0.42 * (xR - xp) + 0.50 * pb, yb + 0.54 * h),
        (xR - 0.72 * (xR - xp) + 0.25 * pb, yb + 0.80 * h),
        (xp + wc, yp - 1.2),
        (xp, yp),
        (xr, yp - 1.2),
        (xr - 0.10 * (xr - xL) + 0.35 * sc, yb + 0.80 * h),
        (xr - 0.25 * (xr - xL) + 0.85 * sc, yb + 0.56 * h),
        (xr - 0.45 * (xr - xL) + 1.00 * sc, yb + 0.36 * h),
        (xr - 0.78 * (xr - xL) + 0.35 * sc, yb + 0.18 * h),
        (xL, yb + max(2.5, 0.09 * h + 1.2)),
        (xL + 0.5, yb + 1.5),
    ]


def interp_station(z_q: float):
    for i in range(len(STATIONS) - 1):
        z0, z1 = STATIONS[i][0], STATIONS[i + 1][0]
        if z0 <= z_q <= z1:
            u = (z_q - z0) / (z1 - z0)
            return tuple(a + u * (b - a) for a, b in zip(STATIONS[i], STATIONS[i + 1]))
    raise ValueError(f"z={z_q} outside station range.")


def check_simple_ccw_polygon(pts, z_mm: float):
    area = 0.0
    n = len(pts)
    for i in range(n):
        x1, y1 = pts[i]
        x2, y2 = pts[(i + 1) % n]
        area += x1 * y2 - x2 * y1
    area *= 0.5
    if area <= 0.0:
        raise ValueError(f"Non-CCW polygon at z={z_mm}: signed_area={area}")

    def ccw(a, b, c):
        return (c[1] - a[1]) * (b[0] - a[0]) > (b[1] - a[1]) * (c[0] - a[0])

    for i in range(n):
        a, b = pts[i], pts[(i + 1) % n]
        for j in range(i + 2, n):
            if i == 0 and j == n - 1:
                continue
            c, d = pts[j], pts[(j + 1) % n]
            if ccw(a, c, d) != ccw(b, c, d) and ccw(a, b, c) != ccw(a, b, d):
                raise ValueError(f"Self-intersection at z={z_mm} between edges {i} and {j}")


def model_to_sketch(xf_data, x_mm: float, y_mm: float, z_mm: float):
    """Transform 3D model coordinates (mm) into active sketch local (u, v) in meters."""
    xm, ym, zm = mm(x_mm), mm(y_mm), mm(z_mm)
    u = xm * xf_data[0] + ym * xf_data[3] + zm * xf_data[6] + xf_data[9]
    v = xm * xf_data[1] + ym * xf_data[4] + zm * xf_data[7] + xf_data[10]
    return float(u), float(v)


def create_offset_plane(model, null_disp, base_plane: str, dist_mm: float, flip: bool = False):
    model.ClearSelection2(True)
    if not model.Extension.SelectByID2(base_plane, "PLANE", 0.0, 0.0, 0.0, False, 0, null_disp, 0):
        raise RuntimeError(f"Failed to select base plane '{base_plane}'.")
    flags = SW_PLANE_DIST | (SW_PLANE_FLIP if flip else 0)
    rp = model.FeatureManager.InsertRefPlane(flags, mm(abs(dist_mm)), 0, 0.0, 0, 0.0)
    if rp is None:
        raise RuntimeError(f"InsertRefPlane failed on '{base_plane}' dist={dist_mm} flip={flip}.")
    return rp


def run_sketch_on(model, null_disp, plane_target, draw_fn):
    """Open sketch on named plane or feature object, pass (sm, xf_data) to draw_fn, close, and select."""
    sm = model.SketchManager
    model.ClearSelection2(True)
    if isinstance(plane_target, str):
        ok = model.Extension.SelectByID2(plane_target, "PLANE", 0.0, 0.0, 0.0, False, 0, null_disp, 0)
    else:
        ok = plane_target.Select2(False, 0)
    if not ok:
        raise RuntimeError(f"Failed to select plane '{plane_target}'.")

    sm.AddToDB = True
    sm.DisplayWhenAdded = False
    try:
        sm.InsertSketch(True)
        xf_data = sm.ActiveSketch.ModelToSketchTransform.ArrayData
        draw_fn(sm, xf_data)
        sm.InsertSketch(True)
    finally:
        sm.AddToDB = False
        sm.DisplayWhenAdded = True

    sk_feat = model.FeatureByPositionReverse(0)
    if sk_feat is None or not sk_feat.Select2(False, 0):
        raise RuntimeError("Failed to select created sketch feature.")
    return sk_feat


def draw_rect_3d(sm, xf_data, p1_mm, p2_mm):
    u1, v1 = model_to_sketch(xf_data, *p1_mm)
    u2, v2 = model_to_sketch(xf_data, *p2_mm)
    res = sm.CreateCornerRectangle(u1, v1, 0.0, u2, v2, 0.0)
    if res is None:
        raise RuntimeError("CreateCornerRectangle returned None.")


def draw_circle_3d(sm, xf_data, center_mm, radius_mm: float):
    uc, vc = model_to_sketch(xf_data, *center_mm)
    seg = sm.CreateCircleByRadius(uc, vc, 0.0, mm(radius_mm))
    if seg is None:
        raise RuntimeError("CreateCircleByRadius returned None.")


def draw_pill_3d(sm, xf_data, c1_mm, c2_mm, width_mm: float):
    """Draw a stadium/pill slot with arc centers c1_mm, c2_mm and given width."""
    u1, v1 = model_to_sketch(xf_data, *c1_mm)
    u2, v2 = model_to_sketch(xf_data, *c2_mm)
    slot = sm.CreateSketchSlot(
        0, 0, mm(width_mm),
        u1, v1, 0.0,
        u2, v2, 0.0,
        0.0, 0.0, 0.0,
        1, False,
    )
    if slot is None:
        raise RuntimeError("CreateSketchSlot returned None.")


def extrude_feature(fm, depth_mm: float, dir_flip: bool = False, end_cond: int = SW_END_BLIND, merge: bool = True):
    feat = fm.FeatureExtrusion2(
        True, False, dir_flip,
        end_cond, SW_END_BLIND,
        mm(depth_mm), 0.0,
        False, False, False, False, 0.0, 0.0,
        False, False, False, False,
        merge, True, True,
        0, 0.0, False,
    )
    if feat is None:
        raise RuntimeError(f"FeatureExtrusion2 failed (depth={depth_mm} mm, merge={merge}).")
    return feat


def cut_feature(fm, depth_mm: float = 0.0, dir_flip: bool = False, end_cond: int = SW_END_BLIND, single_ended: bool = True):
    t2 = SW_END_BLIND if single_ended else end_cond
    feat = fm.FeatureCut4(
        single_ended, False, dir_flip,
        end_cond, t2,
        mm(depth_mm), 0.0,
        False, False, False, False, 0.0, 0.0,
        False, False, False, False,
        False, True, True,
        False, False, False,
        0, 0.0, False, False,
    )
    if feat is None:
        raise RuntimeError(f"FeatureCut4 failed (depth={depth_mm} mm, end_cond={end_cond}).")
    return feat


def apply_feature_color(feat, rgb_props):
    try:
        empty_cfg = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_BSTR, [""])
        feat.SetMaterialPropertyValues2(vr8(rgb_props), SW_THIS_CONFIG, empty_cfg)
    except Exception:
        try:
            feat.SetMaterialPropertyValues2(vr8(rgb_props), SW_THIS_CONFIG, None)
        except Exception as exc:
            print(f"Color warning on {feat.Name}: {exc}")


def click_surface_seam_crossing(z_q: float, origin_xy, normal_xy, tangent_xy):
    pts = station_pts(interp_station(z_q))
    for k in range(3, 8):
        p1, p2 = pts[k], pts[k + 1]
        d1 = (p1[0] - origin_xy[0]) * tangent_xy[0] + (p1[1] - origin_xy[1]) * tangent_xy[1]
        d2 = (p2[0] - origin_xy[0]) * tangent_xy[0] + (p2[1] - origin_xy[1]) * tangent_xy[1]
        if d1 * d2 <= 0.0 and abs(d2 - d1) > 1e-9:
            f = -d1 / (d2 - d1)
            px = p1[0] + f * (p2[0] - p1[0])
            py = p1[1] + f * (p2[1] - p1[1])
            return px, py
    raise RuntimeError(f"Click seam ray did not intersect station z={z_q}.")


def main() -> int:
    os.makedirs(OUT_DIR, exist_ok=True)
    null_disp = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

    sw = win32com.client.GetActiveObject("SldWorks.Application")
    print(f"Connected to SOLIDWORKS {sw.RevisionNumber}")

    try:
        sw.CloseDoc(f"{PART_BASENAME}.SLDPRT")
    except Exception:
        pass

    template = sw.GetUserPreferenceStringValue(8)
    if not template or not os.path.exists(template):
        template = FALLBACK_TEMPLATE
    if not os.path.exists(template):
        raise FileNotFoundError(f"Part template not found: {template}")

    model = sw.NewDocument(template, 0, 0.0, 0.0)
    if model is None:
        raise RuntimeError("sw.NewDocument returned None.")

    fm = model.FeatureManager
    ext = model.Extension

    # 1. Sculpted Ergonomic Main Body (9-station Loft-MainBody)
    planes_by_z = {}
    loft_sketches = []
    for st in STATIONS:
        z_mm = st[0]
        pts = station_pts(st)
        check_simple_ccw_polygon(pts, z_mm)
        rp = create_offset_plane(model, null_disp, "Front Plane", z_mm, flip=False)
        planes_by_z[z_mm] = rp

        def draw_station(sm, xf_data, pts=pts, z_mm=z_mm):
            flat = []
            for x_mm, y_mm in pts:
                u, v = model_to_sketch(xf_data, x_mm, y_mm, z_mm)
                flat.extend([u, v, 0.0])
            u0, v0 = model_to_sketch(xf_data, pts[0][0], pts[0][1], z_mm)
            flat.extend([u0, v0, 0.0])
            if sm.CreateSpline2(vr8(flat), False) is None:
                raise RuntimeError(f"CreateSpline2 failed at z={z_mm}.")

        sk_feat = run_sketch_on(model, null_disp, rp, draw_station)
        loft_sketches.append(sk_feat)

    model.ClearSelection2(True)
    for idx, sk_feat in enumerate(loft_sketches):
        if not sk_feat.Select2(idx > 0, 1):
            raise RuntimeError(f"Failed to select loft sketch {sk_feat.Name}")
    loft_body = fm.InsertProtrusionBlend(
        False, True, False, 1.0,
        0, 0, 1.0, 1.0,
        True, True,
        False, 0.0, 0.0, 0,
        True, True, True,
    )
    if loft_body is None:
        raise RuntimeError("InsertProtrusionBlend failed for Loft-MainBody.")
    apply_feature_color(loft_body, MAT_MATTE_BLACK)

    # 2. Razor-Flat Desk Base Trim (cut everything below Y = 0)
    run_sketch_on(
        model, null_disp, "Front Plane",
        lambda sm, xf: draw_rect_3d(sm, xf, (-60.0, -10.0, 0.0), (60.0, 0.0, 0.0)),
    )
    cut_feature(fm, end_cond=SW_END_THROUGH_ALL, single_ended=False)

    # 3. Right-Side Click Surface Details (Plane_WheelMid via CreatePlaneFixed2)
    pts92 = station_pts(interp_station(92.0))
    p_mid = pts92[5]
    dx = pts92[6][0] - pts92[4][0]
    dy = pts92[6][1] - pts92[4][1]
    seg_len = math.hypot(dx, dy)
    nx, ny = dy / seg_len, -dx / seg_len
    tx, ty = -ny, nx

    plane_wheel = model.CreatePlaneFixed2(
        vr8([mm(p_mid[0]), mm(p_mid[1]), 0.0]),
        vr8([mm(p_mid[0] + 50.0 * nx), mm(p_mid[1] + 50.0 * ny), 0.0]),
        vr8([mm(p_mid[0]), mm(p_mid[1]), 0.10]),
        True,
    )
    if plane_wheel is None:
        raise RuntimeError("CreatePlaneFixed2 failed for Plane_WheelMid.")

    wheel_center_3d = (p_mid[0] - 5.5 * nx, p_mid[1] - 5.5 * ny, 93.0)

    # 3a. Scroll Wheel Pocket (Cut BEFORE adding wheel/rim bodies)
    run_sketch_on(
        model, null_disp, plane_wheel,
        lambda sm, xf: draw_circle_3d(sm, xf, wheel_center_3d, 12.5),
    )
    cut_feature(fm, depth_mm=9.2, end_cond=SW_END_MID_PLANE, single_ended=True)

    # 3b. L/R Click Split Seam tracing true compound click surface along Plane_WheelMid
    def draw_click_seam(sm, xf):
        z_samples = [65.0, 70.0, 75.0, 80.0, 85.0, 90.0, 95.0, 100.0, 105.0, 110.0, 115.0]
        inner_uv = []
        outer_uv = []
        for z_q in z_samples:
            px, py = click_surface_seam_crossing(z_q, p_mid, (nx, ny), (tx, ty))
            inner_uv.append(model_to_sketch(xf, px - 2.2 * nx, py - 2.2 * ny, z_q))
            outer_uv.append(model_to_sketch(xf, px + 6.0 * nx, py + 6.0 * ny, z_q))
        loop = inner_uv + list(reversed(outer_uv)) + [inner_uv[0]]
        flat = []
        for u, v in loop:
            flat.extend([u, v, 0.0])
        if sm.CreateSpline2(vr8(flat), False) is None:
            raise RuntimeError("CreateSpline2 failed for Cut-ClickSplit.")

    run_sketch_on(model, null_disp, plane_wheel, draw_click_seam)
    cut_feature(fm, depth_mm=1.0, end_cond=SW_END_MID_PLANE, single_ended=True)

    # 4. Underside Cuts on Main Body (performed BEFORE Merge=False feet/rims/wheel)
    vol_before_bottom_cuts = float(model.GetMassProperties[3])

    # 4a. Optical Sensor Oval Recess (pill 18x8.5 mm at X=+1, Z=58) + inner lens Ø4.5 mm
    run_sketch_on(
        model, null_disp, "Top Plane",
        lambda sm, xf: draw_pill_3d(sm, xf, (1.0, 0.0, 58.0 - 4.75), (1.0, 0.0, 58.0 + 4.75), 8.5),
    )
    cut_feature(fm, depth_mm=2.5, dir_flip=True, end_cond=SW_END_BLIND, single_ended=True)

    run_sketch_on(
        model, null_disp, "Top Plane",
        lambda sm, xf: draw_circle_3d(sm, xf, (1.0, 0.0, 58.0), 2.25),
    )
    cut_feature(fm, depth_mm=4.5, dir_flip=True, end_cond=SW_END_BLIND, single_ended=True)

    # 4b. Power Switch Pocket (5.0 x 7.5 mm at X=-11.5, Z=58)
    run_sketch_on(
        model, null_disp, "Top Plane",
        lambda sm, xf: draw_rect_3d(sm, xf, (-14.0, 0.0, 54.25), (-9.0, 0.0, 61.75)),
    )
    cut_feature(fm, depth_mm=2.5, dir_flip=True, end_cond=SW_END_BLIND, single_ended=True)

    # 4c. Label / Spec Plate Recess (X in [-15, +17], Z in [26, 47] with 2 mm bridge to sensor oval)
    run_sketch_on(
        model, null_disp, "Top Plane",
        lambda sm, xf: draw_rect_3d(sm, xf, (-15.0, 0.0, 26.0), (17.0, 0.0, 47.0)),
    )
    cut_feature(fm, depth_mm=0.5, dir_flip=True, end_cond=SW_END_BLIND, single_ended=True)

    # 4d. Rear USB Nano-Receiver Storage Slot (X in [-6.5, +6.5], Z in [11, 18.5])
    run_sketch_on(
        model, null_disp, "Top Plane",
        lambda sm, xf: draw_rect_3d(sm, xf, (-6.5, 0.0, 11.0), (6.5, 0.0, 18.5)),
    )
    cut_feature(fm, depth_mm=10.0, dir_flip=True, end_cond=SW_END_BLIND, single_ended=True)

    # 4e. Front Nose USB Charging Port Recess (on z=121 plane, cut inward -Z)
    run_sketch_on(
        model, null_disp, planes_by_z[121.0],
        lambda sm, xf: draw_pill_3d(sm, xf, (0.8 - 2.15, 4.8, 121.0), (0.8 + 2.15, 4.8, 121.0), 3.2),
    )
    cut_feature(fm, depth_mm=6.5, dir_flip=False, end_cond=SW_END_BLIND, single_ended=True)

    vol_after_bottom_cuts = float(model.GetMassProperties[3])
    if vol_after_bottom_cuts >= vol_before_bottom_cuts:
        raise RuntimeError(
            f"Underside cuts did not reduce volume ({vol_before_bottom_cuts:.6e} -> {vol_after_bottom_cuts:.6e})."
        )

    # 5. Scroll Wheel Rubber Tire + Twin Silver Metallic Rims (Merge=False)
    run_sketch_on(
        model, null_disp, plane_wheel,
        lambda sm, xf: draw_circle_3d(sm, xf, wheel_center_3d, 11.25),
    )
    wheel_tire = extrude_feature(fm, depth_mm=6.2, end_cond=SW_END_MID_PLANE, merge=False)
    apply_feature_color(wheel_tire, MAT_DARK_RUBBER)

    run_sketch_on(
        model, null_disp, plane_wheel,
        lambda sm, xf: draw_circle_3d(sm, xf, wheel_center_3d, 10.25),
    )
    wheel_rims = extrude_feature(fm, depth_mm=7.8, end_cond=SW_END_MID_PLANE, merge=False)
    apply_feature_color(wheel_rims, MAT_SILVER)

    # 6. Top Dorsal DPI Button (Y=69.0 -> 76.8 mm, Merge=False)
    plane_dpi = create_offset_plane(model, null_disp, "Top Plane", 69.0, flip=False)
    run_sketch_on(
        model, null_disp, plane_dpi,
        lambda sm, xf: draw_pill_3d(sm, xf, (-11.5, 69.0, 79.0 - 3.4), (-11.5, 69.0, 79.0 + 3.4), 5.2),
    )
    dpi_btn = extrude_feature(fm, depth_mm=7.8, dir_flip=False, end_cond=SW_END_BLIND, merge=False)
    apply_feature_color(dpi_btn, MAT_DARK_RUBBER)

    # 7. Thumb-Side Forward & Backward Buttons (from X=-5.5 mm toward -X, Merge=False)
    plane_thumb = create_offset_plane(model, null_disp, "Right Plane", 5.5, flip=True)

    # Back button: Z=61, Y=55.5, +16 deg, 14x5.2 mm -> center-to-center half = 4.4 mm
    half_cc = (14.0 - 5.2) / 2.0
    dz_b = half_cc * math.cos(math.radians(16.0))
    dy_b = half_cc * math.sin(math.radians(16.0))
    run_sketch_on(
        model, null_disp, plane_thumb,
        lambda sm, xf: draw_pill_3d(sm, xf, (-5.5, 55.5 - dy_b, 61.0 - dz_b), (-5.5, 55.5 + dy_b, 61.0 + dz_b), 5.2),
    )
    back_btn = extrude_feature(fm, depth_mm=10.2, dir_flip=True, end_cond=SW_END_BLIND, merge=False)
    apply_feature_color(back_btn, MAT_DARK_RUBBER)

    # Forward button: Z=79, Y=59.0, +8 deg, 14x5.2 mm
    dz_f = half_cc * math.cos(math.radians(8.0))
    dy_f = half_cc * math.sin(math.radians(8.0))
    run_sketch_on(
        model, null_disp, plane_thumb,
        lambda sm, xf: draw_pill_3d(sm, xf, (-5.5, 59.0 - dy_f, 79.0 - dz_f), (-5.5, 59.0 + dy_f, 79.0 + dz_f), 5.2),
    )
    fwd_btn = extrude_feature(fm, depth_mm=11.2, dir_flip=True, end_cond=SW_END_BLIND, merge=False)
    apply_feature_color(fwd_btn, MAT_DARK_RUBBER)

    # 8. Sweeping Silver Accent Trim along Lower Thumb Wing (5-station conformal loft, Merge=False)
    trim_specs = []
    for z_q, seg_idx, frac, rad in [
        (26.0, 14, 0.15, 0.65),
        (44.0, 14, 0.25, 1.05),
        (62.0, 14, 0.65, 1.15),
        (79.0, 13, 0.35, 0.95),
        (95.0, 13, 0.70, 0.60),
    ]:
        pts_q = station_pts(interp_station(z_q))
        p_a = pts_q[seg_idx]
        p_b = pts_q[seg_idx - 1]
        cx = p_a[0] + frac * (p_b[0] - p_a[0])
        cy = p_a[1] + frac * (p_b[1] - p_a[1])
        trim_sk = run_sketch_on(
            model, null_disp, planes_by_z[z_q],
            lambda sm, xf, cx=cx, cy=cy, z_q=z_q, rad=rad: draw_circle_3d(sm, xf, (cx, cy, z_q), rad),
        )
        trim_specs.append(trim_sk)

    model.ClearSelection2(True)
    for idx, sk_feat in enumerate(trim_specs):
        if not sk_feat.Select2(idx > 0, 1):
            raise RuntimeError(f"Failed to select silver trim sketch {sk_feat.Name}")
    silver_trim = fm.InsertProtrusionBlend(
        False, True, False, 1.0,
        0, 0, 1.0, 1.0,
        True, True,
        False, 0.0, 0.0, 0,
        False, True, True,
    )
    if silver_trim is None:
        raise RuntimeError("InsertProtrusionBlend failed for Boss-SilverTrim.")
    apply_feature_color(silver_trim, MAT_SILVER)

    # 9. 4 Circular PTFE Gliding Feet on Underside (Merge=False, extrude -Y 0.7 mm)
    def draw_feet(sm, xf):
        for fx, fz in [(-14.0, 19.0), (17.0, 21.0), (-13.0, 98.0), (14.0, 95.0)]:
            draw_circle_3d(sm, xf, (fx, 0.0, fz), 4.0)

    run_sketch_on(model, null_disp, "Top Plane", draw_feet)
    feet_feat = extrude_feature(fm, depth_mm=0.7, dir_flip=True, end_cond=SW_END_BLIND, merge=False)
    apply_feature_color(feet_feat, MAT_DARK_RUBBER)

    # 10. Material, Clean Viewport Display & Verification
    try:
        model.SetMaterialPropertyName2("", "solidworks materials.sldmat", "ABS")
    except Exception as exc:
        print(f"Material assignment note: {exc}")

    try:
        model.SetUserPreferenceToggle(SW_DISPLAY_PLANES, False)
    except Exception:
        pass

    model.ClearSelection2(True)
    model.ForceRebuild3(False)
    model.ShowNamedView2("*Isometric", 7)
    model.ViewZoomtofit2()

    box = model.GetPartBox(True)
    pbox_w = (box[3] - box[0]) * 1000.0
    pbox_h = (box[4] - box[1]) * 1000.0
    pbox_l = (box[5] - box[2]) * 1000.0
    print(f"CAD Hull Box (mm): X={pbox_w:.2f} | Y={pbox_h:.2f} | Z={pbox_l:.2f}")

    mp = model.GetMassProperties
    vol_cm3 = float(mp[3]) * 1e6
    area_cm2 = float(mp[4]) * 1e4
    mass_g = float(mp[5]) * 1000.0
    print(f"Volume: {vol_cm3:.2f} cm^3 | Surface Area: {area_cm2:.2f} cm^2 | Mass (ABS): {mass_g:.2f} g")

    # 11. Export SLDPRT, STEP, STL
    exports = [
        os.path.join(OUT_DIR, f"{PART_BASENAME}.SLDPRT"),
        os.path.join(OUT_DIR, f"{PART_BASENAME}.STEP"),
        os.path.join(OUT_DIR, f"{PART_BASENAME}.STL"),
    ]
    for path in exports:
        rc = model.SaveAs3(path, 0, 1)
        if rc != 0:
            raise RuntimeError(f"SaveAs3 failed for {path} with code {rc}")
        sz = os.path.getsize(path)
        if sz <= 10240:
            raise RuntimeError(f"Exported file too small ({sz} bytes): {path}")
        print(f"Exported: {path} ({sz} bytes)")

    # 12. Exact surface bounding box from exported binary STL (mm)
    stl_path = exports[2]
    with open(stl_path, "rb") as f:
        data = f.read()
    tri_count = struct.unpack("<I", data[80:84])[0]
    if len(data) != 84 + tri_count * 50:
        raise RuntimeError(f"Unexpected STL format/size in {stl_path}.")
    xs, ys, zs = [], [], []
    for off in range(84, len(data), 50):
        vals = struct.unpack("<9f", data[off + 12:off + 48])
        xs.extend((vals[0], vals[3], vals[6]))
        ys.extend((vals[1], vals[4], vals[7]))
        zs.extend((vals[2], vals[5], vals[8]))
    wid_mm = max(xs) - min(xs)
    hgt_mm = max(ys) - min(ys)
    len_mm = max(zs) - min(zs)
    print(
        f"Exact STL Bounds (mm): X=[{min(xs):.2f}, {max(xs):.2f}] ({wid_mm:.2f}) | "
        f"Y=[{min(ys):.2f}, {max(ys):.2f}] ({hgt_mm:.2f}) | "
        f"Z=[{min(zs):.2f}, {max(zs):.2f}] ({len_mm:.2f}) | Triangles={tri_count}"
    )
    if not (118.0 <= len_mm <= 125.0):
        raise RuntimeError(f"Length {len_mm:.2f} mm outside [118, 125] mm.")
    if not (60.0 <= wid_mm <= 72.0):
        raise RuntimeError(f"Width {wid_mm:.2f} mm outside [60, 72] mm.")
    if not (73.0 <= hgt_mm <= 79.0):
        raise RuntimeError(f"Height {hgt_mm:.2f} mm outside [73, 79] mm.")

    print("BUILD_SUCCESS")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception:
        traceback.print_exc(file=sys.stdout)
        sys.stdout.flush()
        sys.exit(1)
