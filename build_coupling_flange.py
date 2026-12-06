"""Parametric DIN Stepped Shaft/Hydraulic Coupling Flange builder for SOLIDWORKS 2026."""

import math
import os
import sys
import traceback
import pythoncom
import win32com.client


OUT_DIR = os.environ.get("SW_OUT_DIR", os.path.dirname(os.path.abspath(__file__)))
FALLBACK_TEMPLATE = r"C:\ProgramData\SOLIDWORKS\SOLIDWORKS 2026\templates\Part.PRTDOT"

# Geometry parameters (in millimeters, converted to meters for SOLIDWORKS COM API)
FLANGE_DIAM_MM = 110.0
FLANGE_THICK_MM = 14.0
HUB_DIAM_MM = 56.0
HUB_HEIGHT_MM = 42.0
BORE_DIAM_MM = 30.0
PCD_DIAM_MM = 82.0
BOLT_HOLE_DIAM_MM = 11.0
KEYWAY_WIDTH_MM = 8.0
KEYWAY_DEPTH_MM = 3.3  # DIN 6885-A for 30 mm shaft (b=8 mm, t2=3.3 mm)
CHAMFER_SIZE_MM = 2.0


def mm(val_mm: float) -> float:
    """Convert millimeters to SOLIDWORKS internal meters."""
    return val_mm / 1000.0


def unwrap(attr):
    """Handle win32com dynamic dispatch values that may be properties or callables."""
    return attr() if callable(attr) else attr


def create_sketch_on_front_plane(model, null_disp, draw_fn):
    """Select Front Plane, open sketch with AddToDB enabled, run draw_fn, close, and select sketch."""
    ext = model.Extension
    sm = model.SketchManager
    model.ClearSelection2(True)

    if not ext.SelectByID2("Front Plane", "PLANE", 0.0, 0.0, 0.0, False, 0, null_disp, 0):
        raise RuntimeError("Failed to select 'Front Plane'.")

    sm.AddToDB = True
    sm.DisplayWhenAdded = False
    try:
        sm.InsertSketch(True)
        draw_fn(sm)
        sm.InsertSketch(True)
    finally:
        sm.AddToDB = False
        sm.DisplayWhenAdded = True

    sketch_feat = model.FeatureByPositionReverse(0)
    if sketch_feat is None:
        raise RuntimeError("Failed to retrieve newly created sketch feature.")
    if not sketch_feat.Select2(False, 0):
        raise RuntimeError(f"Failed to re-select sketch '{unwrap(sketch_feat.Name)}'.")
    return sketch_feat


def extrude_blind(fm, depth_m: float, merge: bool = True):
    """Run a single-ended blind boss extrusion."""
    feat = fm.FeatureExtrusion2(
        True,   # Sd: single-ended
        False,  # Flip
        False,  # Dir
        0,      # T1: swEndCondBlind
        0,      # T2: swEndCondBlind
        depth_m,
        0.0,    # D2
        False, False,  # Dchk1, Dchk2
        False, False,  # Ddir1, Ddir2
        0.0, 0.0,      # Dang1, Dang2
        False, False,  # OffsetReverse1, OffsetReverse2
        False, False,  # TranslateSurface1, TranslateSurface2
        merge,  # Merge
        True,   # UseFeatScope
        True,   # UseAutoSelect
        0,      # T0: swStartSketchPlane
        0.0,    # StartOffset
        False,  # FlipStartOffset
    )
    if feat is None:
        raise RuntimeError(f"FeatureExtrusion2 returned None for depth={depth_m} m.")
    return feat


def cut_through_all_both(fm):
    """Run a double-ended Through All cut extrusion."""
    feat = fm.FeatureCut4(
        False,  # Sd: double-ended
        False,  # Flip
        False,  # Dir
        1,      # T1: swEndCondThroughAll
        1,      # T2: swEndCondThroughAll
        0.0, 0.0,      # D1, D2
        False, False,  # Dchk1, Dchk2
        False, False,  # Ddir1, Ddir2
        0.0, 0.0,      # Dang1, Dang2
        False, False,  # OffsetReverse1, OffsetReverse2
        False, False,  # TranslateSurface1, TranslateSurface2
        False,  # NormalCut
        True,   # UseFeatScope
        True,   # UseAutoSelect
        False,  # AssemblyFeatureScope
        False,  # AutoSelectComponents
        False,  # PropagateFeatureToParts
        0,      # T0: swStartSketchPlane
        0.0,    # StartOffset
        False,  # FlipStartOffset
        False,  # OptimizeGeometry
    )
    if feat is None:
        raise RuntimeError("FeatureCut4 returned None.")
    return feat


def main() -> int:
    os.makedirs(OUT_DIR, exist_ok=True)
    null_disp = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

    sw = win32com.client.GetActiveObject("SldWorks.Application")
    print(f"Connected to SOLIDWORKS {unwrap(sw.RevisionNumber)}")

    template = unwrap(sw.GetUserPreferenceStringValue(8))
    if not template or not os.path.exists(template):
        template = FALLBACK_TEMPLATE
    if not os.path.exists(template):
        raise FileNotFoundError(f"Part template not found: {template}")

    model = sw.NewDocument(template, 0, 0.0, 0.0)
    if model is None:
        raise RuntimeError("sw.NewDocument returned None.")

    # Close any previously open copy of the target part so re-runs overwrite cleanly
    try:
        sw.CloseDoc("Hydraulic_Coupling_Flange_DIN.SLDPRT")
    except Exception:
        pass

    fm = model.FeatureManager
    ext = model.Extension

    # 1. Outer Flange (Ø110 mm, 14 mm thick)
    create_sketch_on_front_plane(
        model,
        null_disp,
        lambda sm: sm.CreateCircleByRadius(0.0, 0.0, 0.0, mm(FLANGE_DIAM_MM / 2.0)),
    )
    extrude_blind(fm, mm(FLANGE_THICK_MM), merge=True)

    # 2. Stepped Central Hub (Ø56 mm, 42 mm total height)
    create_sketch_on_front_plane(
        model,
        null_disp,
        lambda sm: sm.CreateCircleByRadius(0.0, 0.0, 0.0, mm(HUB_DIAM_MM / 2.0)),
    )
    extrude_blind(fm, mm(HUB_HEIGHT_MM), merge=True)

    # 3. Central Shaft Bore (Ø30 mm) + 4x M10 Clearance Bolt Holes (Ø11 mm on Ø82 mm PCD)
    def draw_bores(sm):
        sm.CreateCircleByRadius(0.0, 0.0, 0.0, mm(BORE_DIAM_MM / 2.0))
        pcd_r = mm(PCD_DIAM_MM / 2.0)
        bolt_r = mm(BOLT_HOLE_DIAM_MM / 2.0)
        for deg in (45.0, 135.0, 225.0, 315.0):
            rad = math.radians(deg)
            sm.CreateCircleByRadius(pcd_r * math.cos(rad), pcd_r * math.sin(rad), 0.0, bolt_r)

    create_sketch_on_front_plane(model, null_disp, draw_bores)
    cut_through_all_both(fm)

    # 4. DIN 6885 Keyway (8 mm wide, 3.3 mm radial depth above Ø30 mm bore)
    half_w = mm(KEYWAY_WIDTH_MM / 2.0)
    top_y = mm((BORE_DIAM_MM / 2.0) + KEYWAY_DEPTH_MM)
    create_sketch_on_front_plane(
        model,
        null_disp,
        lambda sm: sm.CreateCornerRectangle(-half_w, 0.0, 0.0, half_w, top_y, 0.0),
    )
    cut_through_all_both(fm)

    # 5. Optional 3D Hub Top Chamfer (2 mm x 45 deg)
    model.ClearSelection2(True)
    box = model.GetPartBox(True)
    z_hub = box[5] if abs(box[5]) >= abs(box[2]) else box[2]
    hub_r = mm(HUB_DIAM_MM / 2.0)
    chamfer_applied = False
    if ext.SelectByID2("", "EDGE", hub_r, 0.0, z_hub, False, 1, null_disp, 0):
        chamfer_feat = fm.InsertFeatureChamfer(
            4, 1, mm(CHAMFER_SIZE_MM), math.pi / 4.0, 0.0, 0.0, 0.0, 0.0
        )
        chamfer_applied = chamfer_feat is not None
    print(f"Hub top chamfer (2 mm x 45 deg) applied: {chamfer_applied}")

    # 6. Best-effort material assignment (AISI 304)
    material_set = False
    try:
        model.SetMaterialPropertyName2("", "solidworks materials.sldmat", "AISI 304")
        material_set = True
    except Exception as exc:
        print(f"Material assignment skipped: {exc}")
    print(f"Material AISI 304 applied: {material_set}")

    # 7. Rebuild and set clean isometric presentation
    model.ClearSelection2(True)
    model.ForceRebuild3(False)
    model.ShowNamedView2("*Isometric", 7)
    model.ViewZoomtofit2()

    # 8. Verify mass properties
    mp = unwrap(model.GetMassProperties)
    if mp is None:
        mp_obj = unwrap(ext.CreateMassProperty2)
        unwrap(mp_obj.Recalculate)
        vol_m3 = float(unwrap(mp_obj.Volume))
        area_m2 = float(unwrap(mp_obj.SurfaceArea))
        mass_kg = float(unwrap(mp_obj.Mass))
    else:
        vol_m3 = float(mp[3])
        area_m2 = float(mp[4])
        mass_kg = float(mp[5])

    vol_cm3 = vol_m3 * 1e6
    area_cm2 = area_m2 * 1e4
    print(f"Volume: {vol_cm3:.3f} cm^3 | Surface Area: {area_cm2:.3f} cm^2 | Mass: {mass_kg:.4f} kg")
    if not (164.0 <= vol_cm3 <= 167.0):
        raise RuntimeError(f"Volume {vol_cm3:.3f} cm^3 outside expected [164.0, 167.0] cm^3 range.")

    # 9. Export SLDPRT, STEP, STL
    exports = [
        os.path.join(OUT_DIR, "Hydraulic_Coupling_Flange_DIN.SLDPRT"),
        os.path.join(OUT_DIR, "Hydraulic_Coupling_Flange_DIN.STEP"),
        os.path.join(OUT_DIR, "Hydraulic_Coupling_Flange_DIN.STL"),
    ]
    for path in exports:
        rc = model.SaveAs3(path, 0, 1)
        if rc != 0:
            raise RuntimeError(f"SaveAs3 failed for {path} with error code {rc}")
        if not os.path.isfile(path) or os.path.getsize(path) <= 0:
            raise RuntimeError(f"Exported file missing or empty: {path}")
        print(f"Exported: {path} ({os.path.getsize(path)} bytes)")

    print("BUILD_SUCCESS")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception:
        traceback.print_exc(file=sys.stdout)
        sys.stdout.flush()
        sys.exit(1)
