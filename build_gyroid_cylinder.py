"""Parametric 3D Sheet-Gyroid TPMS Cylinder generator & SOLIDWORKS 2026 Mesh BREP importer."""

import os
import sys
import traceback
import numpy as np
from skimage.measure import marching_cubes
import trimesh
import pythoncom
import win32com.client


OUT_DIR = os.environ.get("SW_OUT_DIR", os.path.dirname(os.path.abspath(__file__)))
BASENAME = "Gyroid_Cylinder_D50_H100_V5600"

# Geometry & target volume parameters (mm, mm^3)
DIAM_MM = 50.0
RADIUS_MM = DIAM_MM / 2.0
HEIGHT_MM = 100.0
CELL_L_MM = 50.0
TARGET_VOL_MM3 = 5600.0
GRID_DX_MM = 1.5

# SOLIDWORKS constants (swconst.tlb)
SW_MM = 0
SW_DOC_PART = 1
SW_OPEN_SILENT = 1
SW_DISPLAY_PLANES = 5
SW_IMPORT_MODEL_TYPE = 208
SW_IMPORT_SOLID = 2
SW_IMPORT_UNITS = 210
SW_IMPORT_AS_PS_MESH = 679
SW_IMPORT_SEGMENTED = 682
SW_THIS_CONFIG = 1

MAT_METALLIC_BLUE_GREY = [0.46, 0.56, 0.68, 0.45, 0.78, 0.75, 0.70, 0.0, 0.0]


def vr8(seq):
    return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(x) for x in seq])


def gyroid_val_grad(pts: np.ndarray, cell_l: float):
    """Evaluate Gyroid G(x,y,z) and exact analytical gradient grad(G)."""
    k = 2.0 * np.pi / cell_l
    x, y, z = pts[:, 0], pts[:, 1], pts[:, 2]
    sx, cx = np.sin(k * x), np.cos(k * x)
    sy, cy = np.sin(k * y), np.cos(k * y)
    sz, cz = np.sin(k * z), np.cos(k * z)
    g = sx * cy + sy * cz + sz * cx
    gx = k * (cx * cy - sz * sx)
    gy = k * (-sx * sy + cy * cz)
    gz = k * (-sy * sz + cz * cx)
    return g, np.stack([gx, gy, gz], axis=1)


def clip_mesh_by_sdf(verts: np.ndarray, faces: np.ndarray, sdf_fn, snap_eps: float = 0.10):
    """Exact per-triangle clipping keeping region where sdf(p) <= 0, snapping near-zero vertices."""
    verts = verts.copy()
    s = sdf_fn(verts)
    s[np.abs(s) < snap_eps] = 0.0
    new_verts = list(verts)
    edge_cache = {}

    def get_interp(i: int, j: int) -> int:
        key = (i, j) if i < j else (j, i)
        if key in edge_cache:
            return edge_cache[key]
        si, sj = float(s[i]), float(s[j])
        t = si / (si - sj)
        p = verts[i] + t * (verts[j] - verts[i])
        idx = len(new_verts)
        new_verts.append(p)
        edge_cache[key] = idx
        return idx

    out_faces = []
    for f in faces:
        i0, i1, i2 = int(f[0]), int(f[1]), int(f[2])
        inside = [i for i in (i0, i1, i2) if s[i] <= 0.0]
        if len(inside) == 3:
            out_faces.append([i0, i1, i2])
        elif len(inside) == 0:
            continue
        elif len(inside) == 1:
            a = inside[0]
            if s[a] == 0.0:
                continue
            b, c = (i1, i2) if a == i0 else ((i2, i0) if a == i1 else (i0, i1))
            out_faces.append([a, get_interp(a, b), get_interp(a, c)])
        else:
            outside = [i for i in (i0, i1, i2) if s[i] > 0.0][0]
            a, b, c = (i1, i2, i0) if outside == i0 else ((i2, i0, i1) if outside == i1 else (i0, i1, i2))
            if s[a] == 0.0 and s[b] == 0.0:
                continue
            elif s[a] == 0.0:
                out_faces.append([a, b, get_interp(b, c)])
            elif s[b] == 0.0:
                out_faces.append([a, b, get_interp(a, c)])
            else:
                ac, bc = get_interp(a, c), get_interp(b, c)
                out_faces.append([a, b, bc])
                out_faces.append([a, bc, ac])

    return np.asarray(new_verts, dtype=np.float64), np.asarray(out_faces, dtype=np.int64)


def generate_gyroid_stl(stl_path: str):
    """Build exact watertight Sheet-Gyroid cylinder mesh hitting TARGET_VOL_MM3 and export STL."""
    r, h, l_cell, dx = RADIUS_MM, HEIGHT_MM, CELL_L_MM, GRID_DX_MM
    x = np.arange(-r - 2.0 + 0.037, r + 2.0 + dx, dx)
    y = np.arange(-r - 2.0 + 0.053, r + 2.0 + dx, dx)
    z = np.arange(-2.0 + 0.071, h + 2.0 + dx, dx)
    xg, yg, zg = np.meshgrid(x, y, z, indexing="ij")
    k = 2.0 * np.pi / l_cell
    g_grid = (
        np.sin(k * xg) * np.cos(k * yg)
        + np.sin(k * yg) * np.cos(k * zg)
        + np.sin(k * zg) * np.cos(k * xg)
    )

    verts, faces, _, _ = marching_cubes(g_grid, level=0.0, spacing=(dx, dx, dx))
    verts = verts + np.array([x[0], y[0], z[0]], dtype=np.float64)

    # 4 rounds of tangential Laplacian smoothing + Newton projection onto G=0 BEFORE clipping
    m_tmp = trimesh.Trimesh(vertices=verts, faces=faces, process=True)
    verts = np.asarray(m_tmp.vertices, dtype=np.float64)
    faces = np.asarray(m_tmp.faces, dtype=np.int64)
    adj_e = m_tmp.edges_unique
    deg = np.bincount(np.concatenate([adj_e[:, 0], adj_e[:, 1]]), minlength=len(verts)).astype(np.float64)
    for _ in range(4):
        avg = np.zeros_like(verts)
        np.add.at(avg, adj_e[:, 0], verts[adj_e[:, 1]])
        np.add.at(avg, adj_e[:, 1], verts[adj_e[:, 0]])
        avg /= np.maximum(deg[:, None], 1.0)
        verts = 0.65 * verts + 0.35 * avg
        for _ in range(2):
            gv, grad = gyroid_val_grad(verts, l_cell)
            gn2 = np.sum(grad * grad, axis=1, keepdims=True) + 1e-12
            verts = verts - (gv[:, None] / gn2) * grad

    # Exact analytical clipping to z in [0, H] and r <= R
    verts, faces = clip_mesh_by_sdf(verts, faces, lambda p: -p[:, 2])
    verts, faces = clip_mesh_by_sdf(verts, faces, lambda p: p[:, 2] - h)
    verts, faces = clip_mesh_by_sdf(verts, faces, lambda p: np.sqrt(p[:, 0] ** 2 + p[:, 1] ** 2) - r)

    m_surf = trimesh.Trimesh(vertices=verts, faces=faces, process=True)
    m_surf = max(m_surf.split(only_watertight=False), key=lambda p: p.area)
    m_surf.fix_normals()

    v = np.asarray(m_surf.vertices, dtype=np.float64)
    f = np.asarray(m_surf.faces, dtype=np.int64)
    _, grad = gyroid_val_grad(v, l_cell)
    n_ana = grad / (np.linalg.norm(grad, axis=1, keepdims=True) + 1e-12)
    if np.mean(np.sum(n_ana * m_surf.vertex_normals, axis=1)) < 0.0:
        n_ana = -n_ana

    edges = np.vstack([f[:, [0, 1]], f[:, [1, 2]], f[:, [2, 0]]])
    sorted_e = np.sort(edges, axis=1)
    _, idx, counts = np.unique(sorted_e, axis=0, return_index=True, return_counts=True)
    bnd_edges = edges[idx[counts == 1]]

    n_v = len(v)
    a, b = bnd_edges[:, 0], bnd_edges[:, 1]
    f_all = np.vstack([
        f,
        f[:, ::-1] + n_v,
        np.column_stack([b, a, a + n_v]),
        np.column_stack([b, a + n_v, b + n_v]),
    ])

    def build_solid(w: float) -> trimesh.Trimesh:
        vp = v + (0.5 * w) * n_ana
        vm = v - (0.5 * w) * n_ana
        v_all = np.vstack([vp, vm])
        # Pure positive affine rescale to D=50.000 mm, H=100.000 mm (zero clamping/folding)
        r_max_cur = np.max(np.hypot(v_all[:, 0], v_all[:, 1]))
        v_all[:, 0] *= r / r_max_cur
        v_all[:, 1] *= r / r_max_cur
        zmin, zmax = v_all[:, 2].min(), v_all[:, 2].max()
        v_all[:, 2] = (v_all[:, 2] - zmin) * (h / (zmax - zmin))
        ms = trimesh.Trimesh(vertices=v_all, faces=f_all, process=False)
        if ms.volume < 0.0:
            ms.invert()
        return ms

    lo, hi = 0.05, 2.0
    for _ in range(32):
        mid = 0.5 * (lo + hi)
        if build_solid(mid).volume < TARGET_VOL_MM3:
            lo = mid
        else:
            hi = mid

    w_opt = 0.5 * (lo + hi)
    ms = build_solid(w_opt)
    bb = ms.bounds
    dx_b = float(bb[1, 0] - bb[0, 0])
    dy_b = float(bb[1, 1] - bb[0, 1])
    hz_b = float(bb[1, 2] - bb[0, 2])
    r_max = float(np.hypot(ms.vertices[:, 0], ms.vertices[:, 1]).max())
    edge_lens = np.linalg.norm(
        ms.vertices[ms.edges_unique[:, 0]] - ms.vertices[ms.edges_unique[:, 1]], axis=1
    )
    min_edge = float(edge_lens.min())
    min_area = float(ms.area_faces.min())
    comps = len(ms.split())

    assert ms.is_watertight, "Generated mesh is not watertight."
    assert ms.is_volume, "Generated mesh is not a valid positive volume."
    assert comps == 1, f"Expected 1 connected solid component, got {comps}."
    assert abs(ms.volume - TARGET_VOL_MM3) <= 0.1, f"Mesh volume {ms.volume:.3f} != {TARGET_VOL_MM3}."
    assert min_area > 1e-4, f"Degenerate triangle area detected: {min_area}"
    assert min_edge > 0.01, f"Degenerate short edge detected: {min_edge}"
    assert 24.99 <= r_max <= 25.01, f"Max radius out of tolerance: {r_max:.4f}"
    assert 99.95 <= hz_b <= 100.05, f"Height out of tolerance: {hz_b:.3f}"

    ms.export(stl_path, file_type="stl")
    print(
        f"Mesh OK: w={w_opt:.4f} mm | vol={ms.volume:.3f} mm^3 | area={ms.area:.2f} mm^2 | "
        f"tris={len(ms.faces)} | comps={comps} | min_edge={min_edge:.4f} mm | "
        f"min_area={min_area:.4e} mm^2 | r_max={r_max:.3f} mm | bounds={dx_b:.3f}x{dy_b:.3f}x{hz_b:.3f} mm"
    )
    print(f"Exported STL: {stl_path} ({os.path.getsize(stl_path)} bytes)")
    return w_opt, ms.volume


def import_into_solidworks(stl_path: str, sldprt_path: str):
    """Import STL into SOLIDWORKS 2026 as Mesh BREP Solid Body, verify Mass Properties, save SLDPRT."""
    sw = win32com.client.GetActiveObject("SldWorks.Application")
    print(f"Connected to SOLIDWORKS {sw.RevisionNumber}")

    for name in (f"{BASENAME}.SLDPRT", f"{BASENAME}.STL"):
        try:
            sw.CloseDoc(name)
        except Exception:
            pass

    prev_model_type = sw.GetUserPreferenceIntegerValue(SW_IMPORT_MODEL_TYPE)
    prev_units = sw.GetUserPreferenceIntegerValue(SW_IMPORT_UNITS)
    prev_ps_mesh = sw.GetUserPreferenceToggle(SW_IMPORT_AS_PS_MESH)
    prev_segmented = sw.GetUserPreferenceToggle(SW_IMPORT_SEGMENTED)

    null_disp = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)
    byref_err = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    byref_warn = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)

    model = None
    try:
        sw.SetUserPreferenceIntegerValue(SW_IMPORT_MODEL_TYPE, SW_IMPORT_SOLID)
        sw.SetUserPreferenceIntegerValue(SW_IMPORT_UNITS, SW_MM)
        sw.SetUserPreferenceToggle(SW_IMPORT_AS_PS_MESH, True)
        sw.SetUserPreferenceToggle(SW_IMPORT_SEGMENTED, False)

        model = sw.LoadFile4(stl_path, "", null_disp, byref_err)
        if model is None:
            print(f"LoadFile4 returned None (err={byref_err.value}); trying OpenDoc6 fallback...")
            model = sw.OpenDoc6(stl_path, SW_DOC_PART, SW_OPEN_SILENT, "", byref_err, byref_warn)
    finally:
        sw.SetUserPreferenceIntegerValue(SW_IMPORT_MODEL_TYPE, prev_model_type)
        sw.SetUserPreferenceIntegerValue(SW_IMPORT_UNITS, prev_units)
        sw.SetUserPreferenceToggle(SW_IMPORT_AS_PS_MESH, prev_ps_mesh)
        sw.SetUserPreferenceToggle(SW_IMPORT_SEGMENTED, prev_segmented)

    if model is None:
        raise RuntimeError(f"Failed to import {stl_path} into SOLIDWORKS (err={byref_err.value}).")

    # Best-effort material & metallic blue-grey appearance
    try:
        model.SetMaterialPropertyName2("", "solidworks materials.sldmat", "ABS")
    except Exception as exc:
        print(f"Material note: {exc}")

    try:
        empty_cfg = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_BSTR, [""])
        model.Extension.SetMaterialPropertyValues(vr8(MAT_METALLIC_BLUE_GREY), SW_THIS_CONFIG, empty_cfg)
    except Exception:
        try:
            for body in model.GetBodies2(0, True):
                body.MaterialPropertyValues2 = vr8(MAT_METALLIC_BLUE_GREY)
        except Exception as exc:
            print(f"Appearance note: {exc}")

    try:
        model.SetUserPreferenceToggle(SW_DISPLAY_PLANES, False)
    except Exception:
        pass

    model.ClearSelection2(True)
    model.ForceRebuild3(False)
    model.ShowNamedView2("*Isometric", 7)
    model.ViewZoomtofit2()

    solids = model.GetBodies2(0, True) or []
    surfs = model.GetBodies2(1, True) or []
    print(f"SOLIDWORKS Bodies: Solids={len(solids)} | Surfaces={len(surfs)}")
    if len(solids) != 1 or len(surfs) != 0:
        raise RuntimeError(
            f"Expected 1 solid body and 0 surface bodies, got Solids={len(solids)}, Surfaces={len(surfs)}."
        )

    box = model.GetPartBox(True)
    dx_sw = (box[3] - box[0]) * 1000.0
    dy_sw = (box[4] - box[1]) * 1000.0
    hz_sw = (box[5] - box[2]) * 1000.0
    print(f"SOLIDWORKS PartBox (mm): Dx={dx_sw:.3f} | Dy={dy_sw:.3f} | Hz={hz_sw:.3f}")

    mp = model.GetMassProperties
    if mp is not None:
        sw_vol_mm3 = float(mp[3]) * 1e9
        sw_area_mm2 = float(mp[4]) * 1e6
        sw_mass_g = float(mp[5]) * 1000.0
    else:
        mp_obj = model.Extension.CreateMassProperty2
        sw_vol_mm3 = float(mp_obj.Volume) * 1e9
        sw_area_mm2 = float(mp_obj.SurfaceArea) * 1e6
        sw_mass_g = float(mp_obj.Mass) * 1000.0

    print(
        f"SOLIDWORKS MassProps: Volume={sw_vol_mm3:.2f} mm^3 | "
        f"Area={sw_area_mm2:.2f} mm^2 | Mass(ABS)={sw_mass_g:.3f} g"
    )
    if abs(sw_vol_mm3 - TARGET_VOL_MM3) > 5.0:
        raise RuntimeError(
            f"SOLIDWORKS volume {sw_vol_mm3:.2f} mm^3 differs from target {TARGET_VOL_MM3} mm^3 by > 5 mm^3."
        )

    rc = model.SaveAs3(sldprt_path, 0, 1)
    if rc != 0:
        raise RuntimeError(f"SaveAs3 failed for {sldprt_path} with code {rc}")
    sz = os.path.getsize(sldprt_path)
    if sz <= 51200:
        raise RuntimeError(f"Saved SLDPRT unexpectedly small ({sz} bytes).")
    print(f"Saved SLDPRT: {sldprt_path} ({sz} bytes)")


def main() -> int:
    os.makedirs(OUT_DIR, exist_ok=True)
    stl_path = os.path.join(OUT_DIR, f"{BASENAME}.STL")
    sldprt_path = os.path.join(OUT_DIR, f"{BASENAME}.SLDPRT")

    generate_gyroid_stl(stl_path)
    import_into_solidworks(stl_path, sldprt_path)
    print("BUILD_SUCCESS")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception:
        traceback.print_exc(file=sys.stdout)
        sys.stdout.flush()
        sys.exit(1)
