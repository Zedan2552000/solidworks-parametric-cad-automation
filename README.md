# SolidWorks & AutoCAD Parametric CAD Automation

Programmatic 3D mechanical CAD generation via SolidWorks COM API (`SldWorks.Application`) plus an AutoCAD Visual LISP ISO flange generator, exported as native `.SLDPRT`, `.STEP`, and `.STL` artifacts (MIT License).

## Generators Included

| Script | Geometry Generated | Key Engineering Features |
|---|---|---|
| `build_gyroid_cylinder.py` | Solid TPMS Gyroid Cylindrical Lattice | 50 mm OD × 100 mm height implicit periodic cellular structure |
| `build_gyroid_shelled_cylinder.py` | Shelled Gyroid Lattice Cylinders (`models/Gyroid_Cylinder_Shell2mm_*.SLDPRT`) | Thin outer structural shell (`2 mm`) wrapping internal TPMS infill variants |
| `build_coupling_flange.py` | `Hydraulic_Coupling_Flange_DIN` | Parametric DIN hydraulic bolted coupling flange |
| `build_vertical_mouse.py` | `Vertical_Ergonomic_Mouse` | Lofted multi-section ergonomic enclosure shell |
| `autocad/draw_flange_2d.lsp` | 2D ISO Hydraulic Flange (`DrawFlange2D`) | AutoCAD Visual LISP command generating centerlines, PCD bolt circles, hatching, and GD&T dimensions |

## Usage

```powershell
pip install pywin32 numpy
# Launch SolidWorks, then run any generator (defaults to current folder or SW_OUT_DIR):
python build_gyroid_shelled_cylinder.py
```

In AutoCAD, load `autocad/draw_flange_2d.lsp` via `APPLOAD` and run `DRAWFLANGE2D`.

## License
[MIT](LICENSE) — Copyright (c) 2026 Mohamed Ahmed Zedan
