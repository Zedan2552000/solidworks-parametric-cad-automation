(vl-load-com)

(defun c:DrawFlange2D ( / acad doc ms layers ltypes
                          make-layer add-line add-circle add-arc add-lwpoly add-hatch add-txt add-dim-lin add-dim-dia
                          deg2rad ang cx cy r_pcd bx by p1 p2 p3 p4 d1 d2 d3 d4 d5)

  (setq acad   (vlax-get-acad-object)
        doc    (vla-get-ActiveDocument acad)
        ms     (vla-get-ModelSpace doc)
        layers (vla-get-Layers doc)
        ltypes (vla-get-Linetypes doc))

  ;; Safely load ISO linetypes
  (vl-catch-all-apply 'vla-Load (list ltypes "CENTER" "acadiso.lin"))
  (vl-catch-all-apply 'vla-Load (list ltypes "HIDDEN" "acadiso.lin"))
  (setvar "LTSCALE" 8.0)

  (defun deg2rad (d) (* pi (/ d 180.0)))

  (defun make-layer (name col ltype lw / lay)
    (setq lay (vl-catch-all-apply 'vla-Add (list layers name)))
    (if (not (vl-catch-all-error-p lay))
      (progn
        (vla-put-Color lay col)
        (if (not (vl-catch-all-error-p (vl-catch-all-apply 'vla-Item (list ltypes ltype))))
          (vla-put-Linetype lay ltype)
        )
        (vla-put-Lineweight lay lw)
      )
    )
  )

  ;; Create Engineering Layers (Lineweights in 1/100 mm: 50=0.50mm, 35=0.35mm, 18=0.18mm, 15=0.15mm)
  (make-layer "OUTLINE"     7 "Continuous" 50)
  (make-layer "CENTER"      1 "CENTER"     18)
  (make-layer "HIDDEN"      3 "HIDDEN"     25)
  (make-layer "HATCH"       8 "Continuous" 15)
  (make-layer "DIM"         4 "Continuous" 18)
  (make-layer "TITLE_BLOCK" 2 "Continuous" 35)

  (defun add-line (x1 y1 x2 y2 lay / obj)
    (setq obj (vla-AddLine ms (vlax-3d-point x1 y1 0.0) (vlax-3d-point x2 y2 0.0)))
    (vla-put-Layer obj lay)
    obj
  )

  (defun add-circle (x y r lay / obj)
    (setq obj (vla-AddCircle ms (vlax-3d-point x y 0.0) r))
    (vla-put-Layer obj lay)
    obj
  )

  (defun add-arc (x y r a1 a2 lay / obj)
    (setq obj (vla-AddArc ms (vlax-3d-point x y 0.0) r (deg2rad a1) (deg2rad a2)))
    (vla-put-Layer obj lay)
    obj
  )

  (defun add-lwpoly (coords closed lay / arr poly)
    (setq arr (vlax-make-safearray vlax-vbDouble (cons 0 (1- (length coords)))))
    (vlax-safearray-fill arr coords)
    (setq poly (vla-AddLightWeightPolyline ms arr))
    (vla-put-Closed poly (if closed :vlax-true :vlax-false))
    (vla-put-Layer poly lay)
    poly
  )

  (defun add-hatch (polyObj / h loop)
    (setq h (vla-AddHatch ms 0 "ANSI31" :vlax-true))
    (vla-put-PatternScale h 1.25)
    (vla-put-Layer h "HATCH")
    (setq loop (vlax-make-safearray vlax-vbObject '(0 . 0)))
    (vlax-safearray-put-element loop 0 polyObj)
    (vla-AppendOuterLoop h loop)
    (vla-Evaluate h)
    h
  )

  (defun add-txt (txt x y hgt lay / obj)
    (setq obj (vla-AddText ms txt (vlax-3d-point x y 0.0) hgt))
    (vla-put-Layer obj lay)
    obj
  )

  ;; Configure Dimension System Variables
  (setvar "DIMTXT" 3.5)
  (setvar "DIMASZ" 3.0)
  (setvar "DIMDEC" 0)
  (setvar "DIMEXO" 1.5)
  (setvar "DIMEXE" 2.0)
  (setvar "DIMGAP" 1.2)

  (defun add-dim-lin (x1 y1 x2 y2 tx ty rot_deg / d)
    (setq d (vla-AddDimRotated ms (vlax-3d-point x1 y1 0.0) (vlax-3d-point x2 y2 0.0) (vlax-3d-point tx ty 0.0) (deg2rad rot_deg)))
    (vla-put-Layer d "DIM")
    d
  )

  (defun add-dim-dia (cx cy r ang_deg leader_len / rad px1 py1 px2 py2 d)
    (setq rad (deg2rad ang_deg)
          px1 (+ cx (* r (cos rad)))
          py1 (+ cy (* r (sin rad)))
          px2 (- cx (* r (cos rad)))
          py2 (- cy (* r (sin rad))))
    (setq d (vla-AddDimDiametric ms (vlax-3d-point px1 py1 0.0) (vlax-3d-point px2 py2 0.0) leader_len))
    (vla-put-Layer d "DIM")
    d
  )

  ;; ==========================================================
  ;; 1. ISO A3 SHEET FRAME & TITLE BLOCK (420 x 297 mm)
  ;; ==========================================================
  (add-lwpoly '(0.0 0.0  420.0 0.0  420.0 297.0  0.0 297.0) T "TITLE_BLOCK")
  (add-lwpoly '(10.0 10.0  410.0 10.0  410.0 287.0  10.0 287.0) T "TITLE_BLOCK")

  ;; Title Block Box (225,10) -> (410,50)
  (add-lwpoly '(225.0 10.0  410.0 10.0  410.0 50.0  225.0 50.0) T "TITLE_BLOCK")
  (add-line 225.0 38.0 410.0 38.0 "TITLE_BLOCK")
  (add-line 225.0 24.0 410.0 24.0 "TITLE_BLOCK")
  (add-line 325.0 10.0 325.0 24.0 "TITLE_BLOCK")

  (add-txt "BUC - FACULTY OF ENGINEERING | MEC 431 FLUID POWER" 230.0 42.0 3.3 "TITLE_BLOCK")
  (add-txt "HYDRAULIC PUMP MOUNTING FLANGE (2D + SECTION A-A)"  230.0 29.0 3.4 "OUTLINE")
  (add-txt "DRAWN: NOVA x ENG. ZEDAN"                           230.0 15.0 3.0 "DIM")
  (add-txt "SCALE 1:1 | UNITS: MM"                              330.0 15.0 3.0 "DIM")

  ;; ==========================================================
  ;; 2. TOP VIEW (Centered at cx=125, cy=165)
  ;; ==========================================================
  (setq cx 125.0 cy 165.0 r_pcd 65.0)

  ;; Outer Flange Ø170 (R=85) & Hub Boss Ø96 (R=48)
  (add-circle cx cy 85.0 "OUTLINE")
  (add-circle cx cy 48.0 "OUTLINE")

  ;; Central Shaft Bore Ø50 (R=25) with 14x5 Keyway (exact 7-24-25 triangle!)
  ;; atan2(24, -7) = 106.2602047 deg, atan2(24, 7) = 73.7397953 deg
  (add-arc cx cy 25.0 106.2602047 73.7397953 "OUTLINE")
  (add-lwpoly (list (- cx 7.0) (+ cy 24.0)
                    (- cx 7.0) (+ cy 29.0)
                    (+ cx 7.0) (+ cy 29.0)
                    (+ cx 7.0) (+ cy 24.0)) nil "OUTLINE")

  ;; 6x Bolt Holes (Ø16 Thru + Ø26 Counterbore) on Ø130 PCD (angles 30, 90, 150, 210, 270, 330 -> top/bottom at 90 & 270!)
  (foreach a '(30.0 90.0 150.0 210.0 270.0 330.0)
    (setq bx (+ cx (* r_pcd (cos (deg2rad a))))
          by (+ cy (* r_pcd (sin (deg2rad a)))))
    (add-circle bx by 8.0  "OUTLINE")
    (add-circle bx by 13.0 "OUTLINE")
    ;; Radial center tick
    (add-line (+ cx (* (- r_pcd 17.0) (cos (deg2rad a))))
              (+ cy (* (- r_pcd 17.0) (sin (deg2rad a))))
              (+ cx (* (+ r_pcd 17.0) (cos (deg2rad a))))
              (+ cy (* (+ r_pcd 17.0) (sin (deg2rad a))))
              "CENTER")
  )

  ;; Main Centerlines & Bolt Circle PCD
  (add-circle cx cy r_pcd "CENTER")
  (add-line (- cx 95.0) cy (+ cx 95.0) cy "CENTER")
  (add-line cx (- cy 95.0) cx (+ cy 95.0) "CENTER")

  ;; Cutting Plane Line A-A (Vertical through x=125)
  (add-txt "A" (- cx 10.0) (+ cy 96.0) 5.0 "TITLE_BLOCK")
  (add-txt "A" (- cx 10.0) (- cy 101.0) 5.0 "TITLE_BLOCK")
  (add-txt "FRONT VIEW" (- cx 22.0) 60.0 4.2 "TITLE_BLOCK")

  ;; ==========================================================
  ;; 3. SECTION VIEW A-A (x from 285 to 331, centered at y=165)
  ;; ==========================================================
  ;; 4 Closed Section Loops + ANSI31 Hatching
  ;; Loop 1: Bottom outer rim (y=80..92, with c'bore step at x=299..307, y=87)
  (setq p1 (add-lwpoly '(285.0 80.0  307.0 80.0  307.0 87.0  299.0 87.0  299.0 92.0  285.0 92.0) T "OUTLINE"))
  ;; Loop 2: Bottom web + hub (y=108..140)
  (setq p2 (add-lwpoly '(285.0 108.0  299.0 108.0  299.0 113.0  307.0 113.0  307.0 117.0  331.0 117.0  331.0 140.0  285.0 140.0) T "OUTLINE"))
  ;; Loop 3: Top web + hub above keyway (y=194..222)
  (setq p3 (add-lwpoly '(285.0 194.0  331.0 194.0  331.0 213.0  307.0 213.0  307.0 217.0  299.0 217.0  299.0 222.0  285.0 222.0) T "OUTLINE"))
  ;; Loop 4: Top outer rim (y=238..250)
  (setq p4 (add-lwpoly '(285.0 238.0  299.0 238.0  299.0 243.0  307.0 243.0  307.0 250.0  285.0 250.0) T "OUTLINE"))

  (add-hatch p1)
  (add-hatch p2)
  (add-hatch p3)
  (add-hatch p4)

  ;; Connecting back/front vertical edges across bores & holes in Section A-A
  (add-line 285.0 92.0  285.0 108.0 "OUTLINE")
  (add-line 299.0 92.0  299.0 108.0 "OUTLINE")
  (add-line 307.0 87.0  307.0 113.0 "OUTLINE")
  (add-line 285.0 140.0 285.0 194.0 "OUTLINE")
  (add-line 331.0 140.0 331.0 194.0 "OUTLINE")
  ;; Keyway bottom edge visible inside bore at y = 165 + 24 = 189
  (add-line 285.0 189.0 331.0 189.0 "OUTLINE")
  (add-line 285.0 222.0 285.0 238.0 "OUTLINE")
  (add-line 299.0 222.0 299.0 238.0 "OUTLINE")
  (add-line 307.0 217.0 307.0 243.0 "OUTLINE")

  ;; Section View Centerlines
  (add-line 275.0 165.0 342.0 165.0 "CENTER")
  (add-line 278.0 230.0 314.0 230.0 "CENTER")
  (add-line 278.0 100.0 314.0 100.0 "CENTER")

  (add-txt "SECTION A-A" 283.0 60.0 4.2 "TITLE_BLOCK")

  ;; ==========================================================
  ;; 4. ENGINEERING DIMENSIONS
  ;; ==========================================================
  (add-dim-dia cx cy 85.0 135.0 18.0)   ;; Ø170 Outer Diameter
  (add-dim-dia cx cy 65.0 45.0  28.0)   ;; Ø130 PCD
  (add-dim-lin 285.0 250.0 307.0 250.0 296.0 262.0 0.0)   ;; 22mm Plate Thickness
  (add-dim-lin 285.0 250.0 331.0 250.0 308.0 274.0 0.0)   ;; 46mm Total Length
  (add-dim-lin 331.0 117.0 331.0 213.0 352.0 165.0 90.0)  ;; 96mm Hub Dia
  (add-dim-lin 331.0 140.0 331.0 190.0 341.0 165.0 90.0)  ;; 50mm Bore Dia

  (vla-Regen doc acAllViewports)
  (princ "\n[NOVA] 2D Mechanical Flange Drawing generated successfully!\n")
  (princ)
)

(c:DrawFlange2D)
