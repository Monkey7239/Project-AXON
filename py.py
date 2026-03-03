import win32com.client as wc
import time

def create_and_extrude_side_plate():
    try:
        # 1. Start or Connect to Inventor
        print("🔍 Connecting to Autodesk Inventor...")
        try:
            inv_app = wc.GetActiveObject("Inventor.Application")
        except:
            print("🚀 Launching Inventor 2026...")
            inv_app = wc.Dispatch("Inventor.Application")
        
        inv_app.Visible = True
        time.sleep(2) # Wait for UI to stabilize

        # 2. Create a New Part (.ipt)
        print("📄 Creating 'Side Plate' (EX-1)...")
        # 12290 = kPartDocumentObject
        part_doc = inv_app.Documents.Add(12290, inv_app.FileManager.GetTemplateFile(12290))
        comp_def = part_doc.ComponentDefinition
        tg = inv_app.TransientGeometry

        # 3. Create Sketch on XY Plane (Standard for 2D sheets)
        xy_plane = comp_def.WorkPlanes.Item(3)
        sketch = comp_def.Sketches.Add(xy_plane)
        lines = sketch.SketchLines

        # 4. Define Points (Units in Centimeters: 10mm = 1cm)
        # Based exactly on your Nanyang Polytechnic Side Plate drawing
        pts_data = [
            (0, 0),      # P1: Bottom Left
            (6, 0),      # P2: Bottom Right (60mm)
            (6, 3.5),    # P3: Mid Right (35mm height)
            (5, 3.5),    # P4: Step In ( (60-40)/2 = 10mm)
            (5, 8),      # P5: Top Right (80mm total height)
            (4, 8),      # P6: Top Notch Edge (40mm - 20mm slot / 2)
            (4, 5),      # P7: Slot Bottom (80mm - 30mm slot = 50mm)
            (2, 5),      # P8: Slot Across (20mm wide)
            (2, 8),      # P9: Slot Up
            (1, 8),      # P10: Top Left
            (1, 3.5),    # P11: Step Mid Left
            (0, 3.5)     # P12: Outer Mid Left
        ]

        # 5. Draw the 2D Profile
        print("📐 Drawing 2D Profile...")
        for i in range(len(pts_data)):
            p_start = tg.CreatePoint2d(pts_data[i][0], pts_data[i][1])
            p_end = tg.CreatePoint2d(pts_data[(i + 1) % len(pts_data)][0], pts_data[(i + 1) % len(pts_data)][1])
            lines.AddByTwoPoints(p_start, p_end)

        # 6. THE EXTRUSION (Turning 2D to 3D)
        print("🏗️  Attempting to Extrude to 10mm...")
        
        # Step A: Identify the closed profile (the 'grass' inside the 'fence')
        profile = sketch.Profiles.AddForSolid()
        
        # Step B: Add the Extrude Feature
        # Parameters: Profile, Distance(cm), Direction(20994=Positive), Operation(20481=Join)
        extrude_feat = comp_def.Features.ExtrudeFeatures.AddByDistanceExtent(
            profile, 
            1.0,        # 1.0 cm = 10mm thickness
            20994,      # kPositiveExtentDirection
            20481       # kJoinOperation
        )

        # 7. Finalize View
        inv_app.ActiveView.Fit()
        print(f"✅ Success! Created '{part_doc.DisplayName}' in 3D.")

    except Exception as e:
        print(f"❌ Error: {e}")
        print("💡 Hint: If it didn't extrude, make sure a new Part window opened correctly.")

if __name__ == "__main__":
    create_and_extrude_side_plate()
z