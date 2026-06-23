"""
SolidWorks Sketch Operations
----------------------------
Create sketches and draw 2D geometry.
"""

import logging
import math
import traceback
from typing import Dict, List, Optional, Tuple

import pythoncom
import win32com.client

from ..constants import SwErrors, SwPlanes

logger = logging.getLogger(__name__)


class SketchOperations:
    """
    Mixin class for sketch operations

    Requires parent class to have:
    - get_active_doc(): Document access method
    - _result(): Result factory method
    - _units: UnitConverter instance
    """

    def create_sketch(self, plane: str = "Front") -> Dict:
        """
        Create a new sketch on specified plane

        Args:
            plane: Plane name - "Front", "Top", or "Right"

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            # Get plane name
            plane_name = SwPlanes.get(plane)

            # Create empty variant for callout parameter
            empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

            # Select plane
            result = doc.Extension.SelectByID2(
                plane_name, "PLANE", 0, 0, 0, False, 0, empty_callout, 0
            )

            if not result:
                return self._result(
                    False, f"Could not select {plane_name}", SwErrors.swSelectionError
                )

            # Insert sketch
            doc.InsertSketch2(True)

            return self._result(
                True,
                f"Sketch created on {plane_name}",
                SwErrors.swSuccess,
                {"plane": plane_name},
            )

        except Exception as e:
            logger.error(f"Create sketch error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swSketchError)

    def create_sketch_on_face(
        self, x: float = 0, y: float = 0, z: float = 0, unit: str = None
    ) -> Dict:
        """
        Create a new sketch on a face selected by coordinate.
        ADDED v4.1: Enables cut-extrude on existing body faces (not just ref planes).

        Args:
            x, y, z: Coordinates (in user units) of a point ON the target face
            unit: Unit for coordinates (uses default if None)

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            # Convert to meters
            x_m = self._units.to_meters(x, unit)
            y_m = self._units.to_meters(y, unit)
            z_m = self._units.to_meters(z, unit)
            unit_str = unit or self._units.default_unit.value

            # Clear any selection
            doc.ClearSelection2(True)

            # Select face at the given coordinates
            empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)
            selected = doc.Extension.SelectByID2(
                "", "FACE", x_m, y_m, z_m, False, 0, empty_callout, 0
            )

            if not selected:
                return self._result(
                    False,
                    f"No face found at ({x}{unit_str}, {y}{unit_str}, {z}{unit_str}). "
                    f"Coordinates must be on an existing body face.",
                    SwErrors.swSelectionError,
                )

            # Insert sketch on the selected face
            doc.InsertSketch2(True)

            return self._result(
                True,
                f"Sketch created on face at ({x}, {y}, {z}) {unit_str}",
                SwErrors.swSuccess,
                {"face_point": {"x": x, "y": y, "z": z}, "unit": unit_str},
            )

        except Exception as e:
            logger.error(f"Create sketch on face error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swSketchError)

    def exit_sketch(self) -> Dict:
        """
        Exit the current sketch

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            doc.InsertSketch2(True)

            return self._result(True, "Exited sketch", SwErrors.swSuccess)

        except Exception as e:
            return self._result(False, f"Error: {e}", SwErrors.swSketchError)

    def draw_line(
        self,
        x1: float = 0,
        y1: float = 0,
        x2: float = 100,
        y2: float = 0,
        unit: str = None,
    ) -> Dict:
        """
        Draw a line in the active sketch

        Args:
            x1, y1: Start point coordinates
            x2, y2: End point coordinates
            unit: Unit for coordinates (uses default if None)

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            # Convert to meters
            x1_m = self._units.to_meters(x1, unit)
            y1_m = self._units.to_meters(y1, unit)
            x2_m = self._units.to_meters(x2, unit)
            y2_m = self._units.to_meters(y2, unit)

            # Draw line
            line = doc.SketchManager.CreateLine(x1_m, y1_m, 0, x2_m, y2_m, 0)

            if line is None:
                return self._result(
                    False, "Failed - ensure sketch is active", SwErrors.swSketchError
                )

            # Calculate length
            length_m = math.sqrt((x2_m - x1_m) ** 2 + (y2_m - y1_m) ** 2)
            length_display = self._units.from_meters(length_m, unit)
            unit_str = unit or self._units.default_unit.value

            return self._result(
                True,
                f"Line: {length_display:.2f}{unit_str}",
                SwErrors.swSuccess,
                {"length": length_display, "unit": unit_str},
            )

        except Exception as e:
            logger.error(f"Draw line error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swSketchError)

    def draw_circle(
        self, x: float = 0, y: float = 0, radius: float = 25, unit: str = None
    ) -> Dict:
        """
        Draw a circle in the active sketch

        Args:
            x, y: Center point coordinates
            radius: Circle radius
            unit: Unit for dimensions (uses default if None)

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            # Convert to meters
            x_m = self._units.to_meters(x, unit)
            y_m = self._units.to_meters(y, unit)
            radius_m = self._units.to_meters(radius, unit)

            # Draw circle (center point and edge point)
            circle = doc.SketchManager.CreateCircle(
                x_m,
                y_m,
                0,  # Center
                x_m + radius_m,
                y_m,
                0,  # Edge point
            )

            if circle is None:
                return self._result(
                    False, "Failed - ensure sketch is active", SwErrors.swSketchError
                )

            unit_str = unit or self._units.default_unit.value

            return self._result(
                True,
                f"Circle: r={radius}{unit_str}",
                SwErrors.swSuccess,
                {"radius": radius, "unit": unit_str, "center_x": x, "center_y": y},
            )

        except Exception as e:
            logger.error(f"Draw circle error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swSketchError)

    def draw_rectangle(
        self,
        x1: float = -50,
        y1: float = -25,
        x2: float = 50,
        y2: float = 25,
        unit: str = None,
    ) -> Dict:
        """
        Draw a rectangle in the active sketch

        Args:
            x1, y1: First corner coordinates
            x2, y2: Opposite corner coordinates
            unit: Unit for dimensions

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            # Convert to meters
            x1_m = self._units.to_meters(x1, unit)
            y1_m = self._units.to_meters(y1, unit)
            x2_m = self._units.to_meters(x2, unit)
            y2_m = self._units.to_meters(y2, unit)

            # Draw rectangle
            rect = doc.SketchManager.CreateCornerRectangle(x1_m, y1_m, 0, x2_m, y2_m, 0)

            if rect is None:
                return self._result(
                    False, "Failed - ensure sketch is active", SwErrors.swSketchError
                )

            width = abs(x2 - x1)
            height = abs(y2 - y1)
            unit_str = unit or self._units.default_unit.value

            return self._result(
                True,
                f"Rectangle: {width}x{height}{unit_str}",
                SwErrors.swSuccess,
                {"width": width, "height": height, "unit": unit_str},
            )

        except Exception as e:
            logger.error(f"Draw rectangle error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swSketchError)

    def draw_arc_center(
        self,
        cx: float = 0,
        cy: float = 0,
        radius: float = 25,
        start_angle: float = 0,
        end_angle: float = 90,
        unit: str = None,
    ) -> Dict:
        """
        Draw an arc by center point and angles

        Args:
            cx, cy: Center point
            radius: Arc radius
            start_angle: Start angle in degrees
            end_angle: End angle in degrees
            unit: Unit for radius

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            # Convert to meters
            cx_m = self._units.to_meters(cx, unit)
            cy_m = self._units.to_meters(cy, unit)
            radius_m = self._units.to_meters(radius, unit)

            # Convert angles to radians
            start_rad = math.radians(start_angle)
            end_rad = math.radians(end_angle)

            # Calculate start and end points
            x1 = cx_m + radius_m * math.cos(start_rad)
            y1 = cy_m + radius_m * math.sin(start_rad)
            x2 = cx_m + radius_m * math.cos(end_rad)
            y2 = cy_m + radius_m * math.sin(end_rad)

            # Draw arc (center, start, end, direction)
            arc = doc.SketchManager.CreateArc(
                cx_m,
                cy_m,
                0,  # Center
                x1,
                y1,
                0,  # Start
                x2,
                y2,
                0,  # End
                1,  # Direction (1 = counter-clockwise)
            )

            if arc is None:
                return self._result(
                    False, "Failed - ensure sketch is active", SwErrors.swSketchError
                )

            unit_str = unit or self._units.default_unit.value
            arc_angle = abs(end_angle - start_angle)

            return self._result(
                True,
                f"Arc: r={radius}{unit_str}, {arc_angle}°",
                SwErrors.swSuccess,
                {
                    "radius": radius,
                    "start_angle": start_angle,
                    "end_angle": end_angle,
                    "unit": unit_str,
                },
            )

        except Exception as e:
            logger.error(f"Draw arc error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swSketchError)

    def draw_polygon(
        self,
        cx: float = 0,
        cy: float = 0,
        radius: float = 25,
        sides: int = 6,
        unit: str = None,
    ) -> Dict:
        """
        Draw a regular polygon

        Args:
            cx, cy: Center point
            radius: Circumscribed radius
            sides: Number of sides (3-100)
            unit: Unit for radius

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            if sides < 3 or sides > 100:
                return self._result(
                    False, "Sides must be between 3 and 100", SwErrors.swInvalidInput
                )

            # Convert to meters
            cx_m = self._units.to_meters(cx, unit)
            cy_m = self._units.to_meters(cy, unit)
            radius_m = self._units.to_meters(radius, unit)

            # Draw polygon
            polygon = doc.SketchManager.CreatePolygon(
                cx_m,
                cy_m,
                0,  # Center
                cx_m + radius_m,
                cy_m,
                0,  # Vertex
                sides,  # Number of sides
                False,  # Inscribed (False = circumscribed)
            )

            if polygon is None:
                return self._result(
                    False, "Failed - ensure sketch is active", SwErrors.swSketchError
                )

            unit_str = unit or self._units.default_unit.value

            return self._result(
                True,
                f"{sides}-sided polygon: r={radius}{unit_str}",
                SwErrors.swSuccess,
                {"sides": sides, "radius": radius, "unit": unit_str},
            )

        except Exception as e:
            logger.error(f"Draw polygon error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swSketchError)

    def draw_centerline(
        self,
        x1: float = 0,
        y1: float = -50,
        x2: float = 0,
        y2: float = 50,
        unit: str = None,
    ) -> Dict:
        """
        Draw a centerline (for revolve axis)

        Args:
            x1, y1: Start point
            x2, y2: End point
            unit: Unit for coordinates

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            # Convert to meters
            x1_m = self._units.to_meters(x1, unit)
            y1_m = self._units.to_meters(y1, unit)
            x2_m = self._units.to_meters(x2, unit)
            y2_m = self._units.to_meters(y2, unit)

            # Draw centerline
            line = doc.SketchManager.CreateCenterLine(x1_m, y1_m, 0, x2_m, y2_m, 0)

            if line is None:
                return self._result(
                    False, "Failed - ensure sketch is active", SwErrors.swSketchError
                )

            return self._result(True, "Centerline created", SwErrors.swSuccess)

        except Exception as e:
            logger.error(f"Draw centerline error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swSketchError)

    def edit_sketch(self, sketch_name: str = "") -> Dict:
        """
        Open an existing sketch for editing by name.
        If name is empty, edits the first sketch found.

        Args:
            sketch_name: Name of the sketch to edit (e.g. "Эскиз1")

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            import pythoncom
            import win32com.client

            empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

            if sketch_name:
                ok = doc.Extension.SelectByID2(
                    sketch_name, "SKETCH", 0, 0, 0, False, 0, empty_callout, 0
                )
                if not ok:
                    return self._result(
                        False,
                        f"Sketch '{sketch_name}' not found",
                        SwErrors.swSketchError,
                        {"hint": "Use get_sketch_status to list available sketches"},
                    )
            else:
                # Find first sketch
                ok = doc.Extension.SelectByID2(
                    "", "SKETCH", 0, 0, 0, False, 0, empty_callout, 0
                )
                if not ok:
                    return self._result(
                        False, "No sketch found", SwErrors.swSketchError
                    )

            doc.EditSketch()

            return self._result(
                True,
                f"Editing sketch: {sketch_name}"
                if sketch_name
                else "Editing first sketch",
                SwErrors.swSuccess,
                {"sketch_name": sketch_name},
            )

        except Exception as e:
            logger.error(f"Edit sketch error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swSketchError)

    def add_dimension(
        self,
        dim_type: str = "horizontal",
        x_position: float = 0,
        y_position: float = 0,
        name: str = "",
        value: float = None,
        unit: str = None,
    ) -> Dict:
        """
        Add a smart dimension to the active sketch.
        Selects appropriate geometry automatically.

        Args:
            dim_type: "horizontal" (width), "vertical" (height), or "linear"
            x_position, y_position: Position of dimension text (in user units)
            name: Optional parameter name for equations (e.g. "Width", "Height")
            value: Optional value to set (in user units). If None, uses current.
            unit: Unit

        Returns:
            Result dictionary
        """
        try:
            doc, err = self.get_active_doc()
            if err:
                return err

            skMgr = doc.SketchManager
            unit_str = unit or self._units.default_unit.value

            # Get all sketch segments
            sk = skMgr.ActiveSketch
            if sk is None:
                return self._result(False, "No active sketch", SwErrors.swSketchError)

            segs = sk.GetSketchSegments
            if callable(segs):
                segs = segs()
            if len(segs) < 4:
                return self._result(
                    False,
                    f"Not enough segments ({len(segs)}), need 4 for rectangle",
                    SwErrors.swSketchError,
                )

            # Convert position to meters
            x_m = self._units.to_meters(x_position, unit)
            y_m = self._units.to_meters(y_position, unit)

            doc.ClearSelection2(True)
            empty_callout = win32com.client.VARIANT(pythoncom.VT_DISPATCH, None)

            # Suppress Smart Dimension dialog
            try:
                self._sw_app.SetUserPreferenceToggleValue(817, False)
            except:
                pass

            if dim_type == "horizontal":
                segs[1].Select4(True, empty_callout)
                segs[3].Select4(True, empty_callout)
                placed = doc.AddDimension(x_m, y_m, 0)
                desc = f"Horizontal dim at ({x_position}, {y_position})"
            elif dim_type == "vertical":
                segs[0].Select4(True, empty_callout)
                segs[2].Select4(True, empty_callout)
                placed = doc.AddDimension(x_m, y_m, 0)
                desc = f"Vertical dim at ({x_position}, {y_position})"
            else:
                return self._result(
                    False, f"Unknown dim_type: {dim_type}", SwErrors.swInvalidInput
                )

            if not placed:
                return self._result(
                    False, f"Failed to add {dim_type} dimension", SwErrors.swSketchError
                )

            # Get dimension object from selection (no mark parameter)
            try:
                selMgr = doc.SelectionManager
                dim = selMgr.GetSelectedObject2(1)
            except:
                dim = None

            data = {"dim_type": dim_type}

            if dim is not None:
                # Set value if provided
                if value is not None:
                    value_m = self._units.to_meters(value, unit)
                    dim.SetValue3(value_m, 2)  # 2 = swSet_EqualTol
                    data["set_value"] = value
                    data["unit"] = unit_str

            return self._result(True, desc, SwErrors.swSuccess, data)

        except Exception as e:
            logger.error(f"Add dimension error: {e}\n{traceback.format_exc()}")
            return self._result(False, f"Error: {e}", SwErrors.swSketchError)
