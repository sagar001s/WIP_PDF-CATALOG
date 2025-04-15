import os
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER_TYPE
from typing import List, Dict, Any, Optional

# Mapping placeholder type enums to readable names
PLACEHOLDER_TYPE_MAP = {
    PP_PLACEHOLDER_TYPE.TITLE: "TITLE",
    PP_PLACEHOLDER_TYPE.BODY: "BODY",
    PP_PLACEHOLDER_TYPE.CENTER_TITLE: "CENTER_TITLE",
    PP_PLACEHOLDER_TYPE.CHART: "CHART",
    PP_PLACEHOLDER_TYPE.DATE: "DATE",
    PP_PLACEHOLDER_TYPE.FOOTER: "FOOTER",
    PP_PLACEHOLDER_TYPE.HEADER: "HEADER",
    PP_PLACEHOLDER_TYPE.MEDIA_CLIP: "MEDIA_CLIP",
    PP_PLACEHOLDER_TYPE.OBJECT: "OBJECT",
    PP_PLACEHOLDER_TYPE.ORG_CHART: "ORG_CHART",
    PP_PLACEHOLDER_TYPE.PICTURE: "PICTURE",
    PP_PLACEHOLDER_TYPE.SLIDE_NUMBER: "SLIDE_NUMBER",
    PP_PLACEHOLDER_TYPE.SUBTITLE: "SUBTITLE",
    PP_PLACEHOLDER_TYPE.TABLE: "TABLE",
    PP_PLACEHOLDER_TYPE.VERTICAL_BODY: "VERTICAL_BODY",
    PP_PLACEHOLDER_TYPE.VERTICAL_OBJECT: "VERTICAL_OBJECT",
    PP_PLACEHOLDER_TYPE.VERTICAL_TITLE: "VERTICAL_TITLE",
    # Add others if necessary, check python-pptx documentation for full list
}

def get_placeholder_type_name(ph_type: PP_PLACEHOLDER_TYPE) -> str:
    """Returns a readable name for a placeholder type."""
    return PLACEHOLDER_TYPE_MAP.get(ph_type, f"UNKNOWN ({ph_type})")

class TemplateAnalyzer:
    """
    Analyzes PowerPoint template files for layouts and placeholders.

    Methods:
        analyze_layouts(pptx_path: str) -> Optional[List[Dict[str, Any]]]:
            Extracts layouts and placeholder details from a PPTX file.
    """

    @staticmethod
    def analyze_layouts(pptx_path: str) -> Optional[List[Dict[str, Any]]]:
        """
        Extracts layouts and placeholder details from a PPTX file.

        Args:
            pptx_path (str): Path to the PowerPoint template.

        Returns:
            Optional[List[Dict[str, Any]]]: List of layout dictionaries, or None if error.
        """
        return analyze_template_layouts(pptx_path)

def analyze_template_layouts(pptx_path: str) -> Optional[List[Dict[str, Any]]]:
    """
    Analyzes a PowerPoint template file (.pptx) and extracts information
    about its slide layouts and placeholders.

    Args:
        pptx_path: The file path to the PowerPoint template.

    Returns:
        A list of dictionaries, where each dictionary represents a slide layout
        and contains its name and a list of its placeholders with their details.
        Returns None if the file cannot be opened or processed.
    """
    if not os.path.exists(pptx_path):
        print(f"Error: Template file not found at {pptx_path}")
        return None

    try:
        prs = Presentation(pptx_path)
        layouts_data = []

        for i, layout in enumerate(prs.slide_layouts):
            layout_name = layout.name or f"Unnamed Layout {i+1}"
            placeholders_data = []

            for shape in layout.placeholders:
                try:
                    ph_type_enum = shape.placeholder_format.type
                    ph_type_name = get_placeholder_type_name(ph_type_enum)

                    placeholder_info = {
                        "index": shape.placeholder_format.idx, # Use placeholder index directly
                        "ph_idx": shape.placeholder_format.idx, # Keep ph_idx for consistency if needed elsewhere
                        "type": ph_type_name,
                        "name": shape.name or f"Placeholder_{shape.placeholder_format.idx}",
                        "shape_type": type(shape).__name__,
                        # Add position/size
                        "left": round(shape.left.inches, 4),
                        "top": round(shape.top.inches, 4),
                        "width": round(shape.width.inches, 4),
                        "height": round(shape.height.inches, 4),
                    }
                    placeholders_data.append(placeholder_info)
                except AttributeError:
                     # Handle shapes that might not have placeholder_format (though loop is over layout.placeholders)
                     print(f"Warning: Skipping shape without placeholder format in layout '{layout_name}'.")
                     continue
                except Exception as e:
                    print(f"Warning: Could not process placeholder {getattr(shape, 'name', 'Unnamed')} in layout '{layout_name}': {e}")
                    continue # Skip this placeholder

            # Sort placeholders by index for consistent order
            placeholders_data.sort(key=lambda x: x['index'])

            # Construct conventional preview URL
            template_base_name = os.path.splitext(os.path.basename(pptx_path))[0]
            # Sanitize layout name for URL/filename (replace spaces, etc.)
            safe_layout_name = "".join(c if c.isalnum() else "_" for c in layout_name)
            preview_filename = f"{template_base_name}_layout_{i}_{safe_layout_name}.png"
            preview_url_path = f"/static/temp_layouts/{preview_filename}" # Assumes static route serves this dir

            layout_info = {
                "name": layout_name,
                "placeholders": placeholders_data,
                # Add preview image URL (actual generation is external)
                "preview_url": preview_url_path
            }
            layouts_data.append(layout_info)

        return layouts_data

    except Exception as e:
        print(f"Error processing PowerPoint file {pptx_path}: {e}")
        return None

# Example Usage (can be removed or kept for testing)
if __name__ == "__main__":
    # Assuming a template exists in the templates_data directory
    template_file = os.path.join("templates_data", "PPT TEMPLATE - PROJECT REQUESTS1.pptx")

    if os.path.exists(template_file):
        print(f"Analyzing template: {template_file}")
        layout_analysis = analyze_template_layouts(template_file)

        if layout_analysis:
            print("\nLayout Analysis Results:")
            import json
            print(json.dumps(layout_analysis, indent=4))
            # Example: Print names of layouts found
            # print("\nLayouts found:")
            # for layout in layout_analysis:
            #     print(f"- {layout['name']} ({len(layout['placeholders'])} placeholders)")
        else:
            print("Analysis failed.")
    else:
        print(f"Template file for example usage not found: {template_file}")
