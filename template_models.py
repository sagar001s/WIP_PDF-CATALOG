import re
from typing import List, Optional, Dict, Any, Literal, Union
from pydantic import BaseModel, Field, field_validator, model_validator

class PlaceholderInfo(BaseModel):
    """Information about a single placeholder extracted from a layout."""
    index: int
    ph_idx: int # Original placeholder index in the layout's shape tree
    type: str # e.g., "TITLE (1)", "PICTURE (18)"
    name: str # Placeholder name, e.g., "Title 1", "Picture1"
    shape_type: str # e.g., "LayoutPlaceholder"

class PlaceholderMapping(BaseModel):
    """Defines how data maps to a placeholder or a pattern of placeholders."""
    placeholder_name_pattern: str = Field(
        ...,
        description="Name or regex pattern to match placeholder names (e.g., 'Title', 'Picture*', 'name\\d+')."
    )
    data_source: str = Field(
        ...,
        description="Python expression to fetch data (e.g., 'presentation_title', 'product.name', 'product.images[0] if product.images else None')."
    )
    mapping_type: Literal['expression', 'literal'] = Field(
        'expression',
        description="Indicates if data_source is a Python expression or a literal value."
    )
    applies_to_product_index: bool = Field(
        False,
        description="True if this mapping applies iteratively to products (e.g., for 'name1', 'name2')."
    )
    is_required: bool = Field(
        False,
        description="Indicates if finding a match for this mapping is mandatory for the layout."
    )
    # Optional: Add formatting instructions, default values, etc. later

    @field_validator('placeholder_name_pattern')
    @classmethod
    def validate_pattern(cls, v):
        try:
            # Attempt to compile regex to catch basic errors early
            # Note: Actual matching happens later
            if '*' in v or '+' in v or '?' in v or '\\' in v or '[' in v: # Simple check for potential regex chars
                 re.compile(v)
        except re.error as e:
            raise ValueError(f"Invalid regex pattern '{v}': {e}")
        return v

class RequiredPlaceholder(BaseModel):
    """Defines requirements for placeholders within a layout."""
    name_pattern: Optional[str] = Field(None, description="Regex pattern for placeholder name.")
    type_pattern: Optional[str] = Field(None, description="Regex pattern for placeholder type (e.g., 'TITLE.*', 'PICTURE.*').")
    min_count: int = Field(1, description="Minimum number of matching placeholders required.")

    @model_validator(mode="before")
    @classmethod
    def check_at_least_one_pattern(cls, values):
        if not values.get('name_pattern') and not values.get('type_pattern'):
            raise ValueError('Either name_pattern or type_pattern must be provided for RequiredPlaceholder.')
        return values

    @field_validator('name_pattern', 'type_pattern')
    @classmethod
    def validate_patterns(cls, v):
        if v is not None:
            try:
                re.compile(v)
            except re.error as e:
                raise ValueError(f"Invalid regex pattern '{v}': {e}")
        return v


class LayoutConfig(BaseModel):
    """Configuration for a single slide layout within a template."""
    name: str = Field(..., description="Name of the slide layout (must match PowerPoint layout name).")
    product_count: int = Field(
        ...,
        description="Maximum number of products this layout is designed for (detected by analyzer)."
    )
    mappings: List[PlaceholderMapping] = Field(
        default_factory=list,
        description="List of rules mapping data to placeholders."
    )
    placeholders: List[PlaceholderInfo] = Field(
        default_factory=list,
        description="Detailed list of all placeholders found in this layout by the analyzer."
    )
    required_placeholders: List[RequiredPlaceholder] = Field(
        default_factory=list,
        description="Rules defining mandatory placeholders for this layout."
    )
    preview_url: Optional[str] = Field(None, description="URL or path to the layout preview image.")
    # Optional: Add layout-specific settings like background, notes, etc.

class TemplateConfig(BaseModel):
    """Overall configuration for a PowerPoint template."""
    template_name: str = Field(..., description="Unique identifier/name for the template.")
    file_path: Optional[str] = Field(None, description="Path to the source .pptx file (relative or absolute).")
    description: Optional[str] = Field(None, description="Optional description of the template.")
    layouts: List[LayoutConfig] = Field(
        default_factory=list,
        description="Configuration for each layout within the template."
    )
    global_mappings: List[PlaceholderMapping] = Field(
        default_factory=list,
        description="Mappings applied globally if not overridden by layout-specific mappings."
    )
    version: str = Field("1.0.0", description="Version of the template configuration schema.")
    # Optional: Add metadata like author, creation_date, tags, etc.

    @field_validator('layouts')
    @classmethod
    def check_layout_names_unique(cls, layouts: List[LayoutConfig]):
        names = [layout.name for layout in layouts]
        if len(names) != len(set(names)):
            raise ValueError('Layout names must be unique within a template configuration.')
        return layouts

# Example usage (can be removed or kept for testing)
if __name__ == "__main__":
    # Example of creating a TemplateConfig instance
    example_config = {
        "template_name": "ExampleTemplate",
        "file_path": "templates_data/Example.pptx",
        "description": "An example template config.",
        "layouts": [
            {
                "name": "Title Slide",
                "product_count": 0,
                "mappings": [
                    {
                        "placeholder_name_pattern": "Title 1",
                        "data_source": "presentation_title",
                        "is_required": True
                    },
                    {
                        "placeholder_name_pattern": "Subtitle 2",
                        "data_source": "presentation_subtitle"
                    }
                ],
                "placeholders": [ # Typically populated by analyzer
                    {"index": 0, "ph_idx": 0, "type": "CENTER_TITLE (3)", "name": "Title 1", "shape_type": "LayoutPlaceholder"},
                    {"index": 1, "ph_idx": 1, "type": "SUBTITLE (4)", "name": "Subtitle 2", "shape_type": "LayoutPlaceholder"}
                ],
                "required_placeholders": [
                    {"name_pattern": "Title 1", "min_count": 1}
                ]
            },
            {
                "name": "2Product",
                "product_count": 2,
                "mappings": [
                    {"placeholder_name_pattern": "Title", "data_source": "presentation_title"},
                    {"placeholder_name_pattern": "name\\d+", "data_source": "product.name", "applies_to_product_index": True, "is_required": True},
                    {"placeholder_name_pattern": "Picture\\d+", "data_source": "product.images[0]", "applies_to_product_index": True},
                    {"placeholder_name_pattern": "Table\\d+", "data_source": "product.get_pricing_table_data()", "applies_to_product_index": True}
                ],
                "placeholders": [ # Typically populated by analyzer
                     {"index": 0, "ph_idx": 0, "type": "TITLE (1)", "name": "Title", "shape_type": "LayoutPlaceholder"},
                     {"index": 1, "ph_idx": 10, "type": "BODY (2)", "name": "name1", "shape_type": "LayoutPlaceholder"},
                     {"index": 2, "ph_idx": 11, "type": "PICTURE (18)", "name": "Picture1", "shape_type": "LayoutPlaceholder"},
                     {"index": 4, "ph_idx": 13, "type": "TABLE (12)", "name": "Table1", "shape_type": "LayoutPlaceholder"},
                     {"index": 6, "ph_idx": 15, "type": "BODY (2)", "name": "name2", "shape_type": "LayoutPlaceholder"},
                     {"index": 7, "ph_idx": 16, "type": "PICTURE (18)", "name": "Picture2", "shape_type": "LayoutPlaceholder"},
                     {"index": 9, "ph_idx": 18, "type": "TABLE (12)", "name": "Table2", "shape_type": "LayoutPlaceholder"},
                ],
                 "required_placeholders": [
                    {"name_pattern": "name\\d+", "min_count": 2},
                    {"type_pattern": "PICTURE.*", "min_count": 2}
                ]
            }
        ],
        "global_mappings": [
             {"placeholder_name_pattern": "Footer Placeholder.*", "data_source": "'Company Confidential'", "mapping_type": "literal"}
        ]
    }

    try:
        template = TemplateConfig(**example_config)
        print("Example TemplateConfig created successfully:")
        print(template.model_dump_json(indent=2))

        # Test validation
        invalid_config = example_config.copy()
        invalid_config["layouts"].append(invalid_config["layouts"][0]) # Duplicate layout name
        try:
            TemplateConfig(**invalid_config)
        except ValueError as e:
            print(f"\nSuccessfully caught validation error for duplicate layout names: {e}")

        invalid_mapping_config = example_config.copy()
        invalid_mapping_config["layouts"][0]["mappings"][0]["placeholder_name_pattern"] = "Title [" # Invalid regex
        try:
             TemplateConfig(**invalid_mapping_config)
        except ValueError as e:
             print(f"\nSuccessfully caught validation error for invalid regex pattern: {e}")


    except ValueError as e:
        print(f"\nError creating example TemplateConfig: {e}")
