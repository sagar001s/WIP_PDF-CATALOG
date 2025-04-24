# PowerPoint Template Designer Guide

This guide explains how to create PowerPoint templates (`.pptx`) that work with our automated presentation generation system and how to use the web application to manage these templates.

## 1. Introduction: Why Templates?

Our system uses PowerPoint templates to automatically generate presentations populated with product data. By creating well-structured templates, you enable the system to consistently produce professional-looking slides with up-to-date information, saving significant time and effort.

## 2. Designing Compatible PowerPoint Templates (`.pptx`)

The key to compatibility lies in using **Slide Masters** and **standard Placeholders** correctly.

### 2.1. Use Slide Masters and Layouts

*   **Define Structures in Slide Master:** Instead of designing individual slides, create all your unique slide designs as **Slide Layouts** within the **Slide Master** view (View -> Slide Master). Each distinct arrangement of content (e.g., title slide, 1-product slide, 4-product slide) should be a separate layout.
*   **Name Your Layouts Clearly:**
    *   Give each Slide Layout a **unique and descriptive name** (Right-click layout -> Rename Layout). Examples: `Title Slide`, `1Product Vertical`, `4Product Grid`, `Section Header`.
    *   **Product Layouts:** For layouts designed to show products, include "Product" in the name (e.g., `1Product`, `4Product`). If possible, include the number of products the layout holds (e.g., `4Product` for a 4-product layout). This helps the system apply initial settings.
    *   **Consistency:** Use consistent naming conventions. The system uses these exact names to identify layouts.

### 2.2. Use Standard Placeholders

*   **Insert Placeholders:** For *every* area where dynamic content (text, images, tables) will go, use PowerPoint's **standard placeholders** (Slide Master -> Insert Placeholder -> select type like Text, Picture, Table, Content).
*   **Avoid Text Boxes/Shapes for Dynamic Content:** Do **not** use simple text boxes or drawn shapes for areas that need to be filled with product data. The system relies on identifying proper placeholders.

### 2.3. Naming Placeholders (Very Important!)

*   **General Placeholders:** Placeholders for general content like a presentation title can have simple names (e.g., `Title`, `Subtitle`, `Footer Text`). You can name them via the "Selection Pane" (Home -> Arrange -> Selection Pane).
*   **Product Placeholders (Specific Naming Rule):** This is crucial for layouts showing multiple products. Placeholders for product-specific data **must** be named following this pattern: `base_name` + `number`.
    *   `base_name`: Indicates the type of data. Use these standard base names:
        *   `name`: For the product name.
        *   `Picture`: For the main product image.
        *   `attributes`: For product details (color, size, material).
        *   `Table`: For the pricing table.
        *   `link`: For the link to the product page.
    *   `number`: Indicates which product on the slide this placeholder is for (starting from 1).
    *   **Examples:**
        *   For the first product: `name1`, `Picture1`, `Table1`, `attributes1`, `link1`
        *   For the second product: `name2`, `Picture2`, `Table2`, `attributes2`, `link2`
        *   ...and so on for `3`, `4`, etc., up to the number of products the layout supports.
    *   **Multiple Images per Product (New):** If you need to display multiple images for the *same* product, use the format `Picture<ProductIndex>.<ImageIndex>`.
        *   `ProductIndex`: The product number on the slide (e.g., `1` for the first product).
        *   `ImageIndex`: Which image to use from the product's image list (e.g., `1` for the first image, `2` for the second).
        *   **Examples:**
            *   `Picture1.1`: First image of the first product.
            *   `Picture1.2`: Second image of the first product.
            *   `Picture2.1`: First image of the second product.
*   **How to Name:** Use the **Selection Pane** (Home -> Arrange -> Selection Pane) in the Slide Master view to select and rename each placeholder accurately.

## 3. Using the Web Application (`/templates` page)

The web application provides tools to manage your templates.

### 3.1. Uploading a New Template

1.  Navigate to the `/templates` page in the web application.
2.  Click the "New Template" button (or similar).
3.  Select the `.pptx` file you designed according to the rules above.
4.  **What Happens Automatically:**
    *   The system saves your `.pptx` file.
    *   It analyzes your layouts and placeholders.
    *   It generates preview images for each layout.
    *   It creates a basic configuration file (`.json`) for your template, attempting to guess the number of products per layout and setting up default mappings based on the placeholder names (`name1`, `Picture1`, etc.).

### 3.2. Viewing Templates

*   The `/templates` page lists all uploaded templates.
*   You can see the template name, description (if added), number of layouts, and preview images for the layouts. This helps verify that the system correctly recognized your layouts.

### 3.3. Understanding the Configuration (JSON)

*   Behind the scenes, each `.pptx` template has a corresponding `.json` configuration file. This file tells the system *exactly* how to use the template, including:
    *   Which layout is which (using the names you set).
    *   Which placeholder is which (using internal IDs).
    *   How to map product data (like name, image, price) to the specific placeholders you named (like `name1`, `Picture1`).
*   **Auto-Generated JSON:** The JSON created during upload is a starting point. It uses the placeholder names (`name1`, `Picture1`, etc.) to guess the mappings.
*   **Refinement (Technical Team):** While the auto-generated JSON often works, it might need refinement by the technical team to handle complex cases, use different data fields, or adjust formatting. If a template isn't populating correctly after upload, communicate with the technical team about which data should go into which placeholder on each layout.

### 3.4. Deleting Templates

*   The `/templates` page allows you to delete templates you no longer need. This removes both the `.pptx` and its associated `.json` configuration file.

## 4. Best Practices Summary

*   **Design in Slide Master:** Always define slide structures as Layouts.
*   **Name Layouts Uniquely:** Use clear, consistent names.
*   **Use Standard Placeholders:** Don't use text boxes for dynamic content.
*   **Follow Placeholder Naming Rules:** Especially `base_name` + `number` for product data (e.g., `name1`, `Picture2`). Use the Selection Pane to name them.
*   **Upload via Web UI:** Use the `/templates/upload` feature to add new templates.
*   **Review Previews:** Check the layout previews on the `/templates` page after uploading.
*   **Styling:** The website's visual appearance (colors, fonts, layout) is controlled by the central `static/css/styles.css` file. Template designs should focus on layout and placeholders within PowerPoint.
*   **Communicate Issues:** If a template doesn't populate as expected after upload, note which placeholders aren't working correctly and communicate this to the technical team for JSON configuration adjustments.

By following these guidelines, your PowerPoint templates will work effectively with the automation system.
