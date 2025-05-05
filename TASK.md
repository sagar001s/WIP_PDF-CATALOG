# PowerPoint Automation Tasks

## Planned (4/9/2025)
1. [ ] Discuss about how we can implement this project into a aws E to C instance (4/15/2025)
1. [ ] Add comprehensive task tracking
2. [ ] Refactor PowerPoint generation logic
3. [ ] Add error handling for SharePoint integration
    - [x] Add check in `graph_ppt_handler.py` to verify downloaded SharePoint content is a valid PPTX before loading (4/16/2025)
    - [x] Enhance `_copy_slide` in `graph_ppt_handler.py` to handle Picture, Text, and Table shapes correctly, resolving 'not an auto shape' error (4/16/2025)
4. [ ] Implement template selection UI

## Planned (4/29/2025)
- [ ] Implement product version comparison dashboard/modal:
    - Add a modal to products.html for comparing two product versions.
    - Allow selection of two versions (dropdowns).
    - Show results with three dropdowns/tabs: Added, Removed, Changed.
    - Display product cards for each category when selected.
    - Integrate with backend comparison endpoint (to be implemented).

## Template System Implementation (4/14/2025)
### 1. Template Data Structure Enhancement
- [x] **1.1:** Extend Template JSON Schema (dynamic product count, complex placeholders, validation) (4/14/2025)
- [x] **1.2:** Create Template Layout Analyzer (extract layouts, categorize placeholders, generate previews) (4/14/2025)

### 2. Backend Template Processing
- [x] **2.1:** Create Template Processing Module (`TemplateProcessor` class, mapping/validation methods, logging) (4/14/2025)
- [x] **2.2:** Integrate Product Data Mapping (adapt `map_placeholders`, dynamic mapping, handle product counts) (4/14/2025)
- [x] **2.3:** Implement Dynamic Table Generation (port `insert_dynamic_table_in_placeholder`, customizable styles, error handling) (4/14/2025)

### 3. Frontend Template Management
- [ ] **3.1:** Enhance Template Editor UI (new mapping features, layout preview, validation) - *Partially complete (mapping editor done, sample data preview deferred)* (4/14/2025)
- [ ] **3.2:** Improve Template Selection UI (filtering/sorting, template preview, metadata display) - *Partially complete (filtering & metadata display added, sorting/sample preview deferred)* (4/15/2025)
- [x] **3.3:** Implement User Workflow: Select Template & Populate with Products (Integrate selection UI with backend processing) (4/15/2025)

### 4. Integration with Existing Systems
- [ ] **4.1:** Connect with Product Data Sources (Supabase, ASI API, caching) - *Partially complete (Supabase done)*
- [x] **4.2:** SharePoint Integration (template-based generation, append slides, error handling) (4/14/2025)

### 5. Testing and Documentation
- [ ] **5.1:** Create Unit Tests (template processing, mapping, table/image handling) - *Partially complete (tests added for models, analyzer, processor basics)* (4/14/2025)
- [ ] **5.1:** Create Unit Tests (template processing, mapping, table/image handling) - *Partially complete (tests added for models, analyzer, processor basics)* (4/14/2025)
- [ ] **5.2:** Update Documentation (README, User Guide, API Docs) - *Partially complete (README updated, Guide/API docs pending)* (4/14/2025)

## Index Page Integration (4/15/2025)
- [ ] **6.1:** Integrate Template Selection Dropdown into index.html (Fetch names, add dropdowns, handle selection)
- [ ] **6.2:** Implement Backend Logic for Appending Slides (Modify `/generate`, `TemplateProcessor`, `GraphPowerPointHandler`)
- [ ] **6.3:** Update Frontend JS on index.html to call append logic

## In Progress
- None currently

## Completed
- [x] Implement support for multiple images per product using `PictureX.Y` placeholder naming convention (Updated `template_processor.py`, `templates_data/...json`, `DESIGNER_GUIDE.md`) (4/24/2025)
- [x] Integrate `append_product_data_to_ppt` call into `App_main.py` `/generate` route (Verified existing implementation) (4/21/2025)
- [x] Review and test templates/templates.html and App_main.py for correctness, integration, and coverage. Add/verify unit tests and update documentation as needed. (4/14/2025)
- [x] Improve README documentation (4/9/2025)
- [x] Implement Supabase Products DB integration (4/9/2025)
- [x] Fix Supabase product creation validation error due to missing `last_updated` (4/10/2025)
- [x] Enhance Supabase import: map images, add product link, auto-calc cost, update schema & MCP (4/10/2025)

## Discovered During Work
- Need to add Supabase URL and key to environment variables
- Need to create database schema migration script
- Need to update tests for Supabase integration
- Add unit tests for Supabase product creation, including missing/invalid `last_updated`
- Add tests for import script: image mapping, link generation, cost calculation
- ~~Investigate and enhance SharePoint upload retry logic to handle persistent file locks (Increased retries/delay in `graph_ppt_handler.py`) (4/18/2025)~~ (Reverted to user-provided upload logic)
- Fix redundant placeholder processing loop in `template_processor.py` (`populate_presentation_direct`) by tracking processed indices per slide (4/18/2025)
- ~~Switched SharePoint upload in `graph_ppt_handler.py` to use Graph API Upload Session instead of direct PUT /content to potentially mitigate locking issues (4/18/2025)~~ (Reverted to user-provided upload logic)
- Integrated `TemplateProcessor` logic into `graph_ppt_handler.py`'s `append_product_data_to_ppt` function, replacing the `create_product_card` loop while keeping user-provided download/upload logic (4/18/2025)

## Refactoring & Cleanup (4/21/2025)
- [x] Remove debug statements and improve error handling in `template_processor.py` (4/21/2025)

## Refactoring & Enhancements (4/24/2025)
- [x] Revamp `graph_ppt_handler.py`: Improve robustness, use Graph API Upload Sessions, adhere to `.clinerules` (PEP8, docstrings, type hints, modularity). (4/24/2025)

graph TD
    subgraph Backend (App_main.py)
        A[GET /] --> B(Fetch Template Names) --> C(Render index.html);
        D[POST /generate] --> E{Get template_name, product_urls, shared_link};
        E --> F(Load Template Config);
        F --> G(Fetch Products);
        G --> H(Instantiate TemplateProcessor);
        H --> I(Generate Temp Presentation Object);
        I --> J(Instantiate GraphPowerPointHandler);
        J --> K(Append Slides from Temp PPT to SharePoint PPT);
        K --> L(Return Success/Failure Message);
    end

    subgraph Frontend (index.html)
        M[Page Load] --> N(Populate Template Dropdown);
        O[Input Product URLs] --> P;
        Q[Input SharePoint Link] --> P;
        N -- Select Template --> P;
        P{Click Generate} --> R(JS: Get Template, URLs, Link) --> S(Call Backend /generate);
        S --> T(Display Success/Failure Message);
    end
