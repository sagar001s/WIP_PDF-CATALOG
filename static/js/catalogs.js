// DOM elements
const catalogContainer = document.getElementById('catalogsTableBody');
const searchInput = document.querySelector('.search-bar');
const totalCountDisplay = document.querySelector('.count-number');
const newCatalogButton = document.getElementById('new-catalog-button');
const catalogModal = document.getElementById('catalogModal');
const viewCatalogModal = document.getElementById('viewCatalogModal');
const catalogForm = document.getElementById('catalogForm');
const cancelButton = document.getElementById('cancelButton');
const catalogProductsContainer = document.getElementById('catalog-products-container');

let catalogs = [];
let currentCatalogId = null;

// Initialize modals
function initModals() {
    const closeButtons = document.querySelectorAll('.close-modal');
    
    closeButtons.forEach(button => {
        button.addEventListener('click', () => {
            catalogModal.style.display = 'none';
            viewCatalogModal.style.display = 'none';
        });
    });
    
    cancelButton.addEventListener('click', () => {
        catalogModal.style.display = 'none';
    });
    
    window.addEventListener('click', (event) => {
        if (event.target === catalogModal) {
            catalogModal.style.display = 'none';
        }
        if (event.target === viewCatalogModal) {
            viewCatalogModal.style.display = 'none';
        }
    });
}

// Render catalogs in table
function renderCatalogs(catalogList) {
    catalogContainer.innerHTML = '';

    if (catalogList.length === 0) {
        catalogContainer.innerHTML = '<tr><td colspan="3" class="no-data">No catalogs found</td></tr>';
        totalCountDisplay.textContent = '0';
        return;
    }

    totalCountDisplay.textContent = catalogList.length;

    catalogList.forEach(catalog => {
        const row = document.createElement('tr');
        
        row.innerHTML = `
            <td>${catalog.name}</td>
            <td>${catalog.products ? catalog.products.length : 0}</td>
            <td class="actions-cell">
                <div class="action-buttons">
                    <button class="btn btn-view" data-id="${catalog.id}">
                        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor">
                            <path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"></path>
                            <circle cx="12" cy="12" r="3"></circle>
                        </svg>
                        View
                    </button>
                    <button class="btn btn-edit" data-id="${catalog.id}">
                        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor">
                            <path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"></path>
                            <path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"></path>
                        </svg>
                        Edit
                    </button>
                    <button class="btn btn-delete" data-id="${catalog.id}">
                        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor">
                            <polyline points="3 6 5 6 21 6"></polyline>
                            <path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"></path>
                        </svg>
                        Delete
                    </button>
                </div>
            </td>
        `;
        
        catalogContainer.appendChild(row);
    });

    // Add event listeners to action buttons
    document.querySelectorAll('.btn-view').forEach(button => {
        button.addEventListener('click', (e) => viewCatalog(e.currentTarget.dataset.id));
    });
    
    document.querySelectorAll('.btn-edit').forEach(button => {
        button.addEventListener('click', (e) => editCatalog(e.currentTarget.dataset.id));
    });
    
    document.querySelectorAll('.btn-delete').forEach(button => {
        button.addEventListener('click', (e) => deleteCatalog(e.currentTarget.dataset.id));
    });
}

//Lazy Load Function
function lazyLoadImages() {
    document.querySelectorAll('.lazy-load').forEach(img => {
      const originalSrc = img.getAttribute('data-original');
      const failSrc = img.getAttribute('data-fail');
  
      const imgLoader = new Image();
      imgLoader.src = originalSrc;
      imgLoader.onload = () => img.src = originalSrc;
      imgLoader.onerror = () => img.src = failSrc;
    });
  }

// View catalog products
function viewCatalog(catalogId) {
    const catalog = catalogs.find(c => c.id === catalogId);
    if (!catalog) return;

    document.getElementById('view-catalog-title').textContent = catalog.name;
    catalogProductsContainer.innerHTML = '';

    if (catalog.products && catalog.products.length > 0) {
        catalog.products.forEach(product => {
            const card = document.createElement('div');
            card.classList.add('product-card');
            
            card.innerHTML = `
                <input type="checkbox" class="product-checkbox" data-id="${product.id}">
                <img class="lazy-load" data-original="${product.image_url && product.image_url[0] ? product.image_url[0] : '/images/ImageNotInCatalog.png'}" data-fail="/images/ImageNotInCatalog.png" alt="${product.name}">
                <h3>${product.name}</h3>
                <p>${product.price || 'N/A'}</p>
                <button class="btn btn-primary" onclick="window.open('${product.URL}', '_blank')">
                    View Product
                </button>
            `;
            
            catalogProductsContainer.appendChild(card);
            lazyLoadImages();
        });
    } else {
        catalogProductsContainer.innerHTML = '<p class="no-data">No products in this catalog</p>';
    }

    viewCatalogModal.style.display = 'block';
}

// Edit catalog
function editCatalog(catalogId) {
    const catalog = catalogs.find(c => c.id === catalogId);
    if (!catalog) return;

    currentCatalogId = catalogId;
    document.getElementById('modal-title').textContent = 'Edit Catalog';
    document.getElementById('catalogName').value = catalog.name;
    document.getElementById('catalogDescription').value = catalog.description || '';
    
    catalogModal.style.display = 'block';
}

// Delete catalog with confirmation
function deleteCatalog(catalogId) {
    const modal = document.createElement('div');
    modal.className = 'confirmation-modal';
    modal.innerHTML = `
        <div class="modal-content">
            <h3>Confirm Delete</h3>
            <p>Are you sure you want to delete this catalog? This action cannot be undone.</p>
            <div class="modal-actions">
                <button class="btn btn-secondary" id="cancelDelete">Cancel</button>
                <button class="btn btn-danger" id="confirmDelete">Delete</button>
            </div>
        </div>
    `;
    
    document.body.appendChild(modal);
    
    document.getElementById('cancelDelete').addEventListener('click', () => {
        document.body.removeChild(modal);
    });
    
    document.getElementById('confirmDelete').addEventListener('click', () => {
        fetch(`/catalogs/${catalogId}`, {
            method: 'DELETE'
        })
        .then(response => {
            if (response.ok) {
                loadCatalogs();
                showToast('Catalog deleted successfully');
            } else {
                throw new Error('Failed to delete catalog');
            }
        })
        .catch(error => {
            console.error('Error:', error);
            showToast('Error deleting catalog', 'error');
        })
        .finally(() => {
            document.body.removeChild(modal);
        });
    });
}

// Search functionality with debounce
let searchTimeout;
function filterCatalogs() {
    clearTimeout(searchTimeout);
    searchTimeout = setTimeout(() => {
        const searchText = searchInput.value.toLowerCase();
        const filtered = catalogs.filter(c => 
            c.name.toLowerCase().includes(searchText) ||
            (c.description && c.description.toLowerCase().includes(searchText))
        );
        renderCatalogs(filtered);
    }, 300);
}

// Show toast notification
function showToast(message, type = 'success') {
    const toast = document.createElement('div');
    toast.className = `toast ${type}`;
    toast.textContent = message;
    document.body.appendChild(toast);
    
    setTimeout(() => {
        toast.classList.add('show');
    }, 10);
    
    setTimeout(() => {
        toast.classList.remove('show');
        setTimeout(() => {
            document.body.removeChild(toast);
        }, 300);
    }, 3000);
}

// Load catalogs from endpoint
async function loadCatalogs() {
    try {
        const response = await fetch('/catalogs?format=json');
        if (!response.ok) {
            throw new Error(`HTTP ${response.status} - ${response.statusText}`);
        }
        const data = await response.json();
        catalogs = Object.values(data);
        renderCatalogs(catalogs);
    } catch (err) {
        console.error('Error loading catalogs:', err);
        showToast('Error loading catalogs', 'error');
    }
}

// Initialize the page
document.addEventListener('DOMContentLoaded', () => {
    initModals();
    loadCatalogs();
    
    searchInput.addEventListener('input', filterCatalogs);
    
    newCatalogButton.addEventListener('click', () => {
        currentCatalogId = null;
        document.getElementById('modal-title').textContent = 'Create New Catalog';
        document.getElementById('catalogForm').reset();
        catalogModal.style.display = 'block';
    });
    
    catalogForm.addEventListener('submit', async (e) => {
        e.preventDefault();
        
        const formData = {
            name: document.getElementById('catalogName').value.trim(),
            description: document.getElementById('catalogDescription').value.trim()
        };
        
        if (!formData.name) {
            showToast('Catalog name is required', 'error');
            return;
        }
        
        try {
            let response;
            if (currentCatalogId) {
                // Update existing catalog
                response = await fetch(`/catalogs/${currentCatalogId}`, {
                    method: 'PUT',
                    headers: {
                        'Content-Type': 'application/json'
                    },
                    body: JSON.stringify(formData)
                });
            } else {
                // Create new catalog
                response = await fetch('/catalogs', {
                    method: 'POST',
                    headers: {
                        'Content-Type': 'application/json'
                    },
                    body: JSON.stringify(formData)
                });
            }
            
            if (response.ok) {
                catalogModal.style.display = 'none';
                loadCatalogs();
                showToast(currentCatalogId ? 'Catalog updated successfully' : 'Catalog created successfully');
            } else {
                throw new Error('Failed to save catalog');
            }
        } catch (error) {
            console.error('Error:', error);
            showToast('Error saving catalog', 'error');
        }
    });
});

// Add this function to refresh catalogs after generation
function refreshCatalogsAfterGeneration() {
    const urlParams = new URLSearchParams(window.location.search);
    if (urlParams.has('generated')) {
        loadCatalogs();
        showToast('New catalog created from presentation');
        // Clean URL
        window.history.replaceState({}, document.title, window.location.pathname);
    }
}

// Update DOMContentLoaded event listener
document.addEventListener('DOMContentLoaded', () => {
    initModals();
    loadCatalogs();
    refreshCatalogsAfterGeneration();  // Add this line
    
    // ... rest of your existing initialization code ...
});