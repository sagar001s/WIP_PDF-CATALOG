// ======================================
// Configurable endpoint for loading products
// ======================================
// Modify the PRODUCTS_ENDPOINT dynamically to include version
const urlParams = new URLSearchParams(window.location.search);
const version = urlParams.get("version"); // Get version from URL
const PRODUCTS_ENDPOINT = version ? `/products?version=${version}&format=json` : "/products?format=json";


// Grab references to DOM elements
const productContainer = document.getElementById('product-container');
const searchInput = document.querySelector('.search-bar');
const productCountDisplay = document.getElementById('product-count');
const showAllButton = document.getElementById('show-all-button');
const syncButton = document.getElementById('sync-button');
const progressContainer = document.getElementById('progress-container');
const progressBar = document.getElementById('sync-progress-bar');
const syncStatusText = document.getElementById('sync-status-text');
const lastSyncedLabel = document.getElementById('last-synced');

// Global set of selected product names (or IDs)
const selectedProductsSet = new Set();

// We'll hold the fetched array of product objects in `products`
let products = [];

// For easy referencing: store name -> URL mapping
// (used if you have a direct mapping in the code)
const categoryUrlMapping = {
  "Premium Collection": "y-not-premiumbrands",
  "Drinkware & Accessories": "y-not-drinkware",
  "Bags": "y-not-bags",
  "Gift Sets & Kits": "y-not-giftsets",
  "Apparels": "y-not-apparel-accessories-jewelry",
  "Stationary, Photo Related & Technology Accessories": "y-not-stationary-photo-tech",
  "Wellness, Safety, Sports & Games": "y-not-wellness-sports-games",
  "Outdoor, Travel Related & Auto Accessories": "y-not-outdoor-travel-auto",
  "Eco-Friendly": "y-not-eco-friendly",
  "Houseware, Kitchenware & Food Gifts": "y-not-houseware-kitchenware",
  "Branded Accessories, Collectibles, Recognition Awards & Trophies": "y-not-brandedaccessories-collectibles-awards",
  "Seasonal": "y-not-seasonal",
  "Create Your Own Kit": "y-not-createyourownkit"
};

// ==================
// RENDER PRODUCTS
// ==================
function renderProducts(productList) {
  // Clear the current product container
  productContainer.innerHTML = "";

  // If no products, display message and reset count
  if (productList.length === 0) {
    productContainer.innerHTML = "<p>No products found.</p>";
    productCountDisplay.innerText = "Total : 0";
    return;
  }

  // Update product count
  productCountDisplay.innerHTML = `Total: <b>${productList.length}</b>`;

  // Loop through each product to create a card
  productList.forEach(product => {
    const card = document.createElement('div');
    card.classList.add('product-card');

    // Use a unique property as the "key." Suppose product.name is unique:
    const productKey = product.name;

    // Build the card's HTML
    card.innerHTML = `
      <input
        type="checkbox"
        class="product-checkbox"
        data-name="${product.name}"
        data-img="${product.image_url[0]}"
        data-url="${product.URL}"
      >
      <img
        src="/images/ImageNotInCatalog.png"
        data-original="${product.image_url[0]}"
        data-fail="${product.image_url[1]}"
        class="lazy-load"
        alt="${product.name}"
      >
      <h3>${product.name}</h3>
      <p>${product.price}</p>
      <button onclick="window.open('${product.URL}', '_blank')">
        View Product
      </button>
    `;

    // Append the card
    productContainer.appendChild(card);

    // Identify the newly-created checkbox
    const checkbox = card.querySelector('.product-checkbox');

    // If already in the global selected set, check it
    if (selectedProductsSet.has(productKey)) {
      checkbox.checked = true;
    }

    // Keep the global set in sync whenever the checkbox changes
    checkbox.addEventListener('change', e => {
      if (e.target.checked) {
        selectedProductsSet.add(productKey);
      } else {
        selectedProductsSet.delete(productKey);
      }
    });
  });

  // After all cards are appended, call lazyLoadImages once
  lazyLoadImages();
}

// ==================
// LAZY LOAD IMAGES
// ==================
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

// ==================
// FILTER BY CATEGORY
// ==================
function filterProductsByCategory(category) {
  const filtered = products.filter(product => product.stores.includes(category));
  renderProducts(filtered);
}

// ==================
// SEARCH
// ==================
searchInput.addEventListener('input', () => {
  const searchText = searchInput.value.toLowerCase();
  const filtered = products.filter(p => p.name.toLowerCase().includes(searchText));
  renderProducts(filtered);
});

// ==================
// SIDEBAR CATEGORY LINKS
// ==================
document.querySelectorAll('.sidebar a').forEach(link => {
  link.addEventListener('click', (event) => {
    event.preventDefault();

    // Remove active class from all links
    document.querySelectorAll('.sidebar a').forEach(l => l.classList.remove('active'));
    // Add active class to the clicked link
    link.classList.add('active');

    const selectedCategory = link.textContent.trim();
    filterProductsByCategory(selectedCategory);
  });
});

// ==================
// SHOW ALL PRODUCTS
// ==================
showAllButton.addEventListener('click', () => {
  // Reset the active class on all sidebar links
  document.querySelectorAll('.sidebar a').forEach(l => l.classList.remove('active'));
  renderProducts(products);
});

// ===========================
// SELECTED PRODUCTS MODAL
// ===========================
const showSelectedButton = document.createElement('button');
showSelectedButton.innerText = "View";
showSelectedButton.id = "view-selected";
showSelectedButton.style.marginTop = "20px";
document.querySelector('.sidebar').appendChild(showSelectedButton);

// Build the modal
const modal = document.createElement('div');
modal.id = "selected-modal";
modal.classList.add("modal");
modal.innerHTML = `
  <div class="modal-content">
    <span class="close-modal">&times;</span>
    <h3>Selected Products</h3>
    <div id="selected-products"></div>
    <button id="copy-urls-button">Copy URLs</button>
    <button id="go-to-main">Go to Main Page with URLs</button>

  </div>
`;
document.body.appendChild(modal);

// Show the modal (button click)
showSelectedButton.addEventListener('click', () => {
  const selectedContainer = document.getElementById('selected-products');
  selectedContainer.innerHTML = "";

  // Convert the global Set to an array
  const selectedArray = Array.from(selectedProductsSet);

  // Build modal items by finding each product by name in `products`
  selectedArray.forEach(productName => {
    const productObj = products.find(p => p.name === productName);
    if (!productObj) return;

    const productItem = document.createElement('div');
    productItem.classList.add('selected-product-item');
    productItem.innerHTML = `
      <div class="selected-product-info">
        <img src="${productObj.image_url[0]}" 
             alt="${productObj.name}" 
             class="selected-product-img">
        <span>${productObj.name}</span>
      </div>
      <span class="remove-selected">&times;</span>
    `;
    selectedContainer.appendChild(productItem);

    // Remove logic
    const removeBtn = productItem.querySelector('.remove-selected');
    removeBtn.addEventListener('click', () => {
      selectedProductsSet.delete(productObj.name);
      productItem.remove();
      // Re-render the product cards so the checkbox is un-ticked
      renderProducts(products);
    });
  });

  // Display the modal
  modal.style.display = "block";
});

// Close modal event
document.querySelector(".close-modal").addEventListener("click", () => {
  modal.style.display = "none";
});

// ==================
// COPY SELECTED PRODUCT URLs
// ==================
document.addEventListener('DOMContentLoaded', () => {
  const copyButton = document.getElementById('copy-urls-button');

  copyButton.addEventListener('click', async () => {
    // All checked checkboxes
    const selectedUrls=[]
    const checkedBoxes = Array.from(selectedProductsSet);
    if (!checkedBoxes.length) {
      alert("No products selected!");
      return;
    } 
  
  // Build modal items by finding each product by name in `products`
   checkedBoxes.forEach(productName => {
    const productObj = products.find(p => p.name === productName);
   selectedUrls.push(productObj.URL);
   
    if (!productObj) return;})
  
    // Extract the URLs
    
  const urlsToCopy = selectedUrls.join("\n");
    // Copy to clipboard
    try {
      await navigator.clipboard.writeText(urlsToCopy);
      alert("Selected product URLs have been copied!");
    } catch (err) {
      console.error("Failed to copy: ", err);
      alert("Failed to copy URLs to clipboard.");
    }
  });
});
// Add a "Go to Main Page" button
goToMainPageBtn =document.getElementById("go-to-main")
goToMainPageBtn.style.marginTop = "10px";
goToMainPageBtn.style.background = "#007bff";
goToMainPageBtn.style.color = "white";
goToMainPageBtn.style.padding = "10px 15px";
goToMainPageBtn.style.border = "none";
goToMainPageBtn.style.borderRadius = "5px";
goToMainPageBtn.style.cursor = "pointer";
goToMainPageBtn.style.display = "block";
goToMainPageBtn.style.width = "40%";


// Handle the redirect on button click
document.addEventListener('DOMContentLoaded', () => {
  goToMainPageBtn.addEventListener('click', async () => {
    // All checked checkboxes
    const selectedUrls=[]
    const checkedBoxes = Array.from(selectedProductsSet);
    if (!checkedBoxes.length) {
      alert("No products selected!");
      return;
    } 
  // Build modal items by finding each product by name in `products`
   checkedBoxes.forEach(productName => {
    
    const productObj = products.find(p => p.name === productName);
   selectedUrls.push(productObj.URL);
   
    if (!productObj) return;})
  
  const urlsToCopy = selectedUrls.join("\n");

    // Redirect to main page with form data
    const form = document.createElement('form');
    form.method = "POST";
    form.action = "/"; // Main page route
    form.style.display = "none";
    const inputField = document.createElement('textarea');
    inputField.name = "product_urls";
    inputField.value = urlsToCopy// Each URL on a new line
    form.appendChild(inputField);

    document.body.appendChild(form);
    form.submit();
});
});
// ==================
// LOAD PRODUCTS FROM ENDPOINT
// ==================
async function loadProducts(endpoint = PRODUCTS_ENDPOINT) {
  try {
    const response = await fetch(endpoint);
    if (!response.ok) {
      throw new Error(`HTTP ${response.status} - ${response.statusText}`);
    }
    const data = await response.json();
    
    // 'data' could be an object with product IDs as keys
    // or an array. If it's an object, do:
    products =  Object.values(data);

    renderProducts(products);
  } catch (err) {
    console.error("Error loading products:", err);
  }
}

document.addEventListener("DOMContentLoaded", () => {
  loadProducts(); // loads from PRODUCTS_ENDPOINT by default
});

// ==================
// SYNC LOGIC
// ==================
let pollInterval = null;

// On page load, check localStorage for last synced
document.addEventListener('DOMContentLoaded', () => {
  const storedLastSynced = localStorage.getItem('lastSynced');
  if (storedLastSynced) {
    lastSyncedLabel.textContent = `Last synced: ${storedLastSynced}`;
  }
  // Also see if there's an active scrape in progress
  checkSyncStatus(); 
});

syncButton.addEventListener('click', async () => {
  // Start new scraping job
  try {
    const response = await fetch('/sync', {
      method: 'POST'
    });
    const result = await response.json();

    if (response.ok) {
      // Show progress container and reset bar
      progressContainer.style.display = 'block';
      progressBar.style.width = '0%';
      syncStatusText.textContent = "Scraping started...";

      // Start polling
      if (pollInterval) clearInterval(pollInterval);
      pollInterval = setInterval(checkSyncStatus, 1000);
    } else {
      alert(`Error starting sync: ${result.message}`);
    }
  } catch (err) {
    console.error(err);
    alert("Could not reach the sync endpoint. Is Flask server running?");
  }
});

async function checkSyncStatus() {
  try {
    console.log('Checking sync status...');
    const response = await fetch('/sync-status');
    const data = await response.json();

    if (!response.ok) {
      console.error("Error fetching sync status:", data.message);
      return;
    }
    const { status, progress, total, message } = data;

    syncStatusText.textContent = message || "";

    if (status === "running") {
      // show the bar if not visible
      progressContainer.style.display = 'block';
      if (total > 0) {
        const pct = Math.round((progress / total) * 100);
        progressBar.style.width = pct + '%';
      }
      // If we haven't started polling, start now
      if (!pollInterval) {
        pollInterval = setInterval(checkSyncStatus, 1000);
      }
    } else if (status === "done") {
      // set bar to 100%
      progressBar.style.width = '100%';

      // stop polling
      if (pollInterval) {
        clearInterval(pollInterval);
        pollInterval = null;
      }
      syncStatusText.textContent = message || "Scrape complete!";

      // update last synced
      const now = new Date().toLocaleString('en-GB', { 
        year: '2-digit', 
        month: '2-digit', 
        day: '2-digit', 
        hour: '2-digit', 
        minute: '2-digit', 
        hour12: false 
      });
      lastSyncedLabel.textContent = `Last synced: ${now}`;
      localStorage.setItem('lastSynced', now);
    } else {
      // idle or unknown
      progressBar.style.width = '0%';
      progressContainer.style.display = 'none';
      if (pollInterval) {
        clearInterval(pollInterval);
        pollInterval = null;
      }
    }
  } catch (err) {
    console.error("Error checking sync status:", err);
    // if there's an error, stop polling
    if (pollInterval) {
      clearInterval(pollInterval);
      pollInterval = null;
    }
  }
}

// ===============================
// COMPARE VERSIONS MODAL LOGIC
// ===============================

document.addEventListener('DOMContentLoaded', function() {
  const compareVersionsBtn = document.getElementById('compareVersionsBtn');
  const compareVersionA = document.getElementById('compareVersionA');
  const compareVersionB = document.getElementById('compareVersionB');
  const runCompareBtn = document.getElementById('runCompareBtn');
  const compareTabs = document.getElementById('compareTabs');
  const compareResults = document.getElementById('compareResults');

  // Helper: Render product cards for a list of product objects
  function renderCompareProductCards(productsArr, containerId) {
    const container = document.getElementById(containerId);
    if (!productsArr || !productsArr.length) {
      container.innerHTML = '<p class="text-muted">No products in this category.</p>';
      return;
    }
    let html = '<div class="product-grid">';
    productsArr.forEach(product => {
      html += `<div class="product-card">
        <img src="${product.image_url && product.image_url.length ? product.image_url[0] : '/images/ImageNotInCatalog.png'}" alt="${product.name}" style="height: 200px; object-fit: cover; width: 100%; border-radius: 5px;">
        <h3>${product.name}</h3>
        <p>${product.price ? product.price : ''}</p>
        <button onclick="window.open('${product.URL}','_blank')">View Product</button>
      </div>`;
    });
    html += '</div>';
    container.innerHTML = html;
  }

  // Enhance: Run Comparison and render product cards
  if (runCompareBtn) {
    runCompareBtn.addEventListener('click', async () => {
      const versionA = compareVersionA.value;
      const versionB = compareVersionB.value;
      if (!versionA || !versionB) {
        alert('Please select both versions to compare.');
        return;
      }
      try {
        const response = await fetch(`/products/compare?versionA=${versionA}&versionB=${versionB}`);
        if (!response.ok) {
          alert('Error running comparison');
          return;
        }
        const data = await response.json();
        // Expecting: { added: [...], removed: [...], changed: [...] }
        // Each array should be a list of product objects
        renderCompareProductCards(data.added, 'compare-added');
        renderCompareProductCards(data.removed, 'compare-removed');
        renderCompareProductCards(data.changed, 'compare-changed');
      } catch (err) {
        alert('Error running comparison: ' + err);
      }
    });
  }
});

