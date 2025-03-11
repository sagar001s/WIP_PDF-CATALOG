const productContainer = document.getElementById('product-container');
const searchInput = document.querySelector('.search-bar');
const productCountDisplay = document.getElementById('product-count');
const showAllButton = document.getElementById('show-all-button');
// Global set of selected product names (or IDs)
const selectedProductsSet = new Set();

let products = [];
const selectedProducts = [];

// Store name to URL mapping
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

// Load JSON data

// Render products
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
  
      // Append the card to the container
      productContainer.appendChild(card);
  
      // Identify the newly-created checkbox
      const checkbox = card.querySelector('.product-checkbox');
  
      // Check if this product is already in the global selected set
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
  


// Lazy load images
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

// Filter products by category
function filterProductsByCategory(category) {
  const filteredProducts = products.filter(product => product.stores.includes(category));
  renderProducts(filteredProducts);
}

// Search functionality
searchInput.addEventListener('input', () => {
    const searchText = searchInput.value.toLowerCase();
    const filteredProducts = products.filter(p => p.name.toLowerCase().includes(searchText));
    renderProducts(filteredProducts);
});

// Sidebar category filter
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

// Show all products button
showAllButton.addEventListener('click', () => {
    // Reset the active class on all sidebar links
    document.querySelectorAll('.sidebar a').forEach(l => l.classList.remove('active'));
    
    renderProducts(products);
});

// Show selected products in a pop-up modal
const showSelectedButton = document.createElement('button');
showSelectedButton.innerText = "View";
showSelectedButton.id = "view-selected";
showSelectedButton.style.marginTop = "20px";
document.querySelector('.sidebar').appendChild(showSelectedButton);

const modal = document.createElement('div');
modal.id = "selected-modal";
modal.classList.add("modal");
modal.innerHTML = `
    <div class="modal-content">
        <span class="close-modal">&times;</span>
        <h3>Selected Products</h3>
        <div id="selected-products"></div>
        <button id="copy-urls-button">Copy URLs</button>
    </div>
`;
document.body.appendChild(modal);

showSelectedButton.addEventListener('click', () => {
    const selectedContainer = document.getElementById('selected-products');
    selectedContainer.innerHTML = "";
  
    // Instead of scanning the DOM, we can directly use selectedProductsSet
    const selectedArray = Array.from(selectedProductsSet);
  
    // Build modal items based on the global 'products' array
    // (We need to match the productKey, e.g. product.name)
    selectedArray.forEach(productName => {
      // Find the actual product object in 'products'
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
  
      // Remove logic:
      const removeBtn = productItem.querySelector('.remove-selected');
      removeBtn.addEventListener('click', () => {
        selectedProductsSet.delete(productObj.name); // remove from global Set
        productItem.remove(); // remove from modal
        // optional: re-render the current page if you want to uncheck it too:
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

document.addEventListener('DOMContentLoaded', () => {
    // ...
    
    const copyButton = document.getElementById('copy-urls-button');
    copyButton.addEventListener('click', async () => {
        // Get all checked checkboxes
        const checkedBoxes = document.querySelectorAll('.product-checkbox:checked');
        if (!checkedBoxes.length) {
            alert("No products selected!");
            return;
        }

        // Extract the URLs from the data attributes
        const selectedUrls = Array.from(checkedBoxes).map(checkbox => {
            return checkbox.getAttribute('data-url');
        });

        // Join them with a newline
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

async function loadProducts() {
  try {
    const response = await fetch('/static/images/combined_products.json'); 
      // or an API endpoint that returns JSON
    const data = await response.json();
    products = Object.values(data);
    renderProducts(products);
  } catch (err) {
    console.error("Error loading products:", err);
  }
}

document.addEventListener("DOMContentLoaded", () => {
  loadProducts();
});

const syncButton = document.getElementById('sync-button');
const progressContainer = document.getElementById('progress-container');
const progressBar = document.getElementById('sync-progress-bar');
const syncStatusText = document.getElementById('sync-status-text');
const lastSyncedLabel = document.getElementById('last-synced');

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
    const response = await fetch('http://127.0.0.1:5000/sync', {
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
    const response = await fetch('http://127.0.0.1:5000/sync-status');
    const data = await response.json();

    // data: {status, progress, total, message}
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
      }); // Remove the comma between date and time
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
