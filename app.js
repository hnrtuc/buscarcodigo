// --- State ---
const state = {
    priceData: [], // Array of objects row-by-row
    cols: [], // Headers found in Excel
    mapping: {
        code: null,
        desc: null,
        price: null
    },
    cart: [] // New: Array to hold items in the cart
};

// --- DOM Elements ---
const views = {
    init: document.getElementById('view-init'),
    upload: document.getElementById('view-upload'),
    scanner: document.getElementById('view-scanner')
};

const fileInput = document.getElementById('file-input');
const dropZone = document.getElementById('drop-zone');
const mappingConfig = document.getElementById('mapping-config');

// New Cart DOM Elements
const cartItemsContainer = document.getElementById('cart-items');
const cartTotalElem = document.getElementById('cart-total');
const clearCartBtn = document.getElementById('clear-cart-btn');
const emptyCartMessage = document.querySelector('.empty-cart-message');

// --- Initialization ---
document.addEventListener('DOMContentLoaded', () => {
    loadFromStorage();
    setupNavigation();
});

function loadFromStorage() {
    const savedData = localStorage.getItem('productData');
    const savedMapping = localStorage.getItem('colMapping');
    const savedCart = localStorage.getItem('cart'); // New: Load cart

    if (savedData && savedMapping) {
        state.priceData = JSON.parse(savedData);
        state.mapping = JSON.parse(savedMapping);
        console.log('Loaded data:', state.priceData.length, 'rows');
        showView('scanner');
    } else {
        showView('init');
    }

    // New: Initialize cart
    if (savedCart) {
        state.cart = JSON.parse(savedCart);
        renderCart(); // Render cart after loading
    }
}

// --- Navigation & Views ---
function showView(viewName) {
    Object.values(views).forEach(el => el.classList.remove('active'));
    Object.values(views).forEach(el => el.classList.add('hidden'));

    if (views[viewName]) {
        views[viewName].classList.remove('hidden');
        // Small delay to allow display:block to apply before opacity transition
        setTimeout(() => views[viewName].classList.add('active'), 10);
    }
}

function setupNavigation() {
    document.getElementById('go-to-upload-btn').onclick = () => showView('upload');
    document.getElementById('reset-btn').onclick = () => {
        if (confirm('¿Quieres cargar una nueva lista? Se borrará la actual.')) {
            clearData();
            showView('upload');
        }
    };
}

function clearData() {
    localStorage.removeItem('productData');
    localStorage.removeItem('colMapping');
    localStorage.removeItem('cart'); // New: Clear cart from storage
    state.priceData = [];
    state.mapping = { code: null, desc: null, price: null };
    state.cart = []; // New: Clear cart in state
    renderCart(); // New: Re-render empty cart
}

// --- Excel Handling ---
fileInput.addEventListener('change', handleFileSelect);

dropZone.addEventListener('dragover', (e) => {
    e.preventDefault();
    dropZone.style.borderColor = 'var(--primary)';
});
dropZone.addEventListener('dragleave', (e) => {
    e.preventDefault();
    dropZone.style.borderColor = 'var(--glass-border)';
});
dropZone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropZone.style.borderColor = 'var(--glass-border)';
    const files = e.dataTransfer.files;
    if (files.length) processExcel(files[0]);
});

function handleFileSelect(e) {
    if (e.target.files.length) processExcel(e.target.files[0]);
}

async function processExcel(file) {
    const reader = new FileReader();
    reader.onload = (e) => {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];

        // Parse to JSON with header:1 to get array of arrays (first row = headers)
        const json = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

        if (json.length < 2) {
            alert('El archivo parece vacío o inválido.');
            return;
        }

        const headers = json[0];
        const rows = json.slice(1); // Raw data rows

        state.rawRows = rows; // Store temporarily
        state.cols = headers;

        renderMappingUI(headers);
    };
    reader.readAsArrayBuffer(file);
}

function renderMappingUI(headers) {
    mappingConfig.classList.remove('hidden');

    const createOptions = (selectedSuggestion) => {
        return headers.map((h, i) => {
            // Simple heuristic for auto-selection
            const isMatch = h.toLowerCase().includes(selectedSuggestion);
            return `<option value="${i}" ${isMatch ? 'selected' : ''}>${h}</option>`;
        }).join('');
    };

    document.getElementById('col-code').innerHTML = createOptions('cod');
    document.getElementById('col-desc').innerHTML = createOptions('desc');
    document.getElementById('col-price').innerHTML = createOptions('prec');

    document.getElementById('save-mapping-btn').onclick = saveMapping;
}

function saveMapping() {
    const codeIdx = parseInt(document.getElementById('col-code').value);
    const descIdx = parseInt(document.getElementById('col-desc').value);
    const priceIdx = parseInt(document.getElementById('col-price').value);

    // Process rows into optimized structure
    const processedData = state.rawRows.map(row => ({
        c: row[codeIdx] ? String(row[codeIdx]).trim().toUpperCase() : '',
        n: row[descIdx] || 'Sin nombre',
        p: row[priceIdx] || 0
    })).filter(item => item.c); // Filter out rows without code

    // Check for duplicates? For now just last wins or whatever
    state.priceData = processedData;
    state.mapping = { code: codeIdx, desc: descIdx, price: priceIdx };

    // Persist
    // Limitation: localStorage is size limited. If list is huge (e.g > 5MB text), this might fail.
    // For MVP we assume standard list size.
    try {
        localStorage.setItem('productData', JSON.stringify(processedData));
        localStorage.setItem('colMapping', JSON.stringify(state.mapping));
        alert(`¡Lista cargada! ${processedData.length} productos importados.`);
        showView('scanner');
    } catch (e) {
        alert('Error: La lista es demasiado grande para guardar en este dispositivo. Intenta reducirla.');
        console.error(e);
    }
}

// --- Search Logic ---
function findProduct(code) {
    if (!code) return null;
    let cleanCode = code.trim().toUpperCase();

    // 1. Try exact match first
    let product = state.priceData.find(p => p.c === cleanCode);
    if (product) return product;

    // 2. If not found, try partial matching based on length
    // We assume codes are typically "XX-DDDDDD" where DDDDDD are digits
    if (cleanCode.length >= 4 && cleanCode.length <= 6) {
        // Pad with leading zeros if necessary to ensure 6 digits for comparison
        const paddedCode = cleanCode.padStart(6, '0'); // e.g., "5976" -> "005976"

        product = state.priceData.find(p => {
            // Ensure product code in data is at least 6 characters long to avoid errors with slice
            if (p.c && p.c.length >= 6) {
                // Match the padded input code against the last 6 characters of the stored product code
                return p.c.slice(-6) === paddedCode;
            }
            return false;
        });
        if (product) return product;
    }

    // If still not found, return null
    return null;
}



// --- Scanner Logic ---
const manualBtn = document.getElementById('manual-search-btn');
const manualInput = document.getElementById('manual-code');

manualBtn.onclick = () => {
    const code = manualInput.value;
    if (code) {
        const product = findProduct(code);
        if (product) {
            addToCart(product);
        } else {
            alert(`Producto con código "${code}" no encontrado.`);
        }
        manualInput.value = ''; // Clear input after search
    }
};

// --- Cart Logic ---
function addToCart(product) {
    if (product) {
        // Assign a unique ID for removal, using current timestamp
        // Also add the current date
        const today = new Date();
        const dateString = `${today.getDate()}/${today.getMonth() + 1}/${today.getFullYear()}`;
        state.cart.push({ ...product, id: Date.now() + Math.random(), addedDate: dateString });
        renderCart();
    }
}

function removeFromCart(id) {
    state.cart = state.cart.filter(item => item.id !== id);
    renderCart();
}

function clearCart() {
    if (confirm('¿Estás seguro de que quieres vaciar el carrito?')) {
        state.cart = [];
        renderCart();
    }
}

function renderCart() {
    cartItemsContainer.innerHTML = ''; // Clear current items
    let total = 0;

    if (state.cart.length === 0) {
        emptyCartMessage.classList.remove('hidden');
    } else {
        emptyCartMessage.classList.add('hidden');
        state.cart.forEach(item => {
            total += item.p; // Sum prices

            const cartItemElem = document.createElement('div');
            cartItemElem.classList.add('cart-item');

            // Format price with comma for decimal and period for thousands
            const formattedPrice = item.p.toLocaleString('es-AR', {
                minimumFractionDigits: 2,
                maximumFractionDigits: 2
            });

            // Display with individual spans for styling
            cartItemElem.innerHTML = `
                <span class="cart-item-info">
                    <span class="cart-item-code-display">${item.c}</span> - 
                    <span class="cart-item-name-display">${item.n}</span> - 
                    <span class="cart-item-price-display">${formattedPrice}</span> - 
                    <span class="cart-item-date-display">${item.addedDate}</span>
                </span>
                <button class="cart-item-remove" data-id="${item.id}">-</button>
            `;
            cartItemElem.querySelector('.cart-item-remove').onclick = (e) => {
                removeFromCart(parseFloat(e.target.dataset.id));
            };
            cartItemsContainer.appendChild(cartItemElem);
        });
    }
    cartTotalElem.textContent = `$${total.toFixed(2)}`; // Total still uses dot
    localStorage.setItem('cart', JSON.stringify(state.cart)); // Persist cart changes
}

// Event listener for Clear Cart button
clearCartBtn.onclick = clearCart;
