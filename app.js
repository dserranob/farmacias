import jsPDF from 'jspdf';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';

// Explicitly make jsPDF available globally for jspdf-autotable to extend.
// This is a common pattern for plugins that expect to augment a global object.
window.jsPDF = jsPDF;

import autoTable from 'jspdf-autotable';

class InventorySystem {
    constructor() {
        this.products = this.loadFromStorage('products', []);
        this.movements = this.loadFromStorage('movements', []);
        this.currentEditingId = null;
        this.currentEditingMovementId = null;
        this.company = this.loadFromStorage('company', { name:'', nit:'', address:'', phone:'', email:'', website:'', logoUrl:'' });
        
        this.init();
    }

    init() {
        this.setupEventListeners();
        this.renderInventoryTable();
        this.renderMovementsTable();
        this.populateProductSelects();
        this.populateCompanyForm();
    }

    loadFromStorage(key, defaultValue) {
        try {
            const data = localStorage.getItem(key);
            return data ? JSON.parse(data) : defaultValue;
        } catch {
            return defaultValue;
        }
    }

    saveToStorage(key, data) {
        localStorage.setItem(key, JSON.stringify(data));
    }

    setupEventListeners() {
        // Navigation
        document.querySelectorAll('.nav-btn').forEach(btn => {
            btn.addEventListener('click', (e) => {
                this.switchSection(e.target.dataset.section);
            });
        });

        // Product modal
        document.getElementById('addProductBtn').addEventListener('click', () => {
            this.openProductModal();
        });

        document.getElementById('closeModal').addEventListener('click', () => {
            this.closeProductModal();
        });

        document.getElementById('cancelBtn').addEventListener('click', () => {
            this.closeProductModal();
        });

        document.getElementById('productForm').addEventListener('submit', (e) => {
            e.preventDefault();
            this.saveProduct();
        });

        // Movement modal
        document.getElementById('closeMovementModal').addEventListener('click', () => this.closeMovementModal());
        document.getElementById('cancelMovementBtn').addEventListener('click', () => this.closeMovementModal());
        document.getElementById('movementForm').addEventListener('submit', (e) => {
            e.preventDefault();
            this.saveMovement();
        });

        // Import functionality
        document.getElementById('downloadTemplateBtn').addEventListener('click', () => {
            this.downloadImportTemplate();
        });

        document.getElementById('importBtn').addEventListener('click', () => {
            document.getElementById('fileInput').click();
        });

        document.getElementById('fileInput').addEventListener('change', (e) => {
            this.importFromExcel(e.target.files[0]);
        });

        // Movement processing
        document.getElementById('processEntryBtn').addEventListener('click', () => {
            this.processEntry();
        });

        document.getElementById('processExitBtn').addEventListener('click', () => {
            this.processExit();
        });

        // Kardex
        document.getElementById('generateKardexBtn').addEventListener('click', () => {
            this.generateKardex();
        });

        // Reports
        document.getElementById('inventoryPdfBtn').addEventListener('click', () => {
            this.generateInventoryPDF();
        });

        document.getElementById('inventoryExcelBtn').addEventListener('click', () => {
            this.exportInventoryToExcel();
        });

        document.getElementById('expiryReportBtn').addEventListener('click', () => {
            this.generateExpiryReport();
        });

        document.getElementById('movementsReportBtn').addEventListener('click', () => {
            this.generateMovementsReport();
        });

        // Search and filters
        document.getElementById('searchProduct').addEventListener('input', (e) => {
            this.filterInventory(e.target.value, document.getElementById('categoryFilter').value);
        });

        document.getElementById('categoryFilter').addEventListener('change', (e) => {
            this.filterInventory(document.getElementById('searchProduct').value, e.target.value);
        });

        // Backup module
        const bFile = document.getElementById('backupFileInput');
        document.getElementById('createBackupBtn')?.addEventListener('click', () => this.downloadBackupZip());
        document.getElementById('importBackupBtn')?.addEventListener('click', () => bFile.click());
        bFile?.addEventListener('change', (e) => { const f = e.target.files[0]; if (f) this.restoreFromZip(f); e.target.value=''; });
        document.getElementById('shareBackupBtn')?.addEventListener('click', () => this.shareBackup());
    }

    switchSection(sectionId) {
        document.querySelectorAll('.section').forEach(section => {
            section.classList.remove('active');
        });
        document.querySelectorAll('.nav-btn').forEach(btn => {
            btn.classList.remove('active');
        });
        
        document.getElementById(sectionId).classList.add('active');
        document.querySelector(`[data-section="${sectionId}"]`).classList.add('active');
    }

    openProductModal(product = null) {
        const modal = document.getElementById('productModal');
        const title = document.getElementById('modalTitle');
        
        if (product) {
            title.textContent = 'Editar Producto';
            this.currentEditingId = product.id;
            this.populateProductForm(product);
        } else {
            title.textContent = 'Nuevo Producto';
            this.currentEditingId = null;
            this.clearProductForm();
        }
        
        modal.classList.add('show');
    }

    closeProductModal() {
        document.getElementById('productModal').classList.remove('show');
        this.currentEditingId = null;
    }

    populateProductForm(product) {
        document.getElementById('productCode').value = product.code;
        document.getElementById('productDescription').value = product.description;
        document.getElementById('productCategory').value = product.category;
        document.getElementById('productMinStock').value = product.minStock;
    }

    clearProductForm() {
        document.getElementById('productForm').reset();
    }

    saveProduct() {
        const formData = {
            code: document.getElementById('productCode').value.trim(),
            description: document.getElementById('productDescription').value.trim(),
            category: document.getElementById('productCategory').value,
            minStock: parseInt(document.getElementById('productMinStock').value)
        };

        // Validate
        if (!formData.code || !formData.description || !formData.category || formData.minStock < 0) {
            alert('Por favor complete todos los campos correctamente');
            return;
        }

        if (this.currentEditingId) {
            // Update existing product
            const productIndex = this.products.findIndex(p => p.id === this.currentEditingId);
            if (productIndex !== -1) {
                this.products[productIndex] = {
                    ...this.products[productIndex],
                    ...formData
                };
            }
        } else {
            // Check if code already exists
            if (this.products.some(p => p.code === formData.code)) {
                alert('Ya existe un producto con este código');
                return;
            }

            // Add new product
            const newProduct = {
                id: Date.now().toString(),
                ...formData,
                currentStock: 0,
                averageCost: 0,
                lots: []
            };
            this.products.push(newProduct);
        }

        this.saveToStorage('products', this.products);
        this.renderInventoryTable();
        this.populateProductSelects();
        this.closeProductModal();
    }

    deleteProduct(productId) {
        if (confirm('¿Está seguro de eliminar este producto?')) {
            this.products = this.products.filter(p => p.id !== productId);
            this.saveToStorage('products', this.products);
            this.renderInventoryTable();
            this.populateProductSelects();
        }
    }

    renderInventoryTable() {
        const tbody = document.getElementById('inventoryTableBody');
        tbody.innerHTML = '';

        this.products.forEach(product => {
            const row = document.createElement('tr');
            
            // Check expiry status
            const nearExpiry = this.checkNearExpiry(product);
            const stockStatus = this.getStockStatus(product);
            
            row.innerHTML = `
                <td>${product.code}</td>
                <td>${product.description}</td>
                <td>${this.getCategoryName(product.category)}</td>
                <td>
                    <span class="status-badge ${stockStatus.class}">
                        ${product.currentStock}
                    </span>
                </td>
                <td>${product.minStock}</td>
                <td>${product.averageCost.toFixed(2)}</td>
                <td>${this.getLatestLot(product)}</td>
                <td class="${nearExpiry ? 'status-expired' : ''}">${this.getLatestExpiry(product)}</td>
                <td>
                    <button class="action-btn edit" onclick="app.openProductModal(${JSON.stringify(product).replace(/"/g, '&quot;')})">
                        <i class="fas fa-edit"></i>
                    </button>
                    <button class="action-btn delete" onclick="app.deleteProduct('${product.id}')">
                        <i class="fas fa-trash"></i>
                    </button>
                </td>
            `;
            tbody.appendChild(row);
        });
    }

    getStockStatus(product) {
        if (product.currentStock <= 0) {
            return { class: 'status-expired', text: 'Sin stock' };
        } else if (product.currentStock <= product.minStock) {
            return { class: 'status-low', text: 'Stock bajo' };
        }
        return { class: 'status-ok', text: 'Stock normal' };
    }

    checkNearExpiry(product) {
        if (!product.lots || product.lots.length === 0) return false;
        
        const today = new Date();
        const thirtyDaysFromNow = new Date();
        thirtyDaysFromNow.setDate(today.getDate() + 30);
        
        return product.lots.some(lot => {
            if (lot.quantity > 0 && lot.expiryDate) {
                const expiryDate = new Date(lot.expiryDate);
                return expiryDate <= thirtyDaysFromNow;
            }
            return false;
        });
    }

    getLatestLot(product) {
        if (!product.lots || product.lots.length === 0) return '-';
        const activeLots = product.lots.filter(lot => lot.quantity > 0);
        return activeLots.length > 0 ? activeLots[activeLots.length - 1].lot : '-';
    }

    getLatestExpiry(product) {
        if (!product.lots || product.lots.length === 0) return '-';
        const activeLots = product.lots.filter(lot => lot.quantity > 0);
        if (activeLots.length === 0) return '-';
        
        const latestLot = activeLots[activeLots.length - 1];
        return latestLot.expiryDate ? new Date(new Date(latestLot.expiryDate).getTime() + new Date(latestLot.expiryDate).getTimezoneOffset() * 60000).toLocaleDateString() : '-';
    }

    getCategoryName(category) {
        const categories = {
            'antibioticos': 'Antibióticos',
            'analgesicos': 'Analgésicos',
            'vitaminas': 'Vitaminas',
            'otros': 'Otros'
        };
        return categories[category] || category;
    }

    filterInventory(searchTerm, category) {
        const tbody = document.getElementById('inventoryTableBody');
        const rows = tbody.querySelectorAll('tr');
        
        rows.forEach(row => {
            const description = row.cells[1].textContent.toLowerCase();
            const productCategory = row.cells[2].textContent.toLowerCase();
            
            const matchesSearch = description.includes(searchTerm.toLowerCase());
            const matchesCategory = !category || productCategory.includes(this.getCategoryName(category).toLowerCase());
            
            row.style.display = matchesSearch && matchesCategory ? '' : 'none';
        });
    }

    populateProductSelects() {
        const selects = [
            document.getElementById('productSelect'),
            document.getElementById('productSelectExit'),
            document.getElementById('kardexProductSelect')
        ];

        selects.forEach(select => {
            const currentValue = select.value;
            select.innerHTML = '<option value="">Seleccionar producto</option>';
            
            this.products.forEach(product => {
                const option = document.createElement('option');
                option.value = product.id;
                option.textContent = `${product.code} - ${product.description}`;
                select.appendChild(option);
            });
            
            if (currentValue) select.value = currentValue;
        });
    }

    processEntry() {
        const productId = document.getElementById('productSelect').value;
        const quantity = parseInt(document.getElementById('quantityEntry').value);
        const unitCost = parseFloat(document.getElementById('unitCostEntry').value);
        const document_num = document.getElementById('documentEntry').value.trim();
        const lot = document.getElementById('lotEntry').value.trim();
        const expiryDate = document.getElementById('expiryEntry').value;

        if (!productId || !quantity || !unitCost || !document_num || !lot) {
            alert('Por favor complete todos los campos obligatorios');
            return;
        }

        const product = this.products.find(p => p.id === productId);
        if (!product) {
            alert('Producto no encontrado');
            return;
        }

        // Calculate new average cost (weighted average)
        const currentTotal = product.currentStock * product.averageCost;
        const newTotal = quantity * unitCost;
        const newStock = product.currentStock + quantity;
        const newAverageCost = newStock > 0 ? (currentTotal + newTotal) / newStock : 0;

        // Update product
        product.currentStock = newStock;
        product.averageCost = newAverageCost;

        // Add or update lot
        if (!product.lots) product.lots = [];
        const existingLotIndex = product.lots.findIndex(l => l.lot === lot);
        
        if (existingLotIndex !== -1) {
            product.lots[existingLotIndex].quantity += quantity;
        } else {
            product.lots.push({
                lot: lot,
                quantity: quantity,
                expiryDate: expiryDate,
                unitCost: unitCost
            });
        }

        // Record movement
        const movement = {
            id: Date.now().toString(),
            date: new Date().toISOString(),
            productId: productId,
            productCode: product.code,
            productDescription: product.description,
            type: 'Entrada',
            quantity: quantity,
            unitCost: unitCost,
            totalCost: quantity * unitCost,
            document: document_num,
            lot: lot,
            expiryDate: expiryDate
        };

        this.movements.push(movement);

        // Save and update UI
        this.saveToStorage('products', this.products);
        this.saveToStorage('movements', this.movements);
        
        this.renderInventoryTable();
        this.renderMovementsTable();
        
        // Clear form
        document.getElementById('productSelect').value = '';
        document.getElementById('quantityEntry').value = '';
        document.getElementById('unitCostEntry').value = '';
        document.getElementById('documentEntry').value = '';
        document.getElementById('lotEntry').value = '';
        document.getElementById('expiryEntry').value = '';

        alert('Entrada procesada correctamente');
    }

    processExit() {
        const productId = document.getElementById('productSelectExit').value;
        const quantity = parseInt(document.getElementById('quantityExit').value);
        const document_num = document.getElementById('documentExit').value.trim();

        if (!productId || !quantity || !document_num) {
            alert('Por favor complete todos los campos');
            return;
        }

        const product = this.products.find(p => p.id === productId);
        if (!product) {
            alert('Producto no encontrado');
            return;
        }

        if (product.currentStock < quantity) {
            alert('Stock insuficiente');
            return;
        }

        // Use FIFO for lot management, BUT for recording purposes only. The average cost is already set.
        const lotsUsed = this.getLotsForExit(product, quantity);
        
        // Update product stock
        product.currentStock -= quantity;

        // Record movement
        const movement = {
            id: Date.now().toString(),
            date: new Date().toISOString(),
            productId: productId,
            productCode: product.code,
            productDescription: product.description,
            type: 'Salida',
            quantity: quantity,
            unitCost: product.averageCost, // Salidas se valoran al costo promedio
            totalCost: quantity * product.averageCost,
            document: document_num,
            lot: lotsUsed, // Store which lots were affected
            expiryDate: '-'
        };

        this.movements.push(movement);

        // Save and update UI
        this.saveToStorage('products', this.products);
        this.saveToStorage('movements', this.movements);
        
        this.renderInventoryTable();
        this.renderMovementsTable();
        
        // Clear form
        document.getElementById('productSelectExit').value = '';
        document.getElementById('quantityExit').value = '';
        document.getElementById('documentExit').value = '';

        alert('Salida procesada correctamente');
    }

    processExitFIFO(product, quantity) {
        if (!product.lots) return;

        let remainingQuantity = quantity;
        
        // Sort lots by expiry date (FIFO)
        product.lots.sort((a, b) => {
            if (!a.expiryDate) return 1;
            if (!b.expiryDate) return -1;
            return new Date(a.expiryDate) - new Date(b.expiryDate);
        });

        for (let lot of product.lots) {
            if (remainingQuantity <= 0) break;
            
            if (lot.quantity > 0) {
                const quantityFromLot = Math.min(lot.quantity, remainingQuantity);
                lot.quantity -= quantityFromLot;
                remainingQuantity -= quantityFromLot;
            }
        }

        // Remove empty lots
        product.lots = product.lots.filter(lot => lot.quantity > 0);
    }
    
    getLotsForExit(product, quantity) {
        if (!product.lots) return '-';
        let remainingQuantity = quantity;
        const lotsUsed = [];
        
        const tempLots = JSON.parse(JSON.stringify(product.lots));
        tempLots.sort((a, b) => {
            if (!a.expiryDate) return 1;
            if (!b.expiryDate) return -1;
            return new Date(a.expiryDate) - new Date(b.expiryDate);
        });

        for (let lot of tempLots) {
            if (remainingQuantity <= 0) break;
            if (lot.quantity > 0) {
                const quantityFromLot = Math.min(lot.quantity, remainingQuantity);
                lotsUsed.push(`${lot.lot}(${quantityFromLot})`);
                remainingQuantity -= quantityFromLot;
            }
        }
        return lotsUsed.join(', ') || '-';
    }

    renderMovementsTable() {
        const tbody = document.getElementById('movementsTableBody');
        tbody.innerHTML = '';

        // Show recent movements first
        const sortedMovements = [...this.movements].sort((a, b) => new Date(b.date) - new Date(a.date));

        sortedMovements.forEach(movement => {
            const row = document.createElement('tr');
            row.innerHTML = `
                <td>${new Date(movement.date).toLocaleString()}</td>
                <td>${movement.productCode}</td>
                <td>${movement.productDescription}</td>
                <td>
                    <span class="status-badge ${movement.type === 'Entrada' ? 'status-ok' : 'status-low'}">
                        ${movement.type}
                    </span>
                </td>
                <td>${movement.quantity}</td>
                <td>${movement.unitCost.toFixed(2)}</td>
                <td>${movement.totalCost.toFixed(2)}</td>
                <td>${movement.document}</td>
                <td>${movement.lot}</td>
                <td>
                    <button class="action-btn edit" onclick="app.openMovementModal('${movement.id}')">
                        <i class="fas fa-edit"></i>
                    </button>
                    <button class="action-btn delete" onclick="app.deleteMovement('${movement.id}')">
                        <i class="fas fa-trash"></i>
                    </button>
                </td>
            `;
            tbody.appendChild(row);
        });
    }

    generateKardex() {
        const productId = document.getElementById('kardexProductSelect').value;
        if (!productId) {
            alert('Por favor seleccione un producto');
            return;
        }

        const product = this.products.find(p => p.id === productId);
        if (!product) {
            alert('Producto no encontrado');
            return;
        }

        // Get all movements for this product
        const productMovements = this.movements
            .filter(m => m.productId === productId)
            .sort((a, b) => new Date(a.date) - new Date(b.date));

        // Calculate kardex with weighted average
        const kardexData = this.calculateWeightedAverageKardex(productMovements);

        // Display kardex
        this.displayKardex(product, kardexData);
    }

    calculateWeightedAverageKardex(movements) {
        const kardex = [];
        let balance = { quantity: 0, unitCost: 0, total: 0 };

        movements.forEach(movement => {
            const entry = {
                date: new Date(movement.date).toLocaleDateString(),
                detail: movement.type,
                document: movement.document,
                entryQty: movement.type === 'Entrada' ? movement.quantity : '',
                entryCost: movement.type === 'Entrada' ? movement.unitCost.toFixed(2) : '',
                entryTotal: movement.type === 'Entrada' ? movement.totalCost.toFixed(2) : '',
                exitQty: movement.type === 'Salida' ? movement.quantity : '',
                exitCost: movement.type === 'Salida' ? movement.unitCost.toFixed(2) : '',
                exitTotal: movement.type === 'Salida' ? movement.totalCost.toFixed(2) : '',
                balanceQty: 0,
                balanceCost: 0,
                balanceTotal: 0
            };

            if (movement.type === 'Entrada') {
                // Weighted average calculation
                const newTotal = balance.total + movement.totalCost;
                const newQuantity = balance.quantity + movement.quantity;
                const newUnitCost = newQuantity > 0 ? newTotal / newQuantity : 0;
                
                balance = {
                    quantity: newQuantity,
                    unitCost: newUnitCost,
                    total: newTotal
                };
            } else {
                // Exit
                balance.quantity -= movement.quantity;
                balance.total = balance.quantity * balance.unitCost;
            }

            entry.balanceQty = balance.quantity;
            entry.balanceCost = balance.unitCost.toFixed(2);
            entry.balanceTotal = balance.total.toFixed(2);

            kardex.push(entry);
        });

        return kardex;
    }

    displayKardex(product, kardexData) {
        document.getElementById('kardexProductName').textContent = product.description;
        document.getElementById('kardexProductCode').textContent = `Código: ${product.code}`;
        
        const tbody = document.getElementById('kardexTableBody');
        tbody.innerHTML = '';

        kardexData.forEach(entry => {
            const row = document.createElement('tr');
            row.innerHTML = `
                <td>${entry.date}</td>
                <td>${entry.detail}</td>
                <td>${entry.document}</td>
                <td>${entry.entryQty}</td>
                <td>${entry.entryCost}</td>
                <td>${entry.entryTotal}</td>
                <td>${entry.exitQty}</td>
                <td>${entry.exitCost}</td>
                <td>${entry.exitTotal}</td>
                <td>${entry.balanceQty}</td>
                <td>${entry.balanceCost}</td>
                <td>${entry.balanceTotal}</td>
            `;
            tbody.appendChild(row);
        });

        document.getElementById('kardexContent').style.display = 'block';
    }

    recalculateProductState(productId) {
        const product = this.products.find(p => p.id === productId);
        if (!product) return;

        // 1. Reset product state
        product.currentStock = 0;
        product.averageCost = 0;
        product.lots = [];
        
        // 2. Get all movements for this product and sort by date
        const productMovements = this.movements
            .filter(m => m.productId === productId)
            .sort((a, b) => new Date(a.date) - new Date(b.date));
            
        // 3. Re-process each movement
        productMovements.forEach(movement => {
            if (movement.type === 'Entrada') {
                // Weighted average calculation
                const currentTotal = product.currentStock * product.averageCost;
                const newTotal = movement.quantity * movement.unitCost;
                const newStock = product.currentStock + movement.quantity;
                product.averageCost = newStock > 0 ? (currentTotal + newTotal) / newStock : 0;
                product.currentStock = newStock;
                
                // Add or update lot
                const existingLotIndex = product.lots.findIndex(l => l.lot === movement.lot);
                if (existingLotIndex !== -1) {
                    product.lots[existingLotIndex].quantity += movement.quantity;
                } else {
                    product.lots.push({
                        lot: movement.lot,
                        quantity: movement.quantity,
                        expiryDate: movement.expiryDate,
                        unitCost: movement.unitCost
                    });
                }

            } else { // Salida
                product.currentStock -= movement.quantity;
                // Use FIFO for lot management
                this.processExitFIFO(product, movement.quantity);
            }
        });
    }

    downloadImportTemplate() {
        const templateData = [
            {
                codigo: 'P-001',
                descripcion: 'Paracetamol 500mg (Ejemplo)',
                categoria: 'analgesicos',
                stockMinimo: 10
            },
            {
                codigo: 'A-002',
                descripcion: 'Amoxicilina 250mg (Ejemplo)',
                categoria: 'antibioticos',
                stockMinimo: 20
            }
        ];

        const worksheet = XLSX.utils.json_to_sheet(templateData, {
            header: ['codigo', 'descripcion', 'categoria', 'stockMinimo']
        });
        
        // Add a note/instruction in the worksheet
        XLSX.utils.sheet_add_aoa(worksheet, [['NOTA: Las categorías válidas son: antibioticos, analgesicos, vitaminas, otros.']], { origin: 'A4' });

        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, 'PlantillaProductos');
        
        XLSX.writeFile(workbook, 'plantilla_importacion_productos.xlsx');
    }

    importFromExcel(file) {
        if (!file) return;

        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                const worksheet = workbook.Sheets[workbook.SheetNames[0]];
                const jsonData = XLSX.utils.sheet_to_json(worksheet);

                let importedCount = 0;
                let errorCount = 0;

                jsonData.forEach(row => {
                    try {
                        if (row.codigo && row.descripcion) {
                            // Check if product already exists
                            const existingProduct = this.products.find(p => p.code === row.codigo);
                            
                            if (!existingProduct) {
                                const newProduct = {
                                    id: Date.now().toString() + Math.random(),
                                    code: row.codigo.toString(),
                                    description: row.descripcion.toString(),
                                    category: row.categoria || 'otros',
                                    minStock: parseInt(row.stockMinimo) || 0,
                                    currentStock: 0,
                                    averageCost: 0,
                                    lots: []
                                };
                                
                                this.products.push(newProduct);
                                importedCount++;
                            }
                        }
                    } catch (err) {
                        errorCount++;
                    }
                });

                this.saveToStorage('products', this.products);
                this.renderInventoryTable();
                this.populateProductSelects();

                alert(`Importación completada:\n${importedCount} productos importados\n${errorCount} errores`);
            } catch (error) {
                alert('Error al procesar el archivo Excel');
                console.error(error);
            }
        };
        reader.readAsArrayBuffer(file);
    }

    populateCompanyForm(reset = false) {
        const c = reset ? { name:'', nit:'', address:'', phone:'', email:'', website:'', logoUrl:'' } : this.company;
        document.getElementById('companyName').value = c.name || '';
        document.getElementById('companyNIT').value = c.nit || '';
        document.getElementById('companyAddress').value = c.address || '';
        document.getElementById('companyPhone').value = c.phone || '';
        document.getElementById('companyEmail').value = c.email || '';
        document.getElementById('companyWebsite').value = c.website || '';
        document.getElementById('companyLogoUrl').value = c.logoUrl || '';
        this.updateCompanyPreview();
    }

    updateCompanyPreview() {
        const name = document.getElementById('companyName').value.trim() || 'Sin nombre';
        const nit = document.getElementById('companyNIT').value.trim() || '-';
        const address = document.getElementById('companyAddress').value.trim();
        const phone = document.getElementById('companyPhone').value.trim();
        const email = document.getElementById('companyEmail').value.trim();
        const website = document.getElementById('companyWebsite').value.trim();
        const logoUrl = document.getElementById('companyLogoUrl').value.trim();
        document.getElementById('companyPreviewName').textContent = name;
        document.getElementById('companyPreviewNIT').textContent = `NIT: ${nit}`;
        document.getElementById('companyPreviewContact').textContent = [address, phone, email || website].filter(Boolean).join(' • ') || '-';
        const img = document.getElementById('companyLogoPreview');
        img.src = logoUrl || '';
    }

    saveCompanyData() {
        const next = {
            name: document.getElementById('companyName').value.trim(),
            nit: document.getElementById('companyNIT').value.trim(),
            address: document.getElementById('companyAddress').value.trim(),
            phone: document.getElementById('companyPhone').value.trim(),
            email: document.getElementById('companyEmail').value.trim(),
            website: document.getElementById('companyWebsite').value.trim(),
            logoUrl: document.getElementById('companyLogoUrl').value.trim()
        };
        if (!next.name) { alert('El nombre de la empresa es obligatorio'); return; }
        this.company = next;
        this.saveToStorage('company', this.company);
        this.updateCompanyPreview();
        alert('Datos de la empresa guardados correctamente');
    }

    addPdfHeader(doc, title, subtitle = '') {
        const c = this.company || {};
        const pageW = doc.internal.pageSize.getWidth();
        doc.setFontSize(12); doc.text(c.name || 'Empresa', 14, 14);
        doc.setFontSize(8); doc.text([`NIT: ${c.nit || '-'}`, c.address || '', `${c.phone || ''} ${c.email ? ' • ' + c.email : ''}`].filter(Boolean), 14, 18, { baseline: 'top' });
        doc.setFontSize(16); doc.text(title, pageW/2, 14, { align: 'center' });
        doc.setFontSize(10); if (subtitle) doc.text(subtitle, pageW/2, 20, { align: 'center' });
        doc.setFontSize(9); doc.text(`Fecha: ${new Date().toLocaleDateString()}`, pageW - 14, 14, { align: 'right' });
        return 32;
    }

    addPageNumbers(doc) {
        const total = doc.getNumberOfPages(); doc.setFontSize(8);
        for (let i = 1; i <= total; i++) {
            doc.setPage(i);
            doc.text(`Página ${i} de ${total}`, doc.internal.pageSize.getWidth() - 14, doc.internal.pageSize.getHeight() - 10, { align: 'right' });
        }
    }

    generateInventoryPDF() {
        const doc = new jsPDF();
        const startY = this.addPdfHeader(doc, 'Reporte de Inventario', 'Inventario actual');
        
        // Prepare table data
        const tableData = this.products.map(product => [
            product.code,
            product.description,
            this.getCategoryName(product.category),
            product.currentStock.toString(),
            product.averageCost.toFixed(2),
            this.getLatestLot(product),
            this.getLatestExpiry(product)
        ]);

        autoTable(doc, {
            startY: startY,
            head: [['Código', 'Descripción', 'Categoría', 'Stock', 'Costo Prom.', 'Lote', 'Vencimiento']],
            body: tableData,
            margin: { top: startY, right: 14, bottom: 16, left: 14 },
            styles: { fontSize: 8, cellPadding: 2 },
            headStyles: { fillColor: [59, 130, 246], halign: 'center' },
            bodyStyles: { valign: 'middle' },
            theme: 'grid'
        });
        this.addPageNumbers(doc);
        doc.save('reporte-inventario.pdf');
    }

    exportInventoryToExcel() {
        const data = this.products.map(product => ({
            'Código': product.code,
            'Descripción': product.description,
            'Categoría': this.getCategoryName(product.category),
            'Stock Actual': product.currentStock,
            'Stock Mínimo': product.minStock,
            'Costo Promedio': product.averageCost.toFixed(2),
            'Lote Actual': this.getLatestLot(product),
            'Fecha Vencimiento': this.getLatestExpiry(product)
        }));

        const worksheet = XLSX.utils.json_to_sheet(data);
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, 'Inventario');
        
        XLSX.writeFile(workbook, 'inventario.xlsx');
    }

    generateExpiryReport() {
        const today = new Date();
        const thirtyDaysFromNow = new Date();
        thirtyDaysFromNow.setDate(today.getDate() + 30);

        const expiringProducts = [];

        this.products.forEach(product => {
            if (product.lots && product.lots.length > 0) {
                product.lots.forEach(lot => {
                    if (lot.quantity > 0 && lot.expiryDate) {
                        const expiryDate = new Date(lot.expiryDate);
                        if (expiryDate <= thirtyDaysFromNow) {
                            const daysToExpiry = Math.ceil((expiryDate - today) / (1000 * 60 * 60 * 24));
                            expiringProducts.push({
                                code: product.code,
                                description: product.description,
                                lot: lot.lot,
                                quantity: lot.quantity,
                                expiryDate: lot.expiryDate,
                                daysToExpiry: daysToExpiry
                            });
                        }
                    }
                });
            }
        });

        if (expiringProducts.length === 0) {
            alert('No hay productos próximos a vencer en los próximos 30 días');
            return;
        }

        const doc = new jsPDF();
        const startY = this.addPdfHeader(doc, 'Productos Próximos a Vencer', 'Próximos 30 días');
        
        const tableData = expiringProducts.map(item => [
            item.code,
            item.description,
            item.lot,
            item.quantity.toString(),
            new Date(item.expiryDate).toLocaleDateString(),
            item.daysToExpiry.toString()
        ]);

        autoTable(doc, {
            startY: startY,
            head: [['Código', 'Descripción', 'Lote', 'Cantidad', 'Vencimiento', 'Días Restantes']],
            body: tableData,
            margin: { top: startY, right: 14, bottom: 16, left: 14 },
            styles: { fontSize: 8, cellPadding: 2 },
            headStyles: { fillColor: [251, 191, 36], halign: 'center' },
            bodyStyles: { valign: 'middle' },
            theme: 'grid'
        });
        this.addPageNumbers(doc);
        doc.save('productos-por-vencer.pdf');
    }

    generateMovementsReport() {
        const startDate = document.getElementById('startDate').value;
        const endDate = document.getElementById('endDate').value;

        if (!startDate || !endDate) {
            alert('Por favor seleccione el rango de fechas');
            return;
        }

        const start = new Date(startDate);
        const end = new Date(endDate);
        end.setHours(23, 59, 59);

        const filteredMovements = this.movements.filter(movement => {
            const movementDate = new Date(movement.date);
            return movementDate >= start && movementDate <= end;
        });

        if (filteredMovements.length === 0) {
            alert('No se encontraron movimientos en el período seleccionado');
            return;
        }

        const doc = new jsPDF({ orientation: 'landscape' });
        const startY = this.addPdfHeader(doc, 'Reporte de Movimientos', `Período: ${start.toLocaleDateString()} - ${end.toLocaleDateString()}`);
        
        const tableData = filteredMovements.map(movement => [
            new Date(movement.date).toLocaleDateString(),
            movement.productCode,
            movement.productDescription,
            movement.type,
            movement.quantity.toString(),
            movement.unitCost.toFixed(2),
            movement.totalCost.toFixed(2),
            movement.document
        ]);

        autoTable(doc, {
            startY: startY,
            head: [['Fecha', 'Código', 'Descripción', 'Tipo', 'Cantidad', 'C.U.', 'Total', 'Documento']],
            body: tableData,
            margin: { top: startY, right: 14, bottom: 16, left: 14 },
            styles: { fontSize: 7, cellPadding: 1 },
            headStyles: { fillColor: [59, 130, 246], halign: 'center' },
            bodyStyles: { valign: 'middle' },
            theme: 'grid',
            columnStyles: { 2: { cellWidth: 80 } }
        });
        this.addPageNumbers(doc);
        doc.save(`movimientos-${startDate}-${endDate}.pdf`);
    }

    openMovementModal(movementId) {
        const movement = this.movements.find(m => m.id === movementId);
        if (!movement) {
            alert('Movimiento no encontrado.');
            return;
        }

        this.currentEditingMovementId = movementId;
        this.populateMovementForm(movement);
        document.getElementById('movementModal').classList.add('show');
    }

    closeMovementModal() {
        document.getElementById('movementModal').classList.remove('show');
        this.currentEditingMovementId = null;
    }
    
    populateMovementForm(movement) {
        // Populate product select (and disable it)
        const productSelect = document.getElementById('movementProduct');
        productSelect.innerHTML = '';
        this.products.forEach(p => {
            const option = document.createElement('option');
            option.value = p.id;
            option.textContent = `${p.code} - ${p.description}`;
            productSelect.appendChild(option);
        });
        productSelect.value = movement.productId;

        // Populate other fields
        document.getElementById('movementId').value = movement.id;
        document.getElementById('movementType').value = movement.type;
        document.getElementById('movementDate').value = movement.date.slice(0, 16); // YYYY-MM-DDTHH:mm
        document.getElementById('movementQuantity').value = movement.quantity;
        document.getElementById('movementDocument').value = movement.document;
        
        const isEntry = movement.type === 'Entrada';
        document.getElementById('entryFields').style.display = isEntry ? 'grid' : 'none';
        document.getElementById('movementUnitCostContainer').style.display = isEntry ? 'block' : 'none';

        if (isEntry) {
            document.getElementById('movementUnitCost').value = movement.unitCost;
            document.getElementById('movementLot').value = movement.lot;
            document.getElementById('movementExpiry').value = movement.expiryDate || '';
        }
    }

    saveMovement() {
        if (!this.currentEditingMovementId) return;

        const movementIndex = this.movements.findIndex(m => m.id === this.currentEditingMovementId);
        if (movementIndex === -1) {
            alert('Movimiento no encontrado');
            return;
        }

        const originalMovement = this.movements[movementIndex];
        const product = this.products.find(p => p.id === originalMovement.productId);
        if (!product) {
            alert('Producto asociado no encontrado.');
            return;
        }

        const updatedMovement = {
            ...originalMovement,
            date: document.getElementById('movementDate').value,
            quantity: parseInt(document.getElementById('movementQuantity').value),
            document: document.getElementById('movementDocument').value.trim()
        };

        if (updatedMovement.type === 'Entrada') {
            updatedMovement.unitCost = parseFloat(document.getElementById('movementUnitCost').value);
            updatedMovement.totalCost = updatedMovement.quantity * updatedMovement.unitCost;
            updatedMovement.lot = document.getElementById('movementLot').value.trim();
            updatedMovement.expiryDate = document.getElementById('movementExpiry').value;
        }

        // --- Validation ---
        if (!updatedMovement.date || !updatedMovement.quantity || !updatedMovement.document) {
            alert('Por favor complete todos los campos requeridos');
            return;
        }
        if (updatedMovement.type === 'Entrada' && (!updatedMovement.lot || updatedMovement.unitCost < 0)) {
             alert('Para las entradas, el lote y costo unitario son requeridos');
            return;
        }

        // Update the movement in the array
        this.movements[movementIndex] = updatedMovement;
        
        // Recalculate the product state from scratch
        this.recalculateProductState(product.id);

        this.saveToStorage('movements', this.movements);
        this.saveToStorage('products', this.products);
        this.renderInventoryTable();
        this.renderMovementsTable();
        this.closeMovementModal();

        alert('Movimiento actualizado correctamente. El estado del producto ha sido recalculado.');
    }

    deleteMovement(movementId) {
        const movementIndex = this.movements.findIndex(m => m.id === movementId);
        if (movementIndex === -1) {
            alert('Movimiento no encontrado');
            return;
        }
        
        const movement = this.movements[movementIndex];
        const product = this.products.find(p => p.id === movement.productId);

        if (confirm(`¿Está seguro de eliminar el movimiento de ${movement.type} para "${movement.productDescription}"? \nEsta acción recalculará el estado del producto.`)) {
            // Remove the movement
            this.movements.splice(movementIndex, 1);
            
            // Recalculate product state if product exists
            if (product) {
                this.recalculateProductState(product.id);
            }

            this.saveToStorage('movements', this.movements);
            this.saveToStorage('products', this.products);
            this.renderInventoryTable();
            this.renderMovementsTable();
            alert('Movimiento eliminado y estado del producto recalculado.');
        }
    }

    async createBackupZip() {
        const zip = new JSZip();
        const meta = {
            app: 'FarmaSys', version: '1.0', schema: 1,
            createdAt: new Date().toISOString(), locale: navigator.language || 'es-BO'
        };
        zip.file('metadata.json', JSON.stringify(meta, null, 2));
        zip.file('products.json', JSON.stringify(this.products || [], null, 2));
        zip.file('movements.json', JSON.stringify(this.movements || [], null, 2));
        zip.file('company.json', JSON.stringify(this.company || {}, null, 2));
        return await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
    }

    async downloadBackupZip() {
        try {
            const blob = await this.createBackupZip();
            const ts = new Date().toISOString().replace(/[:.]/g,'-');
            const name = `farma-respaldo-${ts}.zip`;
            const a = document.createElement('a');
            a.href = URL.createObjectURL(blob); a.download = name;
            document.body.appendChild(a); a.click();
            setTimeout(()=>{ URL.revokeObjectURL(a.href); a.remove(); }, 0);
            alert('Respaldo generado correctamente.');
        } catch (e) { console.error(e); alert('Error al generar el respaldo.'); }
    }

    async restoreFromZip(file) {
        try {
            const zip = await JSZip.loadAsync(file);
            const readJSON = async (path, fallback) => {
                const entry = zip.file(path); if (!entry) return fallback;
                const txt = await entry.async('string'); return JSON.parse(txt);
            };
            const products = await readJSON('products.json', []);
            const movements = await readJSON('movements.json', []);
            const company = await readJSON('company.json', {});
            if (!Array.isArray(products) || !Array.isArray(movements) || typeof company !== 'object') {
                alert('Archivo de respaldo inválido.'); return;
            }
            this.products = products; this.movements = movements; this.company = company;
            this.saveToStorage('products', this.products);
            this.saveToStorage('movements', this.movements);
            this.saveToStorage('company', this.company);
            this.renderInventoryTable(); this.renderMovementsTable();
            this.populateProductSelects(); this.populateCompanyForm();
            alert('Respaldo restaurado correctamente.');
        } catch (e) { console.error(e); alert('No se pudo restaurar el respaldo (ZIP inválido).'); }
    }

    async shareBackup() {
        try {
            const blob = await this.createBackupZip();
            const ts = new Date().toISOString().replace(/[:.]/g,'-');
            const file = new File([blob], `farma-respaldo-${ts}.zip`, { type: 'application/zip' });
            if (navigator.canShare && navigator.canShare({ files: [file] })) {
                await navigator.share({ title: 'Respaldo FarmaSys', files: [file], text: 'Respaldo de datos de FarmaSys.' });
            } else {
                // Fallback to download if Web Share not available
                const a = document.createElement('a');
                a.href = URL.createObjectURL(blob); a.download = file.name;
                document.body.appendChild(a); a.click();
                setTimeout(()=>{ URL.revokeObjectURL(a.href); a.remove(); }, 0);
                alert('Compartir no soportado. Se descargó el respaldo.');
            }
        } catch (e) { console.error(e); alert('Error al preparar el archivo para compartir.'); }
    }
}

// Initialize the application
window.app = new InventorySystem();