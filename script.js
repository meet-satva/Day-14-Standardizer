let masterData = [];
let destinationData = [];
let mappings = {}; 
let currentFilter = 'All'; 
let destinationFilter = 'All';

const token = localStorage.getItem("jwtToken"); 
if (!token) location.href = "login.html"; 

const TYPE_MAPPINGS = {
    'Assets': ['ASSETS'],
    'Liabilities': ['LIABILITIES'],
    'Equity': ['EQUITY/CAPITAL'],
    'Revenue': ['Professional Services Revenue', 'Product Revenue'],
    'COGS': ['Outside (or "1099") Professional Services Costs', 'Product Costs'],
    'Expense': ['Labor Expense'],
    'Other Rev & Exp': ['Other']
};


document.addEventListener('DOMContentLoaded', function() {
    loadExcelFiles(); 
    document.getElementById('submitBtn').addEventListener('click', saveToLocalStorage); 
    document.getElementById('searchDestination').addEventListener('input', filterDestinationColumn); 
});

async function loadExcelFiles() {
    await loadMasterFile();
    await loadDestinationFile();
    getLocalData();
    lastUpdate();
    makeSortable();
}

async function loadMasterFile() {
    try {
        const response = await fetch('./assest/Master Chart of account.xlsx');
        const arrayBuffer = await response.arrayBuffer();
        const data = new Uint8Array(arrayBuffer);
        const workbook = XLSX.read(data, {type: 'array'});
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonData = XLSX.utils.sheet_to_json(firstSheet);
        
        masterData = jsonData
            .map((row, index) => ({
                id: 'master_' + index,
                number: row['Number'] || '',
                name: row['Name'] || '',
                type: row['Type'] || 'Other',
                count: row['Count'] || ''
            }))
            .filter(item => item.number && item.name);
            console.log("M:",masterData);
        
        createButtons();
        renderTable();
    } catch (error) {
        console.error('Error loading master file:', error);
    }
}

async function loadDestinationFile() {
    try {
        const response = await fetch('./assest/destination.xlsx');
        const arrayBuffer = await response.arrayBuffer();
        const data = new Uint8Array(arrayBuffer);
        const workbook = XLSX.read(data, {type: 'array'});
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonData = XLSX.utils.sheet_to_json(firstSheet);
        
        destinationData = jsonData
            .map((row, index) => ({
                id: 'dest_' + index,
                number: row['AccountCode'] || '',
                name: row['AccountName'] || '',
                type: row['AccountTypeName'] || '',
                subAccountName: row['SubAccountName'] || '',
                count: ''
            }))
            .filter(item => item.number && item.name);
        
        createDesBtns();
        renderDesTable();
    } catch (error) {
        console.error('Error loading destination file:', error);
    }
}

function createButtons() {
    const types = ['All', ...new Set(masterData.map(item => item.type))];
    const container = document.getElementById('filterButtons');
    container.innerHTML = '';
    
    types.forEach(type => {
        const btn = document.createElement('button');
        btn.className = 'filter-btn btn' + (type === 'All' ? ' active' : '');
        btn.textContent = type;
        btn.onclick = () => filterBy(type);
        container.appendChild(btn);
    });
}

function createDesBtns() {
    const types = ['All', ...new Set(destinationData.map(item => item.type))];
    const container = document.getElementById('destinationFilters');
    container.innerHTML = '';
    
    types.forEach(type => {
        const btn = document.createElement('button');
        btn.className = 'filter-tab' + (type === 'All' ? ' active' : '');
        btn.textContent = type;
        btn.onclick = () => filterDestinationType(type);
        container.appendChild(btn);
    });
}

function filterBy(type) {
    currentFilter = type;
    destinationFilter = 'All';
    
    document.querySelectorAll('.filter-btn').forEach(btn => {
        btn.classList.toggle('active', btn.textContent === type);
    });
    
    document.querySelectorAll('.filter-tab').forEach(btn => {
        btn.classList.toggle('active', btn.textContent === 'All');
    });
    
    renderTable();
    renderDesTable();
}   

function filterDestinationType(type) {
    destinationFilter = type;
    document.querySelectorAll('.filter-tab').forEach(btn => {
        btn.classList.toggle('active', btn.textContent === type);
    });
    renderDesTable();
}

function filterDestinationColumn() {
    renderDesTable();
}

function getMappedItemIds() {
    const mappedIds = new Set();
    Object.values(mappings).forEach(mapping => {
        if (mapping.mostLikely) mappedIds.add(mapping.mostLikely.id);
        if (mapping.likely) mappedIds.add(mapping.likely.id);
        if (mapping.possible) mappedIds.add(mapping.possible.id);
    });
    return mappedIds;
}

function getDesTypes(masterType) {
    if (masterType === 'All') {
        return null;
    }
    return TYPE_MAPPINGS[masterType] || [];
}

function renderTable() {
    const container = document.getElementById('mappingTableBody');
    const filtered = currentFilter === 'All' 
        ? masterData 
        : masterData.filter(item => item.type === currentFilter);
     
    
    container.innerHTML = '';
    
    filtered.forEach(source => {
        const mapping = mappings[source.number] || {
            mostLikely: null,
            likely: null,
            possible: null
        };
        
        const row = document.createElement('div');
        row.className = 'mapping-row';
        row.setAttribute('data-source-number', source.number);
        
        row.innerHTML = `
            <div class="row-cell source-cell">
                <span class="account-number">${source.number}</span>
                <span class="account-name">${source.name}</span>
                ${source.count ? `<span class="account-count">${source.count}</span>` : ''}
            </div>
            <div class="row-cell mapping-cell" data-source-number="${source.number}" data-zone="mostLikely">
                ${mapping.mostLikely ? createMappedAccountHTML(mapping.mostLikely) : '<div class="empty-slot">Drop here</div>'}
            </div>
            <div class="row-cell mapping-cell" data-source-number="${source.number}" data-zone="likely">
                ${mapping.likely ? createMappedAccountHTML(mapping.likely) : '<div class="empty-slot">Drop here</div>'}
            </div>
            <div class="row-cell mapping-cell" data-source-number="${source.number}" data-zone="possible">
                ${mapping.possible ? createMappedAccountHTML(mapping.possible) : '<div class="empty-slot">Drop here</div>'}
            </div>
        `;  
        
        container.appendChild(row);
    });
}

function createMappedAccountHTML(item) {
    return `
        <div class="account-item" draggable="true" data-id="${item.id}" data-type="${item.type}">
            <span class="account-number">${item.number}</span>
            <span class="account-name">${item.name}</span>
        </div>
    `;
}

function renderDesTable() {
    const container = document.getElementById('destinationColumn');
    const searchTerm = document.getElementById('searchDestination').value.toLowerCase();
    const mappedIds = getMappedItemIds();
    
    let filtered = destinationData;
    
    if (destinationFilter !== 'All') {
        filtered = filtered.filter(item => item.type === destinationFilter);
    } 
    else if (currentFilter !== 'All') 
    {
        const mappedTypes = getDesTypes(currentFilter);

        if (mappedTypes) {

            if (currentFilter === 'Other Rev & Exp') {
                filtered = filtered.filter(item => {
                    const subName = item.subAccountName.toLowerCase();
                    return subName.includes('other') && 
                        (subName.includes('revenue') || subName.includes('expense'));
                });
            } 
            else {
                filtered = filtered.filter(item => mappedTypes.includes(item.type));
            }
        }
    }
    
    filtered = filtered.filter(item => !mappedIds.has(item.id));
    
    if (searchTerm) {
        filtered = filtered.filter(item => {
            const numberMatch = item.number.toString().toLowerCase().includes(searchTerm);
            const nameMatch = item.name.toLowerCase().includes(searchTerm);
            return numberMatch || nameMatch;
        });
    }
    
    container.innerHTML = filtered.map(item => createDesTables(item)).join('');
}

function createDesTables(item) {
    return `
        <div class="account-item" draggable="true" data-id="${item.id}" data-type="${item.type}">
            <span class="account-number">${item.number}</span>
            <span class="account-name">${item.name}</span>
        </div>
    `;
}

function makeSortable() {
    const tableBody = document.getElementById('mappingTableBody');
    const destColumn = document.getElementById('destinationColumn');
    
    tableBody.addEventListener('dragover', handleDragOver);
    tableBody.addEventListener('dragleave', handleDragLeave);
    tableBody.addEventListener('drop', handleDrop);
    
    destColumn.addEventListener('dragstart', handleDragStart);
    tableBody.addEventListener('dragstart', handleDragStartFromMapping);
    
    destColumn.addEventListener('dragover', handleDestinationDragOver);
    destColumn.addEventListener('drop', handleDestinationDrop);
    
    document.addEventListener('dragend', handleDragEnd);
}

function handleDragStart(e) {
    if (e.target.classList.contains('account-item')) {
        const itemId = e.target.getAttribute('data-id');
        e.dataTransfer.setData('text/plain', JSON.stringify({
            source: 'destination',
            itemId: itemId
        }));
        e.target.classList.add('dragging');
    }
}

function handleDragStartFromMapping(e) {
    if (e.target.classList.contains('account-item') && e.target.parentElement.classList.contains('mapping-cell')) {
        const cell = e.target.parentElement;
        const sourceNumber = cell.getAttribute('data-source-number');
        const zone = cell.getAttribute('data-zone');
        const itemId = e.target.getAttribute('data-id');
        
        e.dataTransfer.setData('text/plain', JSON.stringify({
            source: 'mapping',
            sourceNumber: sourceNumber,
            zone: zone,
            itemId: itemId
        }));
        e.target.classList.add('dragging');
    }
}

function handleDragOver(e) {
    e.preventDefault();
    const cell = e.target.closest('.mapping-cell');
    if (cell) {
        cell.classList.add('drag-over');
    }
}

function handleDragLeave(e) {
    const cell = e.target.closest('.mapping-cell');
    if (cell && !cell.contains(e.relatedTarget)) {
        cell.classList.remove('drag-over');
    }
}

function handleDestinationDragOver(e) {
    e.preventDefault();
}

function handleDestinationDrop(e) {
    e.preventDefault();
    const data = e.dataTransfer.getData('text/plain');
    if (!data) return;
    
    const parsedData = JSON.parse(data);
    
    if (parsedData.source === 'mapping') {
        const sourceMapping = mappings[parsedData.sourceNumber];
        if (sourceMapping) {
            sourceMapping[parsedData.zone] = null;
        }
        renderTable();
        renderDesTable();
    }
}

function handleDrop(e) {
    e.preventDefault();
    const cell = e.target.closest('.mapping-cell');
    if (!cell) return;
    
    cell.classList.remove('drag-over');
    
    const sourceNumber = cell.getAttribute('data-source-number');
    const targetZone = cell.getAttribute('data-zone');
    const data = JSON.parse(e.dataTransfer.getData('text/plain'));
    
    if (data.source === 'destination') {
        handleDropFromDestination(data.itemId, sourceNumber, targetZone);
    } else if (data.source === 'mapping') {
        handleDropFromMapping(data, sourceNumber, targetZone);
    }
    
    renderTable();
    renderDesTable();
}

function handleDragEnd(e) {
    document.querySelectorAll('.dragging').forEach(el => el.classList.remove('dragging'));
    document.querySelectorAll('.drag-over').forEach(el => el.classList.remove('drag-over'));
}

function handleDropFromDestination(itemId, sourceNumber, targetZone) {
    const item = destinationData.find(d => d.id === itemId);
    if (!item) return;
    
    if (!mappings[sourceNumber]) {
        mappings[sourceNumber] = { mostLikely: null, likely: null, possible: null };
    }
    
    const mapping = mappings[sourceNumber];
    
    if (targetZone === 'mostLikely') {
        const displaced = mapping.mostLikely;
        mapping.mostLikely = {...item};
        
        if (displaced) {
            const displaced2 = mapping.likely;
            mapping.likely = displaced;
            
            if (displaced2) {
                mapping.possible = displaced2;
            }
        }
    } else if (targetZone === 'likely') {
        const displaced = mapping.likely;
        mapping.likely = {...item};
        
        if (displaced) {
            mapping.possible = displaced;
        }
    } else if (targetZone === 'possible') {
        mapping.possible = {...item};
    }
}

function handleDropFromMapping(data, targetSourceNumber, targetZone) {
    if (data.sourceNumber === targetSourceNumber) {
        const mapping = mappings[targetSourceNumber];
        if (!mapping) return;
        
        const item = mapping[data.zone];
        if (!item) return;
        
        mapping[data.zone] = null;
        
        if (targetZone === 'mostLikely') {
            const displaced = mapping.mostLikely;
            mapping.mostLikely = item;
            
            if (displaced) {
                const displaced2 = mapping.likely;
                mapping.likely = displaced;
                
                if (displaced2) {
                    mapping.possible = displaced2;
                }
            }
        } else if (targetZone === 'likely') {
            const displaced = mapping.likely;
            mapping.likely = item;
            
            if (displaced) {
                mapping.possible = displaced;
            }
        } else if (targetZone === 'possible') {
            mapping.possible = item;
        }
    } else {
        const sourceMapping = mappings[data.sourceNumber];
        if (!sourceMapping) return;
        
        const item = sourceMapping[data.zone];
        if (!item) return;
        
        sourceMapping[data.zone] = null;
        
        handleDropFromDestination(item.id, targetSourceNumber, targetZone);
    }
}

function saveToLocalStorage() {
    const dataToSave = {
        mappings,
        timestamp: new Date().toISOString()
    };
    
    localStorage.setItem('accountMappings', JSON.stringify(dataToSave));
    lastUpdate();
    alert('Data saved successfully!');
}

function getLocalData() {
    const saved = localStorage.getItem('accountMappings');
    if (saved) {
        const data = JSON.parse(saved);
        mappings = data.mappings || {};
        renderTable();
    }
}

function lastUpdate() {
    const saved = localStorage.getItem('accountMappings');
    if (saved) {
        const data = JSON.parse(saved);
        const date = new Date(data.timestamp);
        const formatted = date.toLocaleString('en-US', {
            month: '2-digit',
            day: '2-digit',
            year: 'numeric',
            hour: '2-digit',
            minute: '2-digit',
            hour12: true
        });
        document.getElementById('lastUpdated').textContent = `Last Updated on ${formatted}`;
    }
}

$("#logout").click(() => {
    if (confirm("Are you sure you want to log out?")) {
      localStorage.removeItem('jwtToken');
      window.location.replace('login.html');
    }
});

$("#storageBtn").click(() => {
    if (confirm("Are you sure you want to clear your data??")) {
      localStorage.removeItem('accountMappings');
      window.location.href = 'Standardizer.html';
    }
});