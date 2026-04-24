import './index.css';

// Globals
let exportedDataCache = [];
let exportedDataDriveCache = [];
let biDataMapGlobal = new Map();
let currentViewCache = [];
let sortState = { key: null, asc: true };
let globalTargetHeader = 'Identifiant dérniere fiche';
let currentTab = 'all';
let ignoredStatsGlobal = { total: 0, breakdown: {} };

document.addEventListener('DOMContentLoaded', () => {
    const btnProcess = document.getElementById('btnProcess');
    const btnExport = document.getElementById('btnExport');
    const btnExportDrive = document.getElementById('btnExportDrive');
    
    // Help Modal Logic
    const btnHelp = document.getElementById('btnHelp');
    const btnCloseHelp = document.getElementById('btnCloseHelp');
    const helpModal = document.getElementById('helpModal');
    
    // Import Minimizer Logic
    const importContainer = document.getElementById('importContainer');
    const btnExpandImport = document.getElementById('btnExpandImport');
    const btnCollapseImport = document.getElementById('btnCollapseImport');

    btnExpandImport.addEventListener('click', () => {
        importContainer.classList.remove('is-minimized');
    });

    btnCollapseImport.addEventListener('click', () => {
        importContainer.classList.add('is-minimized');
    });
    
    btnHelp.addEventListener('click', () => {
        helpModal.classList.remove('hidden');
    });
    
    btnCloseHelp.addEventListener('click', () => {
        helpModal.classList.add('hidden');
    });
    
    helpModal.addEventListener('click', (e) => {
        if (e.target === helpModal) {
            helpModal.classList.add('hidden');
        }
    });

    const searchTable = document.getElementById('searchTable');
    const filterStatus = document.getElementById('filterStatus');
    const filterDriveStatus = document.getElementById('filterDriveStatus');
    const filterDriveReponse = document.getElementById('filterDriveReponse');
    const btnExportView = document.getElementById('btnExportView');
    
    searchTable.addEventListener('input', applyTableView);
    filterStatus.addEventListener('change', applyTableView);
    if(filterDriveStatus) filterDriveStatus.addEventListener('change', applyTableView);
    if(filterDriveReponse) filterDriveReponse.addEventListener('change', applyTableView);
    
    // Setup Tabs listeners
    document.querySelectorAll('.tab-btn').forEach(btn => {
        btn.addEventListener('click', (e) => {
            document.querySelectorAll('.tab-btn').forEach(b => {
                b.classList.remove('border-orange-600', 'text-orange-600');
                b.classList.add('border-transparent', 'text-slate-500');
            });
            e.currentTarget.classList.remove('border-transparent', 'text-slate-500');
            e.currentTarget.classList.add('border-orange-600', 'text-orange-600');
            
            currentTab = e.currentTarget.getAttribute('data-view');
            applyTableView();
        });
    });
    
    btnExportView.addEventListener('click', () => {
        if (!currentViewCache || currentViewCache.length === 0) {
            alert("Aucune donnée à exporter (la vue est vide).");
            return;
        }
        let filename = "Export_Vue_Globale.xlsx";
        if (currentTab === 'maj') filename = "Export_MAJ_Drive.xlsx";
        if (currentTab === 'new') filename = "Export_Nouvelles_Fiches.xlsx";
        if (currentTab === 'client') filename = "Export_Client.xlsx";
        
        exportToExcel(currentViewCache, filename);
    });
    
    // Table Headers for sorting
    document.querySelectorAll('th[data-sort]').forEach(th => {
        th.addEventListener('click', () => {
            const sortKey = th.getAttribute('data-sort');
            if (sortState.key === sortKey) {
                sortState.asc = !sortState.asc; // toggle
            } else {
                sortState.key = sortKey;
                sortState.asc = true;
            }
            // Update icons
            document.querySelectorAll('th[data-sort] .sort-icon').forEach(icon => icon.innerText = '');
            th.querySelector('.sort-icon').innerText = sortState.asc ? ' ▲' : ' ▼';
            applyTableView();
        });
    });

    btnProcess.addEventListener('click', async () => {
        const fileContraste = document.getElementById('fileContraste').files[0];
        const fileBI = document.getElementById('fileBI').files[0];
        
        // Drive VQSE récupéré, on le garde pour de futurs besoins s'il est utilisé
        const fileDrive = document.getElementById('fileDrive').files[0];

        if (!fileContraste || !fileBI) {
            alert('Veuillez importer a minima le fichier Contraste et le fichier BI.');
            return;
        }

        try {
            renderLoadingState(true);

            // Lecture Asynchrone des fichiers
            const dataContrasteRaw = await readExcelFile(fileContraste);
            const dataBIRaw = await readExcelFile(fileBI);
            const dataDriveRaw = fileDrive ? await readExcelFile(fileDrive) : [];

            // 1. Recherche intelligente de l'en-tête (qui absorbe les lignes vides/superflues avant le tableau)
            const targetHeader = 'Identifiant dérniere fiche'; // Adapt the target exact mapping.
            
            const extractContraste = extractDataStartingFromHeader(dataContrasteRaw, targetHeader);
            const extractBI = extractDataStartingFromHeader(dataBIRaw, targetHeader);

            if (extractContraste.error) {
                throw new Error(`Contraste: ${extractContraste.error}`);
            }
            if (extractBI.error) {
                throw new Error(`BI: ${extractBI.error}`);
            }

            // --- FILTER: Ignorer certains Sous domaine ---
            const IGNORED_DOMAINS = ['POTEAUX', 'CAFF PVDR ETUDES ET TRAVAUX', 'RÉSEAU FTTO', 'CLIENT FTTO'];
            const filteredContraste = [];
            ignoredStatsGlobal = { total: 0, breakdown: {} };
            
            extractContraste.data.forEach(row => {
                const sd = row['Sous domaine'] ? row['Sous domaine'].toString().trim().toUpperCase() : '';
                if (IGNORED_DOMAINS.includes(sd)) {
                    ignoredStatsGlobal.total++;
                    ignoredStatsGlobal.breakdown[sd] = (ignoredStatsGlobal.breakdown[sd] || 0) + 1;
                } else {
                    filteredContraste.push(row);
                }
            });
            extractContraste.data = filteredContraste;
            // ----------------------------------------------

            // 2. Fusion et Analyse
            const dbMerger = mergeDataAndRender(extractContraste.data, extractBI.data, targetHeader);
            
            exportedDataCache = dbMerger.exportData;
            biDataMapGlobal = dbMerger.biMap;
            globalTargetHeader = targetHeader;
            
            // 3. Fusion Drive si présent
            if (fileDrive && dataDriveRaw.length > 0) {
                const extractDrive = extractDataStartingFromHeader(dataDriveRaw, targetHeader);
                if (!extractDrive.error) {
                    exportedDataDriveCache = mergeDriveData(exportedDataCache, extractDrive.data, biDataMapGlobal, targetHeader);
                    btnExportDrive.classList.remove('hidden');
                    document.getElementById('tableTabs').classList.remove('hidden');
                } else {
                    console.warn("Erreur extraction Drive : ", extractDrive.error);
                    btnExportDrive.classList.add('hidden');
                    document.getElementById('tableTabs').classList.add('hidden');
                }
            } else {
                btnExportDrive.classList.add('hidden');
                document.getElementById('tableTabs').classList.add('hidden');
                currentTab = 'all'; // reset implicitly to global if Drive is deleted/reprocessed
                
                // Reset tab visual state
                document.querySelectorAll('.tab-btn').forEach(b => {
                    b.classList.remove('border-orange-600', 'text-orange-600');
                    b.classList.add('border-transparent', 'text-slate-500');
                });
                const tBtnAll = document.querySelector('.tab-btn[data-view="all"]');
                if (tBtnAll) {
                    tBtnAll.classList.remove('border-transparent', 'text-slate-500');
                    tBtnAll.classList.add('border-orange-600', 'text-orange-600');
                }
            }

            const baseData = exportedDataDriveCache && exportedDataDriveCache.length > 0 ? exportedDataDriveCache : exportedDataCache;

            // Mettre à jour l'IU globale d'aperçu
            renderDashboard(baseData, dbMerger);
            
            const resultsArea = document.getElementById('resultsArea');
            resultsArea.classList.remove('hidden');
            void resultsArea.offsetWidth; // Force reflow
            resultsArea.classList.add('opacity-100');

            applyTableView();

            // Collapse the import section into minimized row
            importContainer.classList.add('is-minimized');

        } catch(e) {
            console.error(e);
            alert("Une erreur s'est produite lors de l'analyse : " + e.message);
        } finally {
            renderLoadingState(false);
        }
    });

    btnExport.addEventListener('click', () => {
        if (!exportedDataCache || exportedDataCache.length === 0) {
            alert("Aucune donnée à exporter.");
            return;
        }
        exportToExcel(exportedDataCache, "Contraste_BI_Export.xlsx");
    });

    btnExportDrive.addEventListener('click', () => {
        if (!exportedDataDriveCache || exportedDataDriveCache.length === 0) {
            alert("Aucune donnée Drive à exporter.");
            return;
        }
        exportToExcel(exportedDataDriveCache, "Contraste_BI_Drive_Export.xlsx");
    });
});

/**
 * Renders the table view handling sort, search and filters.
 */
function applyTableView() {
    // Si drive est chargé, la source de vérité est exportedDataDriveCache. Sinon c'est exportedDataCache.
    const hasDriveData = exportedDataDriveCache && exportedDataDriveCache.length > 0;
    const baseData = hasDriveData ? exportedDataDriveCache : exportedDataCache;
    if (!baseData || baseData.length === 0) return;

    // Toggle Drive column visibility in the table
    document.querySelectorAll('.drive-col').forEach(el => {
        if (hasDriveData) {
            el.classList.remove('hidden');
        } else {
            el.classList.add('hidden');
        }
    });

    let result = [...baseData];
    
    // Filter: Vue par onglet (Tabs)
    if (currentTab === 'maj') {
        result = result.filter(item => {
            const diffStatut = item['Différence Statut (Drive/BI)'] || '';
            const diffReponse = item['Différence Droit de réponse (Drive/Contraste)'] || '';
            return diffStatut.includes('Différence') || diffReponse.includes('Différence');
        });
    } else if (currentTab === 'new') {
        result = result.filter(item => {
            const diffStatut = item['Différence Statut (Drive/BI)'] || '';
            return diffStatut === 'Introuvable dans Drive' || diffStatut === 'ID Manquant';
        });
    } else if (currentTab === 'client') {
        // Un filtre de 'Nouvelles fiches' où Type de malfaçons contient Client, PB, ou PTO
        result = result.filter(item => {
            const diffStatut = item['Différence Statut (Drive/BI)'] || '';
            const isNewEntry = (diffStatut === 'Introuvable dans Drive' || diffStatut === 'ID Manquant');
            if (!isNewEntry) return false;
            
            const typeMalfaconStr = (item['Type de malfaçons (BI)'] || '').toString().toLowerCase();
            return typeMalfaconStr.includes('client') || typeMalfaconStr.includes('pb') || typeMalfaconStr.includes('pto');
        });
    }

    // Filter: Status
    const statusFilter = document.getElementById('filterStatus').value;
    if (statusFilter !== 'All') {
        result = result.filter(item => item['Correspondance Contraste/BI'] === statusFilter);
    }
    
    // Filter: Drive Status
    if (hasDriveData && document.getElementById('filterDriveStatus')) {
        const driveStatusFilter = document.getElementById('filterDriveStatus').value;
        if (driveStatusFilter !== 'All') {
            result = result.filter(item => {
                const diff = item['Différence Statut (Drive/BI)'] || '';
                if (driveStatusFilter === 'Identiques') return diff === 'Identiques';
                if (driveStatusFilter === 'Différence') return diff.includes('Différence');
                return true;
            });
        }
    }

    // Filter: Drive Reponse
    if (hasDriveData && document.getElementById('filterDriveReponse')) {
        const driveRepFilter = document.getElementById('filterDriveReponse').value;
        if (driveRepFilter !== 'All') {
            result = result.filter(item => {
                const diff = item['Différence Droit de réponse (Drive/Contraste)'] || '';
                if (driveRepFilter === 'Identiques') return diff === 'Identiques';
                if (driveRepFilter === 'Différence') return diff.includes('Différence');
                return true;
            });
        }
    }

    // Search: Text across multiple columns
    const searchVal = document.getElementById('searchTable').value.toLowerCase();
    if (searchVal) {
        result = result.filter(item => {
            const idKeyMatch = Object.keys(item).find(k => k.toLowerCase() === globalTargetHeader.toLowerCase());
            const realIdValue = idKeyMatch ? item[idKeyMatch] : null;
            
            return (
                (realIdValue && realIdValue.toString().toLowerCase().includes(searchVal)) ||
                (item['Type de malfaçons (BI)'] && item['Type de malfaçons (BI)'].toString().toLowerCase().includes(searchVal)) ||
                (item['Agence'] && item['Agence'].toString().toLowerCase().includes(searchVal)) ||
                (item['CAF'] && item['CAF'].toString().toLowerCase().includes(searchVal)) ||
                (hasDriveData && item['Statut (Drive)'] && item['Statut (Drive)'].toString().toLowerCase().includes(searchVal)) ||
                (hasDriveData && item['Statut (BI)'] && item['Statut (BI)'].toString().toLowerCase().includes(searchVal)) ||
                (hasDriveData && item['Droit de réponse (Drive)'] && item['Droit de réponse (Drive)'].toString().toLowerCase().includes(searchVal)) ||
                (hasDriveData && item['Droit de réponse (Contraste)'] && item['Droit de réponse (Contraste)'].toString().toLowerCase().includes(searchVal))
            );
        });
    }

    // Sort
    if (sortState.key) {
        result.sort((a, b) => {
            // Check for actual ID key mapping
            let actualKey = sortState.key;
            if (sortState.key.toLowerCase() === globalTargetHeader.toLowerCase()) {
                actualKey = Object.keys(a).find(k => k.toLowerCase() === sortState.key.toLowerCase()) || sortState.key;
            }

            let valA = a[actualKey];
            let valB = b[actualKey];
            
            if (sortState.key === 'Pénalité calculée (€)') {
                valA = parseFloat(valA) || 0;
                valB = parseFloat(valB) || 0;
            } else if (sortState.key === 'Code Département') {
                valA = parseInt(valA) || 0;
                valB = parseInt(valB) || 0;
            } else {
                valA = valA !== null && valA !== undefined ? valA.toString().toLowerCase() : '';
                valB = valB !== null && valB !== undefined ? valB.toString().toLowerCase() : '';
            }

            if (valA < valB) return sortState.asc ? -1 : 1;
            if (valA > valB) return sortState.asc ? 1 : -1;
            return 0;
        });
    }

    // Cache pour l'export spécifique à cette nouvelle vue :
    currentViewCache = result;

    // Build DOM string to be performant on thousands of rows
    const tbodyHtml = result.map(item => {
        // Resolve dynamic ID key
        const idKeyMatch = Object.keys(item).find(k => k.toLowerCase() === globalTargetHeader.toLowerCase());
        const idValue = idKeyMatch && item[idKeyMatch] !== undefined ? item[idKeyMatch] : '-';
        
        const type = item['Type de malfaçons (BI)'] || '-';
        const caf = item['CAF'] || '-';
        const agence = item['Agence'] || '-';
        const codeDept = item['Code Département'] || '-';
        const penalite = item['Pénalité calculée (€)'] + ' €';
        const status = item['Correspondance Contraste/BI'];

        const isOk = status === 'Correspondant';
        const badgeClasses = isOk ? "bg-green-100 text-green-800" : "bg-rose-100 text-rose-800";
        
        let driveCells = '';
        if (hasDriveData) {
            const statDrive = item['Statut (Drive)'] || '-';
            const statBI = item['Statut (BI)'] || '-';
            const diffStat = item['Différence Statut (Drive/BI)'] || '-';
            const repDrive = item['Droit de réponse (Drive)'] || '-';
            const repContraste = item['Droit de réponse (Contraste)'] || '-';
            const diffRep = item['Différence Droit de réponse (Drive/Contraste)'] || '-';
            
            driveCells = `
                <td class="drive-col px-4 py-3 text-slate-600 truncate max-w-[150px]" title="${statDrive}">${statDrive}</td>
                <td class="drive-col px-4 py-3 text-slate-600 truncate max-w-[150px]" title="${statBI}">${statBI}</td>
                <td class="drive-col px-4 py-3 text-slate-600 truncate max-w-[150px]" title="${diffStat}"><span class="${diffStat === 'Identiques' ? 'text-green-600 font-medium' : 'text-rose-600'}">${diffStat}</span></td>
                <td class="drive-col px-4 py-3 text-slate-600 truncate max-w-[150px]" title="${repDrive}">${repDrive}</td>
                <td class="drive-col px-4 py-3 text-slate-600 truncate max-w-[150px]" title="${repContraste}">${repContraste}</td>
                <td class="drive-col px-4 py-3 text-slate-600 truncate max-w-[150px]" title="${diffRep}"><span class="${diffRep === 'Identiques' ? 'text-green-600 font-medium' : 'text-rose-600'}">${diffRep}</span></td>
            `;
        }
           
        return `
            <tr class="hover:bg-blue-50/30 transition-colors">
                <td class="px-4 py-3 font-mono text-xs text-slate-900">${idValue}</td>
                <td class="px-4 py-3 text-slate-900 truncate max-w-xs" title="${type}">${type}</td>
                <td class="px-4 py-3 text-slate-600">${caf}</td>
                <td class="px-4 py-3 text-slate-600">${agence}</td>
                <td class="px-4 py-3 text-slate-600">${codeDept}</td>
                <td class="px-4 py-3 text-slate-900 font-medium">${penalite}</td>
                <td class="px-4 py-3">
                    <span class="inline-flex items-center px-2 py-0.5 rounded text-xs font-medium ${badgeClasses}">${status}</span>
                </td>
                ${driveCells}
            </tr>
        `;
    }).join('');

    document.getElementById('tableBody').innerHTML = tbodyHtml;
    document.getElementById('viewCountInfo').innerText = `${result.length} ligne(s)`;
}

/**
 * Lit un fichier File via FileReader et utilise SheetJS pour le convertir en tableau 2D (Array of Arrays).
 */
function readExcelFile(file) {
    return new Promise((resolve, reject) => {
        if (!file) {
            resolve([]);
            return;
        }
        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target.result);
                // XLSX global injecté via CDN dans le point d'entrée HTML
                const workbook = window.XLSX.read(data, { type: 'array' });
                const firstSheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[firstSheetName];
                
                // On met raw: false et null pour les vides afin d'avoir une structure claire
                const json = window.XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: null });
                resolve(json);
            } catch(err) {
                reject(new Error("Le fichier fourni n'est pas un document Excel valide."));
            }
        };
        reader.onerror = (err) => reject(err);
        reader.readAsArrayBuffer(file);
    });
}

/**
 * Parcourt les lignes brutes jusqu'à trouver celle qui contient `targetHeaderKey` pour construire les objets de données.
 * Cela gère le cas des "lignes avant le tableau".
 */
function extractDataStartingFromHeader(rows, targetHeaderKey) {
    let headerRowIdx = -1;
    let headers = [];
    const normalizedTarget = targetHeaderKey.trim().toLowerCase();

    // 1. Chercher la ligne qui contient l'en-tête (insensible à la casse)
    for (let i = 0; i < rows.length; i++) {
        const row = rows[i];
        if (!Array.isArray(row)) continue;

        const matchIndex = row.findIndex(cell => {
            return typeof cell === 'string' && cell.trim().toLowerCase() === normalizedTarget;
        });
        
        if (matchIndex !== -1) {
            headerRowIdx = i;
            // Assigner des noms temporaires aux colonnes vides pour ne pas les perdre
            headers = row.map((h, idx) => (h ? h.toString().trim() : `Col_${idx}`));
            break;
        }
    }

    if (headerRowIdx === -1) {
        return { error: `En-tête "${targetHeaderKey}" introuvable.` };
    }

    const targetIndexMap = headers.findIndex(h => h.toLowerCase() === normalizedTarget);
    const dataObjects = [];

    // 2. Mapper les lignes suivantes
    for (let i = headerRowIdx + 1; i < rows.length; i++) {
        const row = rows[i];
        if (!Array.isArray(row) || row.length === 0) continue;
        
        // On vérifie que la ligne a au moins une valeur non nulle ET que la clé principale n'est pas vide pour éviter les lignes "fantômes"
        const hasContent = row.some(val => val !== null && val !== undefined && val !== "");
        if (!hasContent) continue;

        const obj = {};
        for (let j = 0; j < headers.length; j++) {
            if (headers[j]) {
                obj[headers[j]] = row[j] !== undefined ? row[j] : null;
            }
        }
        dataObjects.push(obj);
    }

    return { data: dataObjects, headers };
}

/**
 * Croise Contraste et BI. Met à jour l'Interface Utilisateur.
 * Retourne les données d'export complètes.
 */
function mergeDataAndRender(contrasteData, biData, targetHeaderKey) {
    const exportedData = [];
    let countOk = 0;
    let countMissing = 0;

    const deptMap = {
        'hauts de seine': 92,
        'seine et marne': 77,
        'val de marne': 94,
        'non': 77,
        'seine st denis': 93,
        'seine saint denis': 93,
        'essonne': 91,
        'paris': 75
    };

    // 1. Indexer la base BI par l'identifiant pour une performance O(1)
    const biMap = new Map();
    biData.forEach(item => {
        // Trouver la clé qui correspond de manière insensible à la casse
        const idKey = Object.keys(item).find(k => k.toLowerCase() === targetHeaderKey.toLowerCase());
        const idValue = idKey && item[idKey] ? item[idKey].toString().trim() : null;
        
        if (idValue) {
            biMap.set(idValue, item);
        }
    });

    // 2. Parcourir Contraste
    const uiPreviewList = [];

    contrasteData.forEach(cItem => {
         const idKey = Object.keys(cItem).find(k => k.toLowerCase() === targetHeaderKey.toLowerCase());
         const idValue = idKey && cItem[idKey] ? cItem[idKey].toString().trim() : null;
         
         let typeMalfacon = null;
         let statutInfo = '';
         let caf = null;
         let agence = null;
         let codeDept = null;
         let penalite = 0;
         
         // Objet fusionné pour l'export Excel (on respecte l'ordre : Data Contraste + Nouvelles Colonnes)
         const mergedRecord = { ...cItem };

         if (!idValue) {
            statutInfo = "ID Manquant";
         } else {
             const biDoc = biMap.get(idValue);
             const findKey = (doc, searchStr) => Object.keys(doc).find(k => k.toLowerCase().includes(searchStr.toLowerCase()));
             
             if (biDoc) {
                 statutInfo = "Correspondant";
                 
                 // On cherche la colonne "Type de malfaçons" (Tolérance sur les accents, la casse et le texte exact)
                 const malfaconKey = Object.keys(biDoc).find(k => {
                    const lk = k.toLowerCase();
                    return lk.includes('type de malf') || lk.includes('type malf');
                 });
                 
                 typeMalfacon = malfaconKey ? biDoc[malfaconKey] : "Col 'Type de malfaçons' introuvable dans BI";
                 
                 const cafKey = findKey(biDoc, 'caf');
                 if (cafKey) caf = biDoc[cafKey];
                 
                 const agenceKey = findKey(biDoc, 'agence');
                 if (agenceKey) agence = biDoc[agenceKey];
                 
                 const deptKey = Object.keys(biDoc).find(k => k.toLowerCase() === 'département' || k.toLowerCase() === 'departement');
                 if (deptKey && biDoc[deptKey]) {
                     const dName = biDoc[deptKey].toString().trim().toLowerCase();
                     codeDept = deptMap[dName] || null;
                 }
                 
                 countOk++;
             } else {
                 statutInfo = "Désynchronisé";
                 countMissing++;
             }
             
             // Calcul de la pénalité (sur base du "Compteur")
             const compteurKey = Object.keys(cItem).find(k => k.toLowerCase().includes('compteur')) || (biDoc && Object.keys(biDoc).find(k => k.toLowerCase().includes('compteur')));
             let valCompteur = null;
             if (compteurKey) {
                 if (cItem[compteurKey] !== undefined && cItem[compteurKey] !== null) {
                     valCompteur = cItem[compteurKey];
                 } else if (biDoc && biDoc[compteurKey] !== undefined && biDoc[compteurKey] !== null) {
                     valCompteur = biDoc[compteurKey];
                 }
             }
             
             if (valCompteur !== null) {
                 let parseC = parseFloat(valCompteur);
                 if (!isNaN(parseC) && parseC < 0) {
                     penalite = Math.abs(parseC) * 100;
                     if (penalite > 3000) penalite = 3000;
                 }
             }
         }

         // Ajout des nouvelles colonnes à la base complétée
         mergedRecord['Type de malfaçons (BI)'] = typeMalfacon;
         mergedRecord['CAF'] = caf;
         mergedRecord['Agence'] = agence;
         mergedRecord['Code Département'] = codeDept;
         mergedRecord['Pénalité calculée (€)'] = penalite;
         mergedRecord['Correspondance Contraste/BI'] = statutInfo;
         delete mergedRecord['Statut du Croisement']; // Au cas où
         
         exportedData.push(mergedRecord);

         // Réserver pour l'aperçu UI (On limite à 100 max pour l'affichage)
         // Pas besoin en mode dynamique puisque l'on traite toute la base.
    });

    return { exportData: exportedData, biMap: biMap, countOk, countMissing, countTotal: contrasteData.length };
}

/**
 * Croise les données exportées (Contraste + BI) avec le fichier Drive.
 */
function mergeDriveData(contrasteBiData, driveData, biMap, targetHeaderKey) {
    const driveMap = new Map();
    driveData.forEach(item => {
        const idKey = Object.keys(item).find(k => k.toLowerCase() === targetHeaderKey.toLowerCase());
        const idValue = idKey && item[idKey] ? item[idKey].toString().trim() : null;
        if (idValue) {
            driveMap.set(idValue, item);
        }
    });

    return contrasteBiData.map(cItem => {
        const idKey = Object.keys(cItem).find(k => k.toLowerCase() === targetHeaderKey.toLowerCase());
        const idValue = idKey && cItem[idKey] ? cItem[idKey].toString().trim() : null;

        const newRecord = { ...cItem };

        // Ensure backward compatibility of the fields.
        // We will now test explicitly Drive against BI for Statut.

        if (!idValue) {
            newRecord['Statut (Drive)'] = null;
            newRecord['Statut (BI)'] = null;
            newRecord['Différence Statut (Drive/BI)'] = "ID Manquant";
            newRecord['Droit de réponse (Drive)'] = null;
            newRecord['Droit de réponse (Contraste)'] = null;
            newRecord['Différence Droit de réponse (Drive/Contraste)'] = "ID Manquant";
            return newRecord;
        }

        const driveDoc = driveMap.get(idValue);
        const biDoc = biMap.get(idValue);
        const findKey = (doc, searchStr) => Object.keys(doc).find(k => k.toLowerCase().includes(searchStr.toLowerCase()));

        if (driveDoc) {
            // --- Statut (Drive vs BI) ---
            const statutDriveKey = findKey(driveDoc, 'statut');
            const valStatutDrive = statutDriveKey ? driveDoc[statutDriveKey] : null;

            let valStatutBI = null;
            if (biDoc) {
                const statutBIKey = findKey(biDoc, 'statut');
                valStatutBI = statutBIKey ? biDoc[statutBIKey] : null;
            }

            const sDriveStr = valStatutDrive ? valStatutDrive.toString().trim().toLowerCase() : "";
            const sBiStr = valStatutBI ? valStatutBI.toString().trim().toLowerCase() : "";

            newRecord['Statut (Drive)'] = valStatutDrive;
            newRecord['Statut (BI)'] = valStatutBI;

            if (sDriveStr === sBiStr) {
                newRecord['Différence Statut (Drive/BI)'] = "Identiques";
            } else {
                newRecord['Différence Statut (Drive/BI)'] = `Différence (Drive: ${valStatutDrive || 'Vide'} | BI: ${valStatutBI || 'Vide'})`;
            }

            // --- Droit de réponse (Drive vs Contraste) ---
            const reponseDriveKey = findKey(driveDoc, 'droit de r');
            const valReponseDrive = reponseDriveKey ? driveDoc[reponseDriveKey] : null;

            const reponseContrasteKey = findKey(cItem, 'droit de r'); // cItem contient les données Contraste
            const valReponseContraste = reponseContrasteKey ? cItem[reponseContrasteKey] : null;

            const rDriveStr = valReponseDrive ? valReponseDrive.toString().trim().toLowerCase() : "";
            const rContrasteStr = valReponseContraste ? valReponseContraste.toString().trim().toLowerCase() : "";

            newRecord['Droit de réponse (Drive)'] = valReponseDrive;
            newRecord['Droit de réponse (Contraste)'] = valReponseContraste;

            if (rDriveStr === rContrasteStr) {
                newRecord['Différence Droit de réponse (Drive/Contraste)'] = "Identiques";
            } else {
                newRecord['Différence Droit de réponse (Drive/Contraste)'] = `Différence (Drive: ${valReponseDrive || 'Vide'} | Contraste: ${valReponseContraste || 'Vide'})`;
            }

        } else {
            newRecord['Statut (Drive)'] = null;
            let valStatutBI = null;
            if (biDoc) {
                const statutBIKey = findKey(biDoc, 'statut');
                valStatutBI = statutBIKey ? biDoc[statutBIKey] : null;
            }
            newRecord['Statut (BI)'] = valStatutBI;
            newRecord['Différence Statut (Drive/BI)'] = "Introuvable dans Drive";
            
            newRecord['Droit de réponse (Drive)'] = null;
            newRecord['Droit de réponse (Contraste)'] = findKey(cItem, 'droit de r') ? cItem[findKey(cItem, 'droit de r')] : null;
            newRecord['Différence Droit de réponse (Drive/Contraste)'] = "Introuvable dans Drive";
        }

        return newRecord;
    });
}

/**
 * Fonction pour traiter l'état visuel du chargement
 */
function renderLoadingState(isLoading) {
    const btn = document.getElementById('btnProcess');
    if (isLoading) {
        btn.disabled = true;
        btn.innerHTML = `
            <svg class="animate-spin -ml-1 mr-3 h-5 w-5 text-white" xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24">
                <circle class="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" stroke-width="4"></circle>
                <path class="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z"></path>
            </svg>
            Traitement...
        `;
    } else {
        btn.disabled = false;
        btn.innerHTML = `
            <svg xmlns="http://www.w3.org/2000/svg" class="h-4 w-4 mr-2" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2">
                <path stroke-linecap="round" stroke-linejoin="round" d="M19 11H5m14 0a2 2 0 012 2v6a2 2 0 01-2 2H5a2 2 0 01-2-2v-6a2 2 0 012-2m14 0V9a2 2 0 00-2-2M5 11V9a2 2 0 002-2m0 0V5a2 2 0 012-2h6a2 2 0 012 2v2M7 7h10" />
            </svg>
            Croiser les données
        `;
    }
}

/**
 * Exporte un tableau d'objets JSON vers un fichier Excel via SheetJS
 */
function exportToExcel(dataArray, filename = "Export.xlsx") {
    // Convertir les objets JSON en Sheet
    const worksheet = window.XLSX.utils.json_to_sheet(dataArray);
    
    // Créer un nouveau Workbook
    const workbook = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(workbook, worksheet, "Fusion_Contraste_BI");

    // Déclencher le téléchargement
    window.XLSX.writeFile(workbook, filename);
}

// Global chart instances
let chartInstances = {};

function renderDashboard(data, dbMerger) {
    // 0. Update ignoredStats
    const elIgnoredSection = document.getElementById('ignoredStatsSection');
    const elIgnoredTotal = document.getElementById('kpiIgnoredTotal');
    const elIgnoredBreakdown = document.getElementById('ignoredBreakdown');
    if(elIgnoredSection && ignoredStatsGlobal.total > 0) {
        elIgnoredSection.classList.remove('hidden');
        elIgnoredTotal.innerText = ignoredStatsGlobal.total;
        elIgnoredBreakdown.innerHTML = '';
        Object.entries(ignoredStatsGlobal.breakdown).forEach(([sd, count]) => {
             const badge = document.createElement('span');
             badge.className = 'px-2 py-1 bg-white border border-slate-200 rounded shadow-sm text-xs';
             badge.innerHTML = `<span class="font-semibold text-slate-800">${count}</span> ${sd}`;
             elIgnoredBreakdown.appendChild(badge);
        });
    } else if(elIgnoredSection) {
        elIgnoredSection.classList.add('hidden');
    }

    // 1. KPIs
    const elTotal = document.getElementById('kpiTotal');
    const elMissing = document.getElementById('kpiMissing');
    if(elTotal) elTotal.innerText = dbMerger.countTotal;
    if(elMissing) elMissing.innerText = dbMerger.countMissing;
    
    let totalPenalites = 0;
    let clientFichesCount = 0;
    let majDriveCount = 0;
    
    const agenceCount = {};
    const agencePenalties = {};
    const agenceStatutCount = {};
    const agenceReponseCount = {};
    const typeCount = {};
    const deptCount = {};
    const tableauStatutCount = {
        'Global': {},
        'MAJ Drive': {},
        'Nouvelles fiches': {},
        'Client': {}
    };

    data.forEach(item => {
        let pen = parseFloat(item['Pénalité calculée (€)']) || 0;
        
        const diffStatut = item['Différence Statut (Drive/BI)'] || '';
        const diffReponse = item['Différence Droit de réponse (Drive/Contraste)'] || '';
        
        const isNewEntry = (diffStatut === 'Introuvable dans Drive' || diffStatut === 'ID Manquant');
        
        let typeMalfaconStr = (item['Type de malfaçons (BI)'] || '').toString().toLowerCase();
        const isClient = isNewEntry && (typeMalfaconStr.includes('client') || typeMalfaconStr.includes('pb') || typeMalfaconStr.includes('pto'));
        
        const isMaj = diffStatut.includes('Différence') || diffReponse.includes('Différence');
        
        if (isClient) {
            clientFichesCount++;
        }
        
        if (isMaj) {
            majDriveCount++;
        }
        
        if (isClient || isMaj) {
            totalPenalites += pen;
        }
        
        let ag = item['Agence'] || 'Inconnu';
        if(typeof ag === 'string' && ag.trim() === '') ag = 'Inconnu';
        agenceCount[ag] = (agenceCount[ag] || 0) + 1;
        
        // agencePenalties still gets all penalties for the chart unless the prompt meant we should also filter penalties by Agence chart?
        // "pour les pénalités filtre seulement les pénalités correspondantes à MAJ Drive et Tableau : Client"
        // I will assume this means the global KPI, but maybe also for the charts.
        // Wait, "Sur les cards ... filtre seulement les pénalités correspondantes à MAJ Drive et Tableau : Client".
        // It says "Sur les cards", so I won't change the chart penalties.
        agencePenalties[ag] = (agencePenalties[ag] || 0) + pen;
        
        // Statut par agence
        let stat = item['Statut (BI)'] || 'Inconnu';
        if(typeof stat === 'string' && stat.trim() === '') stat = 'Inconnu';
        if(!agenceStatutCount[ag]) agenceStatutCount[ag] = {};
        agenceStatutCount[ag][stat] = (agenceStatutCount[ag][stat] || 0) + 1;
        
        // Statut par type de tableau
        tableauStatutCount['Global'][stat] = (tableauStatutCount['Global'][stat] || 0) + 1;
        
        // isMaj and isNewEntry are already calculated above
        
        let typeInfo = item['Type de malfaçons (BI)'] || 'Inconnu';
        if(typeof typeInfo === 'string' && typeInfo.trim() === '') typeInfo = 'Inconnu';
        typeCount[typeInfo] = (typeCount[typeInfo] || 0) + 1;

        // isClient is already calculated above
        
        if(isMaj) tableauStatutCount['MAJ Drive'][stat] = (tableauStatutCount['MAJ Drive'][stat] || 0) + 1;
        if(isNewEntry) tableauStatutCount['Nouvelles fiches'][stat] = (tableauStatutCount['Nouvelles fiches'][stat] || 0) + 1;
        if(isClient) tableauStatutCount['Client'][stat] = (tableauStatutCount['Client'][stat] || 0) + 1;
        
        // Droit de réponse par agence
        let rep = item['Droit de réponse (Contraste)'] || 'Inconnu';
        if(typeof rep === 'string' && rep.trim() === '') rep = 'Inconnu';
        if(!agenceReponseCount[ag]) agenceReponseCount[ag] = {};
        agenceReponseCount[ag][rep] = (agenceReponseCount[ag][rep] || 0) + 1;
        
        let dpt = item['Code Département'] || 'Inconnu';
        if(typeof dpt === 'string' && dpt.trim() === '') dpt = 'Inconnu';
        deptCount[dpt] = (deptCount[dpt] || 0) + 1;
    });
    
    // Update KPI UI
    const elPenalites = document.getElementById('kpiPenalites');
    if(elPenalites) elPenalites.innerText = totalPenalites.toLocaleString('fr-FR') + ' €';
    
    const elNew = document.getElementById('kpiNew');
    if(elNew) elNew.innerText = clientFichesCount;

    const elMaj = document.getElementById('kpiMaj');
    if(elMaj) elMaj.innerText = majDriveCount;
    
    // 2. Build Charts
    if (typeof Chart === 'undefined') return; // ensure Chart JS loaded
    
    // Chart 1: Type Malfacon (Doughnut - Top 5)
    let typeArr = Object.entries(typeCount).sort((a,b) => b[1] - a[1]);
    const topTypes = typeArr.slice(0, 5);
    const otherTypes = typeArr.slice(5).reduce((acc, val) => acc + val[1], 0);
    if(otherTypes > 0) topTypes.push(['Autres', otherTypes]);
    
    renderChart('chartTypeMalfacon', 'doughnut', {
        labels: topTypes.map(t => t[0]),
        datasets: [{
            data: topTypes.map(t => t[1]),
            backgroundColor: ['#3b82f6', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#cbd5e1'],
            borderWidth: 0
        }]
    }, {
         plugins: { legend: { position: 'right', labels: { boxWidth: 12, usePointStyle: true, font: { size: 11, family: "'Inter', sans-serif" } } } },
         cutout: '65%'
    });
    
    // Chart 2: Focus Agence - Penalties by Agence (Bar - Top 10 by Penalties)
    let agenceArr = Object.entries(agencePenalties).sort((a,b) => b[1] - a[1]).slice(0, 10);
    renderChart('chartAgence', 'bar', {
        labels: agenceArr.map(a => a[0]),
        datasets: [{
            label: 'Montant Pénalités (€)',
            data: agenceArr.map(a => a[1]),
            backgroundColor: '#3b82f6',
            borderRadius: 6
        }]
    }, {
         plugins: { legend: { display: false } },
         scales: { 
             y: { beginAtZero: true, grid: { color: '#f1f5f9' }, border: { dash: [4, 4] } },
             x: { grid: { display: false } }
         }
    });
    
    // Top 10 Agences by general volume for the stacked charts
    let top10AgencesVol = Object.entries(agenceCount).sort((a,b) => b[1] - a[1]).slice(0, 10).map(x => x[0]);
    
    // Chart 3: Focus Agence - Statuts par Agence (Stacked Bar)
    let allStatuses = [...new Set(data.map(i => i['Statut (BI)'] ? i['Statut (BI)'].toString().trim() || 'Inconnu' : 'Inconnu'))];
    let datasetsStatut = allStatuses.map((st, i) => {
        let colors = ['#f59e0b', '#10b981', '#3b82f6', '#ef4444', '#8b5cf6', '#64748b', '#06b6d4', '#d946ef'];
        return {
            label: st,
            data: top10AgencesVol.map(ag => (agenceStatutCount[ag] && agenceStatutCount[ag][st]) ? agenceStatutCount[ag][st] : 0),
            backgroundColor: colors[i % colors.length],
            borderRadius: 2
        };
    });
    renderChart('chartAgenceStatut', 'bar', {
        labels: top10AgencesVol,
        datasets: datasetsStatut
    }, {
         plugins: { legend: { position: 'bottom', labels: { boxWidth: 10, usePointStyle: true, font: { size: 10 } } } },
         scales: { 
             x: { stacked: true, grid: { display: false } }, 
             y: { stacked: true, beginAtZero: true, grid: { color: '#f1f5f9' }, border: { dash: [4, 4] } } 
         }
    });

    // Chart 4: Focus Statut - Statuts par Type de Tableau (Stacked Bar)
    let tableauLabels = ['Global', 'MAJ Drive', 'Nouvelles fiches', 'Client'];
    let datasetsTableauStatut = allStatuses.map((st, i) => {
        let colors = ['#f59e0b', '#10b981', '#3b82f6', '#ef4444', '#8b5cf6', '#64748b', '#06b6d4', '#d946ef'];
        return {
            label: st,
            data: tableauLabels.map(tab => (tableauStatutCount[tab] && tableauStatutCount[tab][st]) ? tableauStatutCount[tab][st] : 0),
            backgroundColor: colors[i % colors.length],
            borderRadius: 2
        };
    });
    renderChart('chartTableauStatut', 'bar', {
        labels: tableauLabels,
        datasets: datasetsTableauStatut
    }, {
         plugins: { legend: { position: 'bottom', labels: { boxWidth: 10, usePointStyle: true, font: { size: 10 } } } },
         scales: { 
             x: { stacked: true, grid: { display: false } }, 
             y: { stacked: true, beginAtZero: true, grid: { color: '#f1f5f9' }, border: { dash: [4, 4] } } 
         }
    });

    // Chart 5: Focus Agence - Droit de réponse par Agence (Stacked Bar)
    let allReponses = [...new Set(data.map(i => i['Droit de réponse (Contraste)'] ? i['Droit de réponse (Contraste)'].toString().trim() || 'Inconnu' : 'Inconnu'))];
    let datasetsReponse = allReponses.map((rep, i) => {
        let colors = ['#8b5cf6', '#3b82f6', '#f59e0b', '#64748b', '#06b6d4'];
        let repLower = rep.toLowerCase();
        let bgColor = colors[i % colors.length];
        
        if (repLower === 'oui') bgColor = '#10b981';
        else if (repLower === 'non') bgColor = '#ef4444';

        return {
            label: rep,
            data: top10AgencesVol.map(ag => (agenceReponseCount[ag] && agenceReponseCount[ag][rep]) ? agenceReponseCount[ag][rep] : 0),
            backgroundColor: bgColor,
            borderRadius: 2
        };
    });
    renderChart('chartAgenceReponse', 'bar', {
        labels: top10AgencesVol,
        datasets: datasetsReponse
    }, {
         plugins: { legend: { position: 'bottom', labels: { boxWidth: 10, usePointStyle: true, font: { size: 10 } } } },
         scales: { 
             x: { stacked: true, grid: { display: false } }, 
             y: { stacked: true, beginAtZero: true, grid: { color: '#f1f5f9' }, border: { dash: [4, 4] } } 
         }
    });
    
    // Chart 5: Repartition Geo Dept (Bar)
    let deptArr = Object.entries(deptCount).sort((a,b) => b[1] - a[1]);
    renderChart('chartDept', 'bar', {
        labels: deptArr.map(d => d[0]),
        datasets: [{
            label: 'Nombre de fiches',
            data: deptArr.map(d => d[1]),
            backgroundColor: '#8b5cf6',
            borderRadius: 6
        }]
    }, {
         plugins: { legend: { display: false } },
         scales: { 
             y: { beginAtZero: true, grid: { color: '#f1f5f9' }, border: { dash: [4, 4] } },
             x: { grid: { display: false } }
         }
    });
}

function renderChart(canvasId, type, data, options = {}) {
    if (typeof ChartDataLabels !== 'undefined') {
        Chart.register(ChartDataLabels);
    }

    const el = document.getElementById(canvasId);
    if(!el) return;
    if(chartInstances[canvasId]) {
        chartInstances[canvasId].destroy();
    }
    const ctx = el.getContext('2d');
    
    Chart.defaults.font.family = "'Inter', ui-sans-serif, system-ui, sans-serif";
    Chart.defaults.color = "#64748b";
    
    const isStacked = options.scales && options.scales.y && options.scales.y.stacked;
    
    const defaultDataLabels = {
        datalabels: {
            color: type === 'doughnut' || isStacked ? '#fff' : '#475569',
            anchor: type === 'doughnut' || isStacked ? 'center' : 'end',
            align: type === 'doughnut' || isStacked ? 'center' : 'top',
            font: { weight: 'bold', size: 10 },
            formatter: (value) => {
                if (!value || value === 0) return '';
                // Format numbers with space for thousands if > 1000, don't format if small
                return value > 999 ? value.toLocaleString('fr-FR') : value;
            }
        }
    };

    // Deep merge plugins
    const mergedPlugins = { ...defaultDataLabels, ...(options.plugins || {}) };

    // In stacked charts, don't show zero labels, also handle padding
    if (type === 'bar' && !isStacked && options.scales && options.scales.y) {
        // give it some space at the top if there are datalabels on top
        options.layout = { padding: { top: 15 } };
    }

    chartInstances[canvasId] = new Chart(ctx, {
        type: type,
        data: data,
        options: {
            responsive: true,
            maintainAspectRatio: false,
            ...options,
            plugins: mergedPlugins
        }
    });
}

