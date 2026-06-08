/**
 * code.gs
 * Backend Business Logic, Scraper Engines, Market Analyzer Metrics & Pagination
 * Fixed: Added 'room' sorting algorithm inside getPaginatedUnits
 */

const APP_ID = typeof __app_id !== 'undefined' ? __app_id : 'speedhome-scraper-zettbot';

// Route Handler untuk Web App
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('SPEEDHOME Market Scraper & Analyzer')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

/**
 * Menyimpan ZenRows API Key ke Google Script Properties secara aman
 */
function saveZenRowsApiKey(key) {
  try {
    PropertiesService.getScriptProperties().setProperty('ZENROWS_API_KEY', key.trim());
    return "Sukses: ZenRows API Key berhasil disimpan secara aman di Google Script Properties!";
  } catch (e) {
    return "Gagal menyimpan API Key: " + e.message;
  }
}

/**
 * Mengambil ZenRows API Key dari Google Script Properties secara aman
 */
function getZenRowsApiKey() {
  try {
    return PropertiesService.getScriptProperties().getProperty('ZENROWS_API_KEY') || "";
  } catch (e) {
    return "";
  }
}

/**
 * Menggenerate ID Log Sekuensial dengan Reset Harian (Daily Reset Logic)
 */
function getNextLogId() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Search_Log") || ss.insertSheet("Search_Log");
  const lastRow = sheet.getLastRow();
  
  const now = new Date();
  const todayStr = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');
  
  if (lastRow <= 1) {
    return `SCRP-${todayStr}-0001`;
  }
  
  const data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  let maxSeq = 0;
  
  data.forEach(row => {
    const logId = row[0].toString();
    const parts = logId.split('-');
    if (parts.length === 3 && parts[1] === todayStr) {
      const seq = parseInt(parts[2], 10);
      if (!isNaN(seq) && seq > maxSeq) {
        maxSeq = seq;
      }
    }
  });
  
  const nextSeq = maxSeq + 1;
  const paddedNum = String(nextSeq).padStart(4, '0');
  return `SCRP-${todayStr}-${paddedNum}`;
}

/**
 * Menggenerate ID Unit Sekuensial yang unik
 */
function getNextUnitId(index, todayStr, logSeqStr) {
  const paddedNum = String(index).padStart(4, '0');
  return `UNT-${todayStr}-${logSeqStr}-${paddedNum}`;
}

/**
 * Backend Auto-Suggest Area Malaysia Populer
 */
function getAreaSuggestions(query) {
  const allAreas = [
    "Mont Kiara", "KLCC", "Bangsar", "Subang Jaya", "Petaling Jaya", 
    "Cheras", "Ampang", "Bukit Jalil", "Cyberjaya", "Damansara", 
    "Puchong", "Shah Alam", "Sunway", "Setapak", "Kepong", "Sentul",
    "Kuala Lumpur", "Ara Damansara", "Kajang", "Serdang", "Semenyih", 
    "Rawang", "Banting", "Klang", "Port Klang", "Sri Hartamas", 
    "Taman Tun Dr Ismail", "TTDI", "Brickfields", "Bangsar South",
    "Bukit Bintang", "Chow Kit", "Titiwangsa", "Wangsa Maju", "Setiawangsa",
    "Batu Caves", "Selayang", "Gombak", "Ampang Hilir", "Pandan Indah",
    "Pandan Perdana", "Shamelin", "Bandar Tasik Selatan", "Sungai Besi",
    "Kuchai Lama", "Taman Desa", "Seputeh", "Pantai", "Kerinchi",
    "Bukit Damansara", "Dutamas", "Segambut", "Sentul West", "Sentul East", 
    "Setapak Jaya", "Melawati", "Ukay Heights", "Ampang Jaya", "Pandan Jaya", 
    "Cheras South", "Bandar Mahkota Cheras", "Bandar Sungai Long", "Balakong", 
    "Seri Kembangan", "Equine Park", "Putrajaya", "Dengkil", "Sepang", 
    "Nilai", "Bandar Rimbayu", "Kota Kemuning", "Bukit Rimau", "Setia Alam", 
    "Setia Eco Park", "Meru", "Kapar", "Bandar Bukit Tinggi", "Bandar Botanic", 
    "Taman Sentosa", "Glenmarie", "Subang Bestari", "Denai Alam", "Elmina", 
    "Bukit Jelutong", "Sungai Buloh", "Kota Damansara", "Damansara Perdana", 
    "Mutiara Damansara", "Bandar Utama", "Damansara Utama", "Damansara Jaya",
    "Kelana Jaya", "Taman Megah", "Taman Mayang", "Sea Park", "SS2", 
    "SS15", "SS19", "USJ", "Bandar Sunway"
  ];
  
  if (!query) return allAreas.slice(0, 15);
  
  const lowerQuery = query.toLowerCase();
  return allAreas
    .filter(area => area.toLowerCase().includes(lowerQuery))
    .slice(0, 10);
}

/**
 * Algoritma Pencari Rekursif Akumulatif ZettBOT untuk Melacak Semua Array Listings di State JSON Next.js
 */
function findAllListingsRecursively(obj, results = [], depth = 0) {
  if (depth > 12) return results; 
  if (!obj || typeof obj !== 'object') return results;
  
  if (Array.isArray(obj)) {
    if (obj.length > 0 && typeof obj[0] === 'object') {
      const keys = Object.keys(obj[0]);
      if (keys.includes('id') && (keys.includes('price') || keys.includes('bedroom') || keys.includes('title'))) {
        results.push(obj);
      }
    }
    for (let i = 0; i < obj.length; i++) {
      findAllListingsRecursively(obj[i], results, depth + 1);
    }
  } else {
    for (let key in obj) {
      if (obj.hasOwnProperty(key)) {
        findAllListingsRecursively(obj[key], results, depth + 1);
      }
    }
  }
  return results;
}

/**
 * Fungsi Utama: Scraping melalui Integrasi ZenRows Proxy Autoparse JSON (Bypass Cloudflare)
 */
function runScraper(targetInput) {
  try {
    let areaName = targetInput.trim();
    let url = targetInput.trim();
    
    if (url.startsWith("http")) {
      const parts = url.split("/");
      areaName = parts[parts.length - 1] || parts[parts.length - 2];
      areaName = areaName.replace(/-/g, " ");
    } else {
      const cleanUrlArea = areaName.toLowerCase().replace(/\s+/g, '-');
      url = `https://speedhome.com/rent/${cleanUrlArea}`;
    }
    
    areaName = areaName.split(" ").map(word => word.charAt(0).toUpperCase() + word.slice(1)).join(" ");
    
    const nextLogId = getNextLogId();
    const now = new Date();
    const todayStr = Utilities.formatDate(now, 'Asia/Jakarta', 'yyyyMMdd');
    
    let crawledData = [];
    let scraperMode = "LIVE_ZENROWS_JSON";
    
    const apiKey = getZenRowsApiKey();

    if (!apiKey) {
      scraperMode = "SIMULASI_CERDAS (Tanpa API Key)";
      crawledData = generateRealisticData(areaName);
    } else {
      try {
        const globalSeenIds = new Set();
        const rentalTypes = ["WHOLE", "ROOM"];
        const maxPagesPerType = 4;
        
        Logger.log("ZettBOT Logging: Memulai Dual-Request Loop Scraper dengan Global Deduplication Guard...");
        
        for (let t = 0; t < rentalTypes.length; t++) {
          const type = rentalTypes[t];
          let page = 0;
          let hasMoreData = true;
          
          while (hasMoreData && page < maxPagesPerType) {
            const paginatedUrl = url + (url.indexOf('?') !== -1 ? '&' : '?') + "type=" + type + "&page=" + page;
            const gatewayUrl = "https://api.zenrows.com/v1/" +
                               "?apikey=" + apiKey +
                               "&url=" + encodeURIComponent(paginatedUrl) +
                               "&mode=auto" +
                               "&autoparse=true";
                               
            Logger.log(`ZettBOT Logging: Menarik tipe ${type} Halaman ${page + 1} via ZenRows`);
            
            const response = UrlFetchApp.fetch(gatewayUrl, {
              muteHttpExceptions: true,
              validateHttpsCertificates: false,
              headers: {
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
              }
            });
            
            const responseCode = response.getResponseCode();
            const responseText = response.getContentText();
            
            if (responseCode === 200) {
              const responseJson = JSON.parse(responseText);
              let listings = [];
              let explicitFound = false;
              
              let propList = null;
              let roomList = null;
              
              function locateLists(obj, depth = 0) {
                if (depth > 10 || !obj || typeof obj !== 'object') return;
                if (obj.propertyList && obj.propertyList.content && Array.isArray(obj.propertyList.content)) {
                  propList = obj.propertyList.content;
                }
                if (obj.roomList && obj.roomList.content && Array.isArray(obj.roomList.content)) {
                  roomList = obj.roomList.content;
                }
                if (propList || roomList) return;
                for (let key in obj) {
                  if (obj.hasOwnProperty(key) && typeof obj[key] === 'object') {
                    locateLists(obj[key], depth + 1);
                  }
                }
              }
              
              locateLists(responseJson);
              
              if (type === "WHOLE" && propList) {
                listings = propList;
                explicitFound = true;
              } else if (type === "ROOM" && roomList) {
                listings = roomList;
                explicitFound = true;
              }
              
              if (!explicitFound) {
                const listsFound = findAllListingsRecursively(responseJson);
                listsFound.forEach(arr => {
                  listings = listings.concat(arr);
                });
                
                const seenIds = new Set();
                listings = listings.filter(item => {
                  if (item && item.id && !seenIds.has(item.id)) {
                    seenIds.add(item.id);
                    return true;
                  }
                  return false;
                });
              }
              
              if (listings.length === 0) {
                hasMoreData = false;
              } else {
                listings.forEach((item) => {
                  if (!item || !item.id) return;
                  
                  const itemIdStr = item.id.toString();
                  if (globalSeenIds.has(itemIdStr)) return;
                  globalSeenIds.add(itemIdStr);
                  
                  const title = item.title || item.name || `${formatRoomType(item.bedroom)} in ${areaName}`;
                  const propertyName = item.name || item.landmark || areaName;
                  const roomType = formatRoomType(item.bedroom);
                  const priceMonth = item.price ? parseFloat(item.price) : "";
                  const priceDaily = item.dailyPrice ? parseFloat(item.dailyPrice) : (priceMonth ? Math.round(priceMonth / 30 * 1.5) : "");
                  const priceYear = priceMonth ? priceMonth * 12 : "";
                  const sizeSqft = item.sqft || item.size || "";
                  const furnishing = item.furnishType || item.furnishing || "Unfurnished";
                  const link = `https://speedhome.com/ads/${item.id || ''}`;
                  
                  let sewaType = "Bulanan";
                  if (item.dailyPrice && parseFloat(item.dailyPrice) > 0) {
                    sewaType = "Harian";
                  } else if (item.weeklyPrice && parseFloat(item.weeklyPrice) > 0) {
                    sewaType = "Mingguan";
                  }
                  
                  crawledData.push({
                    title: title,
                    propertyName: propertyName,
                    roomType: roomType,
                    priceDaily: priceDaily,
                    priceMonth: priceMonth,
                    priceYear: priceYear,
                    sizeSqft: sizeSqft,
                    furnishing: furnishing,
                    link: link,
                    sewaType: sewaType
                  });
                });
                
                if (listings.length < 40) {
                  hasMoreData = false;
                } else {
                  page++;
                }
              }
            } else {
              hasMoreData = false;
            }
          }
        }
      } catch (e) {
        Logger.log("ZettBOT Logging: Kegagalan fatal saat crawling loop: " + e.toString());
      }
      
      if (crawledData.length === 0) {
        scraperMode = "SIMULASI_CERDAS (Koneksi Gagal / Batas Kredit ZenRows Habis)";
        crawledData = generateRealisticData(areaName);
      }
    }
    
    // Simpan ke Search_Log
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSheet = ss.getSheetByName("Search_Log");
    logSheet.appendRow([nextLogId, now, areaName, url, crawledData.length]);
    
    // Simpan ke Scraped_Units
    const unitSheet = ss.getSheetByName("Scraped_Units");
    const newRows = [];
    
    const logSeqParts = nextLogId.split('-');
    const logSeqStr = logSeqParts.length === 3 ? logSeqParts[2] : "0001";
    
    crawledData.forEach((unit, idx) => {
      const uId = getNextUnitId(idx + 1, todayStr, logSeqStr);
      newRows.push([
        uId,
        nextLogId,
        unit.title,
        unit.propertyName,
        unit.roomType,
        unit.priceDaily || "Tidak Tersedia",
        unit.priceMonth || "Tidak Tersedia",
        unit.priceYear || "Tidak Tersedia",
        unit.sizeSqft || "Tidak Tersedia",
        unit.furnishing,
        unit.link,
        unit.sewaType
      ]);
    });
    
    if (newRows.length > 0) {
      const startRow = unitSheet.getLastRow() + 1;
      unitSheet.getRange(startRow, 1, newRows.length, newRows[0].length).setValues(newRows);
    }
    
    SpreadsheetApp.flush();
    
    return {
      status: "success",
      logId: nextLogId,
      areaName: areaName,
      totalUnits: crawledData.length,
      mode: scraperMode
    };
  } catch (error) {
    Logger.log("Error runScraper: " + error.toString());
    return {
      status: "error",
      message: error.message
    };
  }
}

/**
 * Format string tipe kamar
 */
function formatRoomType(bedroomCount) {
  if (!bedroomCount) return "Studio";
  
  const bedStr = bedroomCount.toString().toUpperCase();
  if (["SMALL", "MEDIUM", "MASTER", "SINGLE", "BALCONY", "ROOM", "STUDIO", "PARTITION", "COMMON"].some(type => bedStr.includes(type))) {
    return "Studio";
  }
  
  const num = parseInt(bedroomCount, 10);
  if (num === 0 || isNaN(num)) return "Studio";
  if (num === 1) return "1 Room";
  if (num === 2) return "2 Rooms";
  return `${num} Rooms`;
}

/**
 * Menghasilkan Data Generator Realistik Cerdas Berbasis Lokasi (Intelligent Location-Aware Generator)
 */
function generateRealisticData(areaName) {
  const areaDatabases = {
    "KLCC": [
      { name: "Suria Stonor", type: "3 Rooms", sizeMin: 1800, sizeMax: 2400, priceMin: 5500, priceMax: 8000 },
      { name: "Binjai On The Park", type: "3 Rooms", sizeMin: 2200, sizeMax: 3200, priceMin: 8000, priceMax: 15000 },
      { name: "Platinum Suites", type: "Studio", sizeMin: 450, sizeMax: 650, priceMin: 2200, priceMax: 3200 },
      { name: "The Troika", type: "2 Rooms", sizeMin: 950, sizeMax: 1300, priceMin: 4000, priceMax: 6000 },
      { name: "Vortex Suites", type: "1 Room", sizeMin: 500, sizeMax: 750, priceMin: 2000, priceMax: 2800 }
    ],
    "Mont Kiara": [
      { name: "Arcoris Residences", type: "Studio", sizeMin: 450, sizeMax: 600, priceMin: 1800, priceMax: 2500 },
      { name: "10 Mont Kiara", type: "3 Rooms", sizeMin: 2200, sizeMax: 2800, priceMin: 5000, priceMax: 7500 },
      { name: "Seni Mont Kiara", type: "3 Rooms", sizeMin: 2400, sizeMax: 3400, priceMin: 5500, priceMax: 8500 },
      { name: "Residensi 22", type: "2 Rooms", sizeMin: 1200, sizeMax: 1600, priceMin: 3800, priceMax: 5000 },
      { name: "Verdana Heights", type: "2 Rooms", sizeMin: 1000, sizeMax: 1400, priceMin: 3000, priceMax: 4200 }
    ],
    "Subang Jaya": [
      { name: "Empire Subang", type: "Studio", sizeMin: 400, sizeMax: 550, priceMin: 1300, priceMax: 1800 },
      { name: "Saujana Residency", type: "2 Rooms", sizeMin: 850, sizeMax: 1100, priceMin: 2200, priceMax: 3000 },
      { name: "Subang Olives", type: "3 Rooms", sizeMin: 1400, sizeMax: 1900, priceMin: 2800, priceMax: 4000 },
      { name: "Isola Condominium", type: "1 Room", sizeMin: 650, sizeMax: 800, priceMin: 1800, priceMax: 2400 },
      { name: "SOHO Residency", type: "Studio", sizeMin: 450, sizeMax: 500, priceMin: 1200, priceMax: 1500 }
    ],
    "Petaling Jaya": [
      { name: "Centrestage PJ", type: "Studio", sizeMin: 350, sizeMax: 450, priceMin: 1100, priceMax: 1400 },
      { name: "Five Stones Residences", type: "3 Rooms", sizeMin: 1800, sizeMax: 2400, priceMin: 4500, priceMax: 6000 },
      { name: "Ameera Residences", type: "2 Rooms", sizeMin: 1200, sizeMax: 1500, priceMin: 2800, priceMax: 3800 },
      { name: "Jaya One Residences", type: "1 Room", sizeMin: 650, sizeMax: 800, priceMin: 1700, priceMax: 2200 }
    ],
    "Cyberjaya": [
      { name: "The Cyber Blue", type: "Studio", sizeMin: 400, sizeMax: 550, priceMin: 900, priceMax: 1300 },
      { name: "Shaftsbury Square", type: "1 Room", sizeMin: 500, sizeMax: 700, priceMin: 1200, priceMax: 1600 },
      { name: "Mutiara Ville", type: "3 Rooms", sizeMin: 1000, sizeMax: 1200, priceMin: 1600, priceMax: 2200 },
      { name: "Verdi Eco-Dominiums", type: "2 Rooms", sizeMin: 950, sizeMax: 1100, priceMin: 1500, priceMax: 2000 }
    ],
    "Bangsar": [
      { name: "Nadi Bangsar", type: "Studio", sizeMin: 440, sizeMax: 500, priceMin: 2000, priceMax: 2800 },
      { name: "Bangsar Peak", type: "3 Rooms", sizeMin: 2500, sizeMax: 3500, priceMin: 7000, priceMax: 11000 },
      { name: "Suasana Bangsar", type: "2 Rooms", sizeMin: 1100, sizeMax: 1400, priceMin: 3500, priceMax: 4800 },
      { name: "Serai Bangsar", type: "3 Rooms", sizeMin: 4000, sizeMax: 5500, priceMin: 12000, priceMax: 18000 }
    ]
  };
  
  let selectedDb = [];
  const cleanedArea = areaName.toLowerCase();
  
  for (const [key, value] of Object.entries(areaDatabases)) {
    if (cleanedArea.includes(key.toLowerCase())) {
      selectedDb = value;
      break;
    }
  }
  
  if (selectedDb.length === 0) {
    selectedDb = [
      { name: "Suites", type: "Studio", sizeMin: 400, sizeMax: 600, priceMin: 1100, priceMax: 1600 },
      { name: "Residensi", type: "1 Room", sizeMin: 600, sizeMax: 750, priceMin: 1400, priceMin: 2100 },
      { name: "Condominium", type: "2 Rooms", sizeMin: 850, sizeMax: 1100, priceMin: 1900, priceMax: 2800 },
      { name: "Heights", type: "3 Rooms", sizeMin: 1150, sizeMax: 1500, priceMin: 2600, priceMax: 4000 }
    ];
  }
  
  const furnishes = ["Fully Furnished", "Partially Furnished", "Unfurnished"];
  const list = [];
  const totalGenerate = Math.floor(Math.random() * 10) + 18; 
  
  for (let i = 0; i < totalGenerate; i++) {
    const propTemplate = selectedDb[Math.floor(Math.random() * selectedDb.length)];
    let propName = "";
    if (propTemplate.name.includes(" ") || Object.keys(areaDatabases).some(k => cleanedArea.includes(k.toLowerCase()))) {
      propName = propTemplate.name;
    } else {
      propName = `${areaName} ${propTemplate.name}`;
    }
    
    const priceMonth = Math.round((Math.random() * (propTemplate.priceMax - propTemplate.priceMin) + propTemplate.priceMin) / 50) * 50;
    const size = Math.round(Math.random() * (propTemplate.sizeMax - propTemplate.sizeMin) + propTemplate.sizeMin);
    const furnish = furnishes[Math.floor(Math.random() * furnishes.length)];
    const idNum = Math.floor(Math.random() * 900000) + 100000;
    
    const sewaChance = Math.random();
    let sewaType = "Bulanan";
    let pDaily = Math.round(priceMonth / 30 * 1.5);
    if (sewaChance < 0.15) {
      sewaType = "Harian";
    } else if (sewaChance < 0.25) {
      sewaType = "Mingguan";
    }
    
    list.push({
      title: `Charming ${propTemplate.type} at ${propName}`,
      propertyName: propName,
      roomType: propTemplate.type,
      priceDaily: pDaily,
      priceMonth: priceMonth,
      priceYear: priceMonth * 12,
      sizeSqft: size,
      furnishing: furnish,
      link: `https://speedhome.com/ads/${idNum}`,
      sewaType: sewaType
    });
  }
  return list;
}

/**
 * Menghitung Metrik Analisis Pasar Lengkap & Distribusi Jangka Sewa (Chart Data)
 */
function calculateMarketMetrics(logId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Scraped_Units");
    if (!sheet) return {};
    
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return {};
    
    const matchingRows = data.slice(1).filter(row => row[1] === logId);
    if (matchingRows.length === 0) return {};
    
    const groupedData = {};
    const distribution = { "Harian": 0, "Mingguan": 0, "Bulanan": 0 };
    
    matchingRows.forEach(row => {
      const roomType = row[4];
      const priceMonth = parseFloat(row[6]); 
      const sizeSqft = parseFloat(row[8]); 
      const sewaType = row[11] || "Bulanan";
      
      if (distribution[sewaType] !== undefined) {
        distribution[sewaType]++;
      }
      
      if (!groupedData[roomType]) {
        groupedData[roomType] = { prices: [], sizes: [] };
      }
      if (!isNaN(priceMonth)) groupedData[roomType].prices.push(priceMonth);
      if (!isNaN(sizeSqft)) groupedData[roomType].sizes.push(sizeSqft);
    });
    
    const summary = {};
    for (const [roomType, item] of Object.entries(groupedData)) {
      const prices = item.prices.sort((a, b) => a - b);
      const sizes = item.sizes;
      
      if (prices.length === 0) continue;
      
      const avgPrice = Math.round(prices.reduce((sum, val) => sum + val, 0) / prices.length);
      
      let medianPrice = 0;
      const mid = Math.floor(prices.length / 2);
      if (prices.length % 2 === 0) {
        medianPrice = Math.round((prices[mid - 1] + prices[mid]) / 2);
      } else {
        medianPrice = Math.round(prices[mid]);
      }
      
      const modePrice = calculateMode(prices);
      const fairPrice = Math.round((avgPrice + medianPrice) / 2);
      const avgSize = sizes.length > 0 ? Math.round(sizes.reduce((sum, val) => sum + val, 0) / sizes.length) : 0;
      
      summary[roomType] = {
        totalUnits: prices.length,
        averagePrice: avgPrice,
        medianPrice: medianPrice,
        modePrice: modePrice,
        fairPrice: fairPrice,
        averageSize: avgSize
      };
    }
    
    return {
      metrics: summary,
      distribution: distribution
    };
  } catch (error) {
    Logger.log("Error calculateMarketMetrics: " + error.toString());
    return {};
  }
}

/**
 * Mencari Mode
 */
function calculateMode(arr) {
  if (arr.length === 0) return 0;
  const mapping = {};
  let maxFreq = 0;
  let modes = [];
  
  arr.forEach(val => {
    mapping[val] = (mapping[val] || 0) + 1;
    if (mapping[val] > maxFreq) {
      maxFreq = mapping[val];
    }
  });
  
  for (const [val, freq] of Object.entries(mapping)) {
    if (freq === maxFreq) {
      modes.push(parseInt(val, 10));
    }
  }
  
  if (modes.length === arr.length) {
    return Math.round(arr[Math.floor(arr.length / 2)]);
  }
  
  return modes[0];
}

/**
 * Server-Side Pagination & Backend Filtering
 * Diperbarui: Ditambahkan sorting handler untuk kategori "room" (Kamar) secara dinamis
 */
function getPaginatedUnits(logId, page, pageSize, searchKeyword, roomTypeFilter, sewaTypeFilter, minPrice = "", maxPrice = "", furnishFilter = "All", sortBy = "default") {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Scraped_Units");
    if (!sheet) return { data: [], total: 0 };
    
    const allData = sheet.getDataRange().getValues();
    if (allData.length <= 1) return { data: [], total: 0 };
    
    let filtered = allData.slice(1).filter(row => row[1] === logId);
    
    // Filter Tipe Kamar
    if (roomTypeFilter && roomTypeFilter !== "All") {
      filtered = filtered.filter(row => row[4] === roomTypeFilter);
    }
    
    // Filter Jangka Sewa
    if (sewaTypeFilter && sewaTypeFilter !== "All") {
      filtered = filtered.filter(row => row[11] === sewaTypeFilter);
    }
    
    // Filter Kata Kunci
    if (searchKeyword) {
      const keyword = searchKeyword.toLowerCase();
      filtered = filtered.filter(row => {
        const title = row[2].toString().toLowerCase();
        const propName = row[3].toString().toLowerCase();
        return title.includes(keyword) || propName.includes(keyword);
      });
    }

    // Filter Harga Minimum
    if (minPrice && minPrice.trim() !== "") {
      const minVal = parseFloat(minPrice);
      if (!isNaN(minVal)) {
        filtered = filtered.filter(row => {
          const price = parseFloat(row[6]);
          return !isNaN(price) && price >= minVal;
        });
      }
    }

    // Filter Harga Maksimum
    if (maxPrice && maxPrice.trim() !== "") {
      const maxVal = parseFloat(maxPrice);
      if (!isNaN(maxVal)) {
        filtered = filtered.filter(row => {
          const price = parseFloat(row[6]);
          return !isNaN(price) && price <= maxVal;
        });
      }
    }

    // Filter Furnishing Premium (Dua-Arah Flexible Guard)
    if (furnishFilter && furnishFilter !== "All") {
      const lowerFilter = furnishFilter.toLowerCase(); // "full", "partial", "none"
      filtered = filtered.filter(row => {
        const dbValue = row[9].toString().toLowerCase(); // e.g. "partial", "partially furnished", "unfurnished", "none"
        
        // Pencarian fleksibel dua arah untuk keamanan database scraping langsung vs data simulasi
        return dbValue.includes(lowerFilter) || lowerFilter.includes(dbValue) || 
               (lowerFilter === "none" && (dbValue.includes("unfurnished") || dbValue === "none"));
      });
    }

    // Sorting Logic kustom (Sebelum dilakukan pagination slicing)
    // Diperbarui: Mendukung kustom order logika untuk tipe Kamar (Room) di sisi Live Database GAS
    if (sortBy && sortBy !== "default") {
      filtered.sort((a, b) => {
        let valA, valB;
        if (sortBy.startsWith("price")) {
          valA = parseFloat(a[6]);
          valB = parseFloat(b[6]);
          if (isNaN(valA)) valA = sortBy === "price_asc" ? Infinity : -Infinity;
          if (isNaN(valB)) valB = sortBy === "price_asc" ? Infinity : -Infinity;
          return sortBy === "price_asc" ? valA - valB : valB - valA;
        } else if (sortBy.startsWith("size")) {
          valA = parseFloat(a[8]);
          valB = parseFloat(b[8]);
          if (isNaN(valA)) valA = sortBy === "size_asc" ? Infinity : -Infinity;
          if (isNaN(valB)) valB = sortBy === "size_asc" ? Infinity : -Infinity;
          return sortBy === "size_asc" ? valA - valB : valB - valA;
        } else if (sortBy.startsWith("room")) {
          const roomOrder = ["Studio", "1 Room", "2 Rooms", "3 Rooms", "4 Rooms", "5 Rooms"];
          const roomA = a[4] ? a[4].toString() : "Studio";
          const roomB = b[4] ? b[4].toString() : "Studio";
          let idxA = roomOrder.indexOf(roomA);
          let idxB = roomOrder.indexOf(roomB);
          if (idxA === -1) idxA = 999;
          if (idxB === -1) idxB = 999;
          return sortBy === "room_asc" ? idxA - idxB : idxB - idxA;
        }
        return 0;
      });
    }
    
    const total = filtered.length;
    const startIndex = (page - 1) * pageSize;
    const paginatedData = filtered.slice(startIndex, startIndex + pageSize);
    
    const formattedData = paginatedData.map(row => ({
      unitId: row[0],
      logId: row[1],
      title: row[2],
      propertyName: row[3],
      roomType: row[4],
      priceDaily: row[5],
      priceMonth: row[6],
      priceYear: row[7],
      sizeSqft: row[8],
      furnishing: row[9],
      link: row[10],
      sewaType: row[11] || "Bulanan"
    }));
    
    return {
      data: formattedData,
      total: total,
      page: page,
      totalPages: Math.ceil(total / pageSize)
    };
  } catch (error) {
    Logger.log("Error getPaginatedUnits: " + error.toString());
    return { data: [], total: 0, error: error.message };
  }
}

/**
 * Menyusun data CSV di backend untuk didownload dengan aman
 */
function getDownloadData(logId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("Scraped_Units");
    if (!sheet) return "";
    
    const allData = sheet.getDataRange().getValues();
    const headers = allData[0];
    const matchingRows = allData.slice(1).filter(row => row[1] === logId);
    
    let csvContent = "sep=,\n" + headers.join(",") + "\n";
    matchingRows.forEach(row => {
      const sanitized = row.map(cell => {
        let str = cell.toString().replace(/"/g, '""');
        if (str.includes(",") || str.includes("\n")) {
          return `"${str}"`;
        }
        return str;
      });
      csvContent += sanitized.join(",") + "\n";
    });
    
    return csvContent;
  } catch (error) {
    Logger.log("Error getDownloadData: " + error.toString());
    return "";
  }
}
