/**
 * Arcanorum Ages - Google Sheets Civilization-like WEGO simulation.
 *
 * Один named range NR_DB хранит все сущности по колонкам (A:K),
 * каждая ячейка = JSON-объект.
 */

const NR_DB_NAME = 'NR_DB';

const DB_COLUMNS = {
  meta: 0,
  rules: 1,
  players: 2,
  cities: 3,
  units: 4,
  tiles: 5,
  districts: 6,
  buildings: 7,
  orders: 8,
  reports: 9,
  indexes: 10,
};

const PHASES = ['CITY', 'UNIT', 'COMBAT', 'ECONOMY'];

const TERRAIN_ALLOWED_FOR_DISTRICT = {
  CAMPUS: ['PLAINS', 'GRASSLAND', 'DESERT', 'TUNDRA'],
  ENCAMPMENT: ['PLAINS', 'GRASSLAND', 'DESERT', 'TUNDRA'],
  HOLY_SITE: ['PLAINS', 'GRASSLAND', 'DESERT', 'TUNDRA'],
  COMMERCIAL_HUB: ['PLAINS', 'GRASSLAND', 'DESERT', 'TUNDRA'],
  INDUSTRIAL_ZONE: ['PLAINS', 'GRASSLAND', 'DESERT', 'TUNDRA'],
};

/** Runtime-контекст для функций без db-параметра по ТЗ. */
const RuntimeContext = {
  db: null,
  byTypeAndId: null,
};

/** ---------- Общие утилиты ---------- */

function deepClone(value) {
  return JSON.parse(JSON.stringify(value));
}

function safeParseJSON(raw, fallback) {
  try {
    return JSON.parse(raw);
  } catch (e) {
    return fallback;
  }
}

function entityColumnByType(type) {
  const map = {
    Meta: 'meta',
    Rule: 'rules',
    Player: 'players',
    City: 'cities',
    Unit: 'units',
    Tile: 'tiles',
    District: 'districts',
    Building: 'buildings',
    Order: 'orders',
    Report: 'reports',
    Index: 'indexes',
  };
  return map[type] || null;
}

function setCurrentDB(db) {
  RuntimeContext.db = db;
  RuntimeContext.byTypeAndId = null;
}

/** ---------- PART 1. DB LAYER ---------- */

/**
 * Считывает весь NR_DB одним getValues(), парсит JSON по колонкам.
 */
function loadDB() {
  const range = SpreadsheetApp.getActive().getRangeByName(NR_DB_NAME);
  if (!range) {
    throw new Error('Named range NR_DB not found.');
  }

  const values = range.getValues();
  const db = {
    meta: [],
    rules: [],
    players: [],
    cities: [],
    units: [],
    tiles: [],
    districts: [],
    buildings: [],
    orders: [],
    reports: [],
    indexes: [],
  };

  for (let r = 0; r < values.length; r++) {
    readColumnCell(values[r], DB_COLUMNS.meta, db.meta);
    readColumnCell(values[r], DB_COLUMNS.rules, db.rules);
    readColumnCell(values[r], DB_COLUMNS.players, db.players);
    readColumnCell(values[r], DB_COLUMNS.cities, db.cities);
    readColumnCell(values[r], DB_COLUMNS.units, db.units);
    readColumnCell(values[r], DB_COLUMNS.tiles, db.tiles);
    readColumnCell(values[r], DB_COLUMNS.districts, db.districts);
    readColumnCell(values[r], DB_COLUMNS.buildings, db.buildings);
    readColumnCell(values[r], DB_COLUMNS.orders, db.orders);
    readColumnCell(values[r], DB_COLUMNS.reports, db.reports);
    readColumnCell(values[r], DB_COLUMNS.indexes, db.indexes);
  }

  return db;
}

function readColumnCell(row, colIndex, targetArray) {
  const raw = row[colIndex];
  if (raw === '' || raw === null) return;

  const obj = typeof raw === 'string' ? safeParseJSON(raw, null) : raw;
  if (!obj) return;

  if (!obj.id || !obj.type) {
    throw new Error('Invalid entity in NR_DB: each entity must have id and type.');
  }
  targetArray.push(obj);
}

/**
 * Сохранение db обратно в NR_DB через writeDB.
 */
function saveDB(db) {
  writeDB(db);
}

/**
 * Полная запись БД в named range одним setValues().
 * Минимизируем операции: 1 read + 1 write.
 */
function writeDB(db) {
  const range = SpreadsheetApp.getActive().getRangeByName(NR_DB_NAME);
  if (!range) {
    throw new Error('Named range NR_DB not found.');
  }

  const rowsCount = range.getNumRows();
  const colsCount = range.getNumColumns();
  const maxLogicalRows = Math.max(
    db.meta.length,
    db.rules.length,
    db.players.length,
    db.cities.length,
    db.units.length,
    db.tiles.length,
    db.districts.length,
    db.buildings.length,
    db.orders.length,
    db.reports.length,
    db.indexes.length,
    1
  );

  if (maxLogicalRows > rowsCount) {
    throw new Error('NR_DB range is too small. Increase named range rows.');
  }

  const values = Array.from({ length: rowsCount }, () => Array(colsCount).fill(''));

  writeColumn(values, DB_COLUMNS.meta, db.meta);
  writeColumn(values, DB_COLUMNS.rules, db.rules);
  writeColumn(values, DB_COLUMNS.players, db.players);
  writeColumn(values, DB_COLUMNS.cities, db.cities);
  writeColumn(values, DB_COLUMNS.units, db.units);
  writeColumn(values, DB_COLUMNS.tiles, db.tiles);
  writeColumn(values, DB_COLUMNS.districts, db.districts);
  writeColumn(values, DB_COLUMNS.buildings, db.buildings);
  writeColumn(values, DB_COLUMNS.orders, db.orders);
  writeColumn(values, DB_COLUMNS.reports, db.reports);
  writeColumn(values, DB_COLUMNS.indexes, db.indexes);

  range.setValues(values);
}

function writeColumn(values, colIndex, entities) {
  for (let i = 0; i < entities.length; i++) {
    values[i][colIndex] = JSON.stringify(entities[i]);
  }
}

/** ---------- PART 2. INDEXES ---------- */

/**
 * Строит in-memory индексы и сохраняет их snapshot в db.indexes.
 */
function buildIndexes(db) {
  const byTypeAndId = {};

  Object.keys(DB_COLUMNS).forEach((collectionName) => {
    const arr = db[collectionName] || [];
    byTypeAndId[collectionName] = {};
    for (let i = 0; i < arr.length; i++) {
      const entity = arr[i];
      byTypeAndId[collectionName][entity.id] = i;
    }
  });

  RuntimeContext.byTypeAndId = byTypeAndId;

  db.indexes = Object.keys(byTypeAndId).map((collectionName) => ({
    id: `IDX_${collectionName.toUpperCase()}`,
    type: 'Index',
    collection: collectionName,
    map: byTypeAndId[collectionName],
    updatedAt: new Date().toISOString(),
  }));

  return byTypeAndId;
}

/**
 * Возвращает сущность по типу коллекции (например, 'cities') и id.
 */
function getById(type, id) {
  if (!RuntimeContext.db || !RuntimeContext.byTypeAndId) {
    throw new Error('Indexes not initialized. Call setCurrentDB + buildIndexes first.');
  }

  const collection = RuntimeContext.db[type];
  const idx = RuntimeContext.byTypeAndId[type] && RuntimeContext.byTypeAndId[type][id];
  if (collection == null || idx == null) return null;
  return collection[idx] || null;
}

/**
 * Обновляет/добавляет сущность в соответствующую коллекцию и индекс.
 */
function updateEntity(type, entity) {
  if (!entity || !entity.id || !entity.type) {
    throw new Error('updateEntity requires entity with id and type.');
  }
  if (!RuntimeContext.db || !RuntimeContext.byTypeAndId) {
    throw new Error('Indexes not initialized. Call setCurrentDB + buildIndexes first.');
  }

  const collection = RuntimeContext.db[type];
  if (!collection) throw new Error(`Unknown collection: ${type}`);

  const typeIndex = RuntimeContext.byTypeAndId[type] || {};
  const existingPos = typeIndex[entity.id];

  if (existingPos == null) {
    collection.push(entity);
    typeIndex[entity.id] = collection.length - 1;
  } else {
    collection[existingPos] = entity;
  }

  RuntimeContext.byTypeAndId[type] = typeIndex;
}

/** ---------- PART 3. ORDERS ---------- */

function parseOrders(db) {
  return (db.orders || []).filter((o) => o.type === 'Order');
}

function validateOrderSchema(order) {
  if (!order || typeof order !== 'object') return false;
  if (!order.id || !order.type || !order.playerId) return false;
  if (order.type !== 'Order') return false;
  if (!order.phase || PHASES.indexOf(order.phase) === -1) return false;
  if (!order.action) return false;
  return true;
}

function validateOrderGameRules(order, db) {
  // Общие проверки.
  const player = db.players.find((p) => p.id === order.playerId);
  if (!player) return { ok: false, reason: `Unknown player: ${order.playerId}` };

  // Проверки по action.
  if (order.action === 'MOVE_UNIT') {
    const unit = db.units.find((u) => u.id === order.unitId);
    if (!unit) return { ok: false, reason: `Unit not found: ${order.unitId}` };
    if (unit.playerId !== order.playerId) return { ok: false, reason: 'Unit does not belong to player' };
    if (!order.toTileId) return { ok: false, reason: 'toTileId is required' };

    const toTile = db.tiles.find((t) => t.id === order.toTileId);
    if (!toTile) return { ok: false, reason: `Tile not found: ${order.toTileId}` };

    if ((unit.movesLeft || 0) < 1) return { ok: false, reason: 'Unit has no movement points' };

    if (toTile.isWater && !unit.canEmbark) {
      return { ok: false, reason: 'Unit cannot move to water tile' };
    }
  }

  if (order.action === 'PLACE_DISTRICT') {
    const city = db.cities.find((c) => c.id === order.cityId);
    if (!city) return { ok: false, reason: `City not found: ${order.cityId}` };
    if (city.playerId !== order.playerId) return { ok: false, reason: 'City does not belong to player' };

    const tile = db.tiles.find((t) => t.id === order.tileId);
    if (!tile) return { ok: false, reason: `Tile not found: ${order.tileId}` };

    const districtType = order.districtType || 'CAMPUS';
    const allowedTerrains = TERRAIN_ALLOWED_FOR_DISTRICT[districtType] || [];
    if (allowedTerrains.length && allowedTerrains.indexOf(tile.terrain) === -1) {
      return { ok: false, reason: `Terrain ${tile.terrain} not allowed for ${districtType}` };
    }

    const occupiedByDistrict = db.districts.some((d) => d.tileId === tile.id);
    const occupiedByCity = db.cities.some((c) => c.tileId === tile.id);
    if (occupiedByDistrict || occupiedByCity) {
      return { ok: false, reason: 'Tile is already occupied' };
    }
  }

  if (order.action === 'SET_CITY_PRODUCTION') {
    const city = db.cities.find((c) => c.id === order.cityId);
    if (!city) return { ok: false, reason: `City not found: ${order.cityId}` };
    if (city.playerId !== order.playerId) return { ok: false, reason: 'City does not belong to player' };
    if (!order.productionType) return { ok: false, reason: 'productionType is required' };
  }

  return { ok: true };
}

function enqueueOrders(db) {
  const rawOrders = parseOrders(db);
  const accepted = [];

  for (let i = 0; i < rawOrders.length; i++) {
    const order = rawOrders[i];

    if (!validateOrderSchema(order)) {
      addReport(order.playerId || 'UNKNOWN', `Order ${order.id || 'NO_ID'} rejected: invalid schema`);
      continue;
    }

    const validation = validateOrderGameRules(order, db);
    if (!validation.ok) {
      addReport(order.playerId, `Order ${order.id} rejected: ${validation.reason}`);
      continue;
    }

    accepted.push(order);
  }

  return accepted;
}

/** ---------- PART 4. RESOLVE TURN ---------- */

function resolveTurn() {
  const db = loadDB();
  setCurrentDB(db);
  buildIndexes(db);

  const acceptedOrders = enqueueOrders(db);
  const phaseOrders = splitOrdersByPhase(acceptedOrders);

  applyCityPhase(db, phaseOrders.CITY || []);
  applyUnitPhase(db, phaseOrders.UNIT || []);
  applyCombatPhase(db, phaseOrders.COMBAT || []);
  applyEconomyPhase(db, phaseOrders.ECONOMY || []);

  // Генерация публичного summary.
  addPublicReport(`Turn resolved. Orders accepted: ${acceptedOrders.length}`);

  // Очистка очереди приказов после резолва.
  db.orders = [];

  // Увеличение хода.
  incrementTurn(db);

  // Пересборка индексов перед сохранением.
  buildIndexes(db);
  saveDB(db);
}

function splitOrdersByPhase(orders) {
  const out = { CITY: [], UNIT: [], COMBAT: [], ECONOMY: [] };
  orders.forEach((o) => out[o.phase].push(o));
  return out;
}

function incrementTurn(db) {
  let turnMeta = db.meta.find((m) => m.id === 'META_TURN');
  if (!turnMeta) {
    turnMeta = { id: 'META_TURN', type: 'Meta', turn: 1, updatedAt: new Date().toISOString() };
    db.meta.push(turnMeta);
  } else {
    turnMeta.turn = (turnMeta.turn || 0) + 1;
    turnMeta.updatedAt = new Date().toISOString();
  }
}

/** ---------- PART 5. GAME LOGIC ---------- */

function applyCityPhase(db, cityOrders) {
  // 1) Приказы городов.
  cityOrders.forEach((order) => {
    if (order.action === 'PLACE_DISTRICT') {
      executePlaceDistrict(order, db);
    }

    if (order.action === 'SET_CITY_PRODUCTION') {
      const city = getById('cities', order.cityId);
      if (!city) return;
      city.productionQueue = city.productionQueue || [];
      city.productionQueue[0] = {
        type: order.productionType,
        cost: Number(order.cost || 40),
        progress: Number(order.progress || 0),
      };
      updateEntity('cities', city);
      addReport(order.playerId, `City ${city.id} set production: ${order.productionType}`);
    }
  });

  // 2) Естественная фаза роста/производства всех городов.
  db.cities.forEach((city) => {
    // Рост населения.
    const foodYield = Number(city.foodYield || 2);
    city.foodStorage = Number(city.foodStorage || 0) + foodYield;
    const foodRequired = Number(city.foodToGrow || Math.max(10, (city.population || 1) * 8));

    if (city.foodStorage >= foodRequired) {
      city.foodStorage -= foodRequired;
      city.population = Number(city.population || 1) + 1;
      addReport(city.playerId, `City ${city.id} grew to population ${city.population}`);
    }

    // Производство.
    const prodYield = Number(city.productionYield || 2);
    city.productionQueue = city.productionQueue || [];
    if (city.productionQueue.length > 0) {
      city.productionQueue[0].progress = Number(city.productionQueue[0].progress || 0) + prodYield;
      const targetCost = Number(city.productionQueue[0].cost || 40);
      if (city.productionQueue[0].progress >= targetCost) {
        const completed = city.productionQueue.shift();
        addReport(city.playerId, `City ${city.id} completed ${completed.type}`);
      }
    }

    updateEntity('cities', city);
  });
}

function applyUnitPhase(db, unitOrders) {
  // Сначала восстанавливаем movement points в начале unit phase.
  db.units.forEach((unit) => {
    unit.movesLeft = Number(unit.maxMoves || 2);
    updateEntity('units', unit);
  });

  unitOrders.forEach((order) => {
    if (order.action === 'MOVE_UNIT') {
      executeMoveUnit(order, db);
    }
  });
}

function applyCombatPhase(db, combatOrders) {
  // Минимальная поддержка: логируем приказы боя, полноценный бой можно расширять.
  combatOrders.forEach((order) => {
    addReport(order.playerId, `Combat order accepted: ${order.id}`);
  });
}

function applyEconomyPhase(db, economyOrders) {
  // Минимальная поддержка экономики: обработка приказов + доход золота.
  economyOrders.forEach((order) => {
    addReport(order.playerId, `Economy order processed: ${order.id}`);
  });

  db.players.forEach((player) => {
    player.gold = Number(player.gold || 0) + Number(player.goldPerTurn || 5);
    updateEntity('players', player);
  });
}

function executeMoveUnit(order, db) {
  const unit = getById('units', order.unitId);
  if (!unit) return;

  const tile = getById('tiles', order.toTileId);
  if (!tile) return;

  if ((unit.movesLeft || 0) < 1) {
    addReport(order.playerId, `Move failed for ${unit.id}: no movement points`);
    return;
  }

  const occupied = db.units.some((u) => u.id !== unit.id && u.tileId === tile.id);
  if (occupied) {
    addReport(order.playerId, `Move failed for ${unit.id}: destination occupied`);
    return;
  }

  unit.tileId = tile.id;
  unit.movesLeft = Number(unit.movesLeft || 0) - 1;
  updateEntity('units', unit);
  addReport(order.playerId, `Unit ${unit.id} moved to ${tile.id}`);
}

function executePlaceDistrict(order, db) {
  const city = getById('cities', order.cityId);
  const tile = getById('tiles', order.tileId);
  if (!city || !tile) return;

  const districtType = order.districtType || 'CAMPUS';
  const districtId = `DISTRICT_${city.id}_${districtType}_${tile.id}`;

  const validation = validateOrderGameRules(order, db);
  if (!validation.ok) {
    addReport(order.playerId, `District placement failed: ${validation.reason}`);
    return;
  }

  const district = {
    id: districtId,
    type: 'District',
    cityId: city.id,
    tileId: tile.id,
    districtType: districtType,
    playerId: city.playerId,
    createdAtTurn: currentTurn(db),
  };

  updateEntity('districts', district);
  addReport(order.playerId, `District ${districtType} placed on ${tile.id}`);
}

function currentTurn(db) {
  const metaTurn = db.meta.find((m) => m.id === 'META_TURN');
  return metaTurn ? Number(metaTurn.turn || 0) : 0;
}

/** ---------- PART 6. REPORTS ---------- */

function addReport(playerId, message) {
  if (!RuntimeContext.db) {
    throw new Error('Runtime DB is not initialized.');
  }

  const report = {
    id: `REPORT_${new Date().getTime()}_${Math.floor(Math.random() * 100000)}`,
    type: 'Report',
    playerId: playerId,
    visibility: 'PRIVATE',
    message: message,
    createdAt: new Date().toISOString(),
    turn: currentTurn(RuntimeContext.db),
  };

  RuntimeContext.db.reports.push(report);
}

function addPublicReport(message) {
  if (!RuntimeContext.db) {
    throw new Error('Runtime DB is not initialized.');
  }

  const report = {
    id: `REPORT_PUBLIC_${new Date().getTime()}_${Math.floor(Math.random() * 100000)}`,
    type: 'Report',
    playerId: 'ALL',
    visibility: 'PUBLIC',
    message: message,
    createdAt: new Date().toISOString(),
    turn: currentTurn(RuntimeContext.db),
  };

  RuntimeContext.db.reports.push(report);
}

/** ---------- PART 7. CLIENT LOGIC ---------- */

/**
 * Локальная проверка на клиенте.
 * state: { worldBase, rules, ordersDraft }
 */
function validateOrderLocally(order, state) {
  const projected = rebuildProjectedState(state.worldBase, state.ordersDraft || []);

  if (!validateOrderSchema(order)) {
    return { ok: false, reason: 'Invalid schema' };
  }

  // Используем те же game-rules правила, но на projected state.
  const validation = validateOrderGameRules(order, projected);
  return validation.ok ? { ok: true } : validation;
}

/**
 * Применяет preview одного приказа поверх переданного state.
 * Возвращает новый state (immutability-friendly).
 */
function applyOrderPreview(order, state) {
  const nextState = deepClone(state);

  const schemaOk = validateOrderSchema(order);
  if (!schemaOk) return nextState;

  const rulesOk = validateOrderGameRules(order, nextState).ok;
  if (!rulesOk) return nextState;

  if (order.action === 'MOVE_UNIT') {
    const unit = nextState.units.find((u) => u.id === order.unitId);
    if (unit) {
      unit.tileId = order.toTileId;
      unit.movesLeft = Math.max(0, Number(unit.movesLeft || 0) - 1);
    }
  }

  if (order.action === 'PLACE_DISTRICT') {
    nextState.districts.push({
      id: `PREVIEW_DISTRICT_${order.cityId}_${order.districtType || 'CAMPUS'}_${order.tileId}`,
      type: 'District',
      cityId: order.cityId,
      tileId: order.tileId,
      districtType: order.districtType || 'CAMPUS',
      playerId: order.playerId,
      isPreview: true,
    });
  }

  if (order.action === 'SET_CITY_PRODUCTION') {
    const city = nextState.cities.find((c) => c.id === order.cityId);
    if (city) {
      city.productionQueue = city.productionQueue || [];
      city.productionQueue[0] = {
        type: order.productionType,
        cost: Number(order.cost || 40),
        progress: Number(order.progress || 0),
      };
    }
  }

  return nextState;
}

/**
 * Формирует projected state:
 * effectiveState = worldBase + ordersDraft
 */
function rebuildProjectedState(world, orders) {
  let projected = deepClone(world);
  const draftOrders = orders || [];

  for (let i = 0; i < draftOrders.length; i++) {
    projected = applyOrderPreview(draftOrders[i], projected);
  }

  return projected;
}
