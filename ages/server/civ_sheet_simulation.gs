/**
 * Arcanorum Ages - Google Sheets WEGO simulation core.
 *
 * Вся БД хранится в одном named range: NR_DB
 * Колонки A:K = разные коллекции, каждая ячейка = JSON entity ({id,type,...}).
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

/**
 * Глобальный runtime-контекст:
 * - active DB
 * - in-memory индексы по коллекциям
 */
const RuntimeContext = {
  db: null,
  byCollectionAndId: null,
};

const DEFAULT_NR_DB_ROWS = 5000;
const DEFAULT_NR_DB_COLS = 11; // A:K

/** -------------------- UTIL -------------------- */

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

function setCurrentDB(db) {
  RuntimeContext.db = db;
  RuntimeContext.byCollectionAndId = null;
}

function getOrderPayload(order) {
  return order && order.payload ? order.payload : {};
}

function currentTurn(db) {
  const metaTurn = (db.meta || []).find((m) => m.id === 'META_TURN');
  return metaTurn ? Number(metaTurn.turn || 0) : 0;
}

/**
 * Возвращает named range NR_DB.
 * Если диапазон отсутствует — создаёт его автоматически на активном листе.
 */
function getOrCreateDBRange() {
  const ss = SpreadsheetApp.getActive();
  const existing = ss.getRangeByName(NR_DB_NAME);
  if (existing) return existing;

  const sheet = ss.getActiveSheet();
  if (!sheet) throw new Error('No active sheet found to create NR_DB.');

  if (sheet.getMaxRows() < DEFAULT_NR_DB_ROWS) {
    sheet.insertRowsAfter(sheet.getMaxRows(), DEFAULT_NR_DB_ROWS - sheet.getMaxRows());
  }
  if (sheet.getMaxColumns() < DEFAULT_NR_DB_COLS) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), DEFAULT_NR_DB_COLS - sheet.getMaxColumns());
  }

  const created = sheet.getRange(1, 1, DEFAULT_NR_DB_ROWS, DEFAULT_NR_DB_COLS);
  ss.setNamedRange(NR_DB_NAME, created);
  return created;
}

/** -------------------- PART 1. DB LAYER -------------------- */

function loadDB() {
  const range = getOrCreateDBRange();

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

  // Единый entity contract обязателен для ВСЕХ колонок, включая META/RULES/INDEXES.
  if (!obj.id || !obj.type) {
    throw new Error('Invalid NR_DB entity: each JSON object must contain id and type.');
  }
  targetArray.push(obj);
}

function saveDB(db) {
  writeDB(db);
}

function writeDB(db) {
  const range = getOrCreateDBRange();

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
    throw new Error('NR_DB named range is too small. Increase row count.');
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

/** -------------------- PART 2. INDEXES -------------------- */

function buildIndexes(db) {
  const byCollectionAndId = {};

  Object.keys(DB_COLUMNS).forEach((collectionName) => {
    const arr = db[collectionName] || [];
    byCollectionAndId[collectionName] = {};
    for (let i = 0; i < arr.length; i++) {
      byCollectionAndId[collectionName][arr[i].id] = i;
    }
  });

  RuntimeContext.byCollectionAndId = byCollectionAndId;

  // Snapshot индексов в колонку INDEXES (для диагностики/дебага).
  db.indexes = Object.keys(byCollectionAndId).map((collectionName) => ({
    id: `IDX_${collectionName.toUpperCase()}`,
    type: 'Index',
    collection: collectionName,
    map: byCollectionAndId[collectionName],
    updatedAt: new Date().toISOString(),
  }));

  return byCollectionAndId;
}

function getById(collection, id) {
  if (!RuntimeContext.db || !RuntimeContext.byCollectionAndId) {
    throw new Error('Indexes are not initialized. Call setCurrentDB() and buildIndexes() first.');
  }

  const arr = RuntimeContext.db[collection];
  const idxMap = RuntimeContext.byCollectionAndId[collection];
  if (!arr || !idxMap) return null;

  const idx = idxMap[id];
  if (idx == null) return null;
  return arr[idx] || null;
}

function updateEntity(collection, entity) {
  if (!entity || !entity.id || !entity.type) {
    throw new Error('updateEntity(collection, entity): entity must contain id and type.');
  }
  if (!RuntimeContext.db || !RuntimeContext.byCollectionAndId) {
    throw new Error('Indexes are not initialized. Call setCurrentDB() and buildIndexes() first.');
  }

  const arr = RuntimeContext.db[collection];
  const idxMap = RuntimeContext.byCollectionAndId[collection];
  if (!arr || !idxMap) throw new Error(`Unknown DB collection: ${collection}`);

  const existingIdx = idxMap[entity.id];
  if (existingIdx == null) {
    arr.push(entity);
    idxMap[entity.id] = arr.length - 1;
  } else {
    arr[existingIdx] = entity;
  }
}

/** -------------------- PART 3. ORDERS -------------------- */

function parseOrders(db) {
  return (db.orders || []).filter((o) => o.type === 'Order');
}

/**
 * Единая схема приказа:
 * {
 *   id, type:'Order', playerId, phase, action,
 *   payload:{...},
 *   clientValidation?, serverValidation?, status?
 * }
 */
function validateOrderSchema(order) {
  if (!order || typeof order !== 'object') return false;
  if (!order.id || !order.type || !order.playerId || !order.phase || !order.action) return false;
  if (order.type !== 'Order') return false;
  if (PHASES.indexOf(order.phase) === -1) return false;
  if (!order.payload || typeof order.payload !== 'object') return false;
  return true;
}

function validateOrderGameRules(order, db) {
  const payload = getOrderPayload(order);

  const player = getById('players', order.playerId);
  if (!player) return { ok: false, reason: `Unknown player: ${order.playerId}` };

  if (order.action === 'MOVE_UNIT') {
    const unit = getById('units', payload.unitId);
    if (!unit) return { ok: false, reason: `Unit not found: ${payload.unitId}` };
    if (unit.playerId !== order.playerId) return { ok: false, reason: 'Unit does not belong to player' };

    const toTile = getById('tiles', payload.toTileId);
    if (!toTile) return { ok: false, reason: `Tile not found: ${payload.toTileId}` };

    if ((unit.movesLeft || 0) < 1) return { ok: false, reason: 'Unit has no movement points' };
    if (toTile.isWater && !unit.canEmbark) return { ok: false, reason: 'Unit cannot enter water tile' };

    const occupied = db.units.some((u) => u.id !== unit.id && u.tileId === toTile.id);
    if (occupied) return { ok: false, reason: 'Destination tile occupied by unit' };
  }

  if (order.action === 'SET_CITY_PRODUCTION') {
    const city = getById('cities', payload.cityId);
    if (!city) return { ok: false, reason: `City not found: ${payload.cityId}` };
    if (city.playerId !== order.playerId) return { ok: false, reason: 'City does not belong to player' };
    if (!payload.productionType) return { ok: false, reason: 'payload.productionType is required' };
  }

  if (order.action === 'PLACE_DISTRICT') {
    const districtCheck = validateDistrictPlacement(order, db);
    if (!districtCheck.ok) return districtCheck;
  }

  return { ok: true };
}

function validateDistrictPlacement(order, db) {
  const payload = getOrderPayload(order);

  const city = getById('cities', payload.cityId);
  if (!city) return { ok: false, reason: `City not found: ${payload.cityId}` };
  if (city.playerId !== order.playerId) return { ok: false, reason: 'City does not belong to player' };

  const tile = getById('tiles', payload.tileId);
  if (!tile) return { ok: false, reason: `Tile not found: ${payload.tileId}` };

  const districtType = payload.districtType || 'CAMPUS';
  const allowedTerrains = TERRAIN_ALLOWED_FOR_DISTRICT[districtType] || [];
  if (allowedTerrains.length > 0 && allowedTerrains.indexOf(tile.terrain) === -1) {
    return { ok: false, reason: `Terrain ${tile.terrain} not allowed for ${districtType}` };
  }

  // ownership: либо tile.ownerPlayerId совпадает, либо owner не задан (нейтральная клетка для MVP).
  if (tile.ownerPlayerId && tile.ownerPlayerId !== order.playerId) {
    return { ok: false, reason: 'Tile belongs to another player' };
  }

  // radius check (по city.tileId и tile coordinates x,y).
  if (!isTileInCityRadius(city, tile, db, 3)) {
    return { ok: false, reason: 'Tile is out of city working radius' };
  }

  if (tile.cityId || tile.districtId || tile.buildingId || tile.improvementId || tile.wonderId) {
    return { ok: false, reason: 'Tile is already occupied by another object' };
  }

  const hasDistrictOnTile = db.districts.some((d) => d.tileId === tile.id);
  if (hasDistrictOnTile) return { ok: false, reason: 'Tile already has district' };

  // Ограничение 1 districtType на город (MVP правило).
  const sameTypeInCity = db.districts.some((d) => d.cityId === city.id && d.districtType === districtType);
  if (sameTypeInCity) {
    return { ok: false, reason: `${districtType} already exists in city ${city.id}` };
  }

  // Конфликт с уже принятыми приказами на этот же tile в текущем резолве.
  const queuedConflict = db.orders.some((o) => {
    if (o.id === order.id || o.type !== 'Order' || o.action !== 'PLACE_DISTRICT') return false;
    const p = getOrderPayload(o);
    return p.tileId === payload.tileId;
  });
  if (queuedConflict) return { ok: false, reason: 'Another district order targets this tile' };

  return { ok: true };
}

function isTileInCityRadius(city, targetTile, db, radius) {
  if (radius == null) radius = 3;
  const cityTile = getById('tiles', city.tileId);

  // Если нет координат, fallback на простую проверку cityId/ownerPlayerId.
  if (!cityTile || cityTile.x == null || cityTile.y == null || targetTile.x == null || targetTile.y == null) {
    if (targetTile.cityId && targetTile.cityId === city.id) return true;
    if (targetTile.ownerPlayerId && targetTile.ownerPlayerId === city.playerId) return true;
    return false;
  }

  const dx = Math.abs(Number(cityTile.x) - Number(targetTile.x));
  const dy = Math.abs(Number(cityTile.y) - Number(targetTile.y));
  return Math.max(dx, dy) <= radius;
}

function enqueueOrders(db) {
  const rawOrders = parseOrders(db);
  const accepted = [];

  for (let i = 0; i < rawOrders.length; i++) {
    const order = rawOrders[i];

    if (!validateOrderSchema(order)) {
      order.status = 'REJECTED';
      order.serverValidation = { ok: false, reason: 'Invalid schema' };
      addReport(db, order.playerId || 'UNKNOWN', `Order ${order.id || 'NO_ID'} rejected: invalid schema`);
      continue;
    }

    const validation = validateOrderGameRules(order, db);
    if (!validation.ok) {
      order.status = 'REJECTED';
      order.serverValidation = validation;
      addReport(db, order.playerId, `Order ${order.id} rejected: ${validation.reason}`);
      continue;
    }

    order.status = 'ACCEPTED';
    order.serverValidation = { ok: true, reason: 'Accepted' };
    accepted.push(order);
  }

  return accepted;
}

/** -------------------- PART 4. RESOLVE TURN -------------------- */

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

  addPublicReport(db, `Turn resolved. Accepted orders: ${acceptedOrders.length}`);

  // Очищаем очередь приказов после полного резолва.
  db.orders = [];

  // Подготавливаем move pool на следующий planning-turn (предсказуемо для клиента).
  refreshUnitMovementPoolForNextTurn(db);

  incrementTurn(db);
  buildIndexes(db);
  saveDB(db);
}

function splitOrdersByPhase(orders) {
  const out = { CITY: [], UNIT: [], COMBAT: [], ECONOMY: [] };
  for (let i = 0; i < orders.length; i++) {
    out[orders[i].phase].push(orders[i]);
  }
  return out;
}

function incrementTurn(db) {
  let turnMeta = (db.meta || []).find((m) => m.id === 'META_TURN');
  if (!turnMeta) {
    turnMeta = { id: 'META_TURN', type: 'Meta', turn: 1, updatedAt: new Date().toISOString() };
    db.meta.push(turnMeta);
  } else {
    turnMeta.turn = Number(turnMeta.turn || 0) + 1;
    turnMeta.updatedAt = new Date().toISOString();
  }
}

/** -------------------- PART 5. GAME LOGIC -------------------- */

function applyCityPhase(db, cityOrders) {
  for (let i = 0; i < cityOrders.length; i++) {
    const order = cityOrders[i];
    if (order.action === 'PLACE_DISTRICT') executePlaceDistrict(order, db);
    if (order.action === 'SET_CITY_PRODUCTION') executeSetCityProduction(order, db);
  }

  // Естественный рост/производство городов.
  db.cities.forEach((city) => {
    const foodYield = Number(city.foodYield || 2);
    city.foodStorage = Number(city.foodStorage || 0) + foodYield;

    const foodRequired = Number(city.foodToGrow || Math.max(10, Number(city.population || 1) * 8));
    if (city.foodStorage >= foodRequired) {
      city.foodStorage -= foodRequired;
      city.population = Number(city.population || 1) + 1;
      addReport(db, city.playerId, `City ${city.id} grew to population ${city.population}`);
    }

    const prodYield = Number(city.productionYield || 2);
    city.productionQueue = city.productionQueue || [];
    if (city.productionQueue.length > 0) {
      city.productionQueue[0].progress = Number(city.productionQueue[0].progress || 0) + prodYield;
      const targetCost = Number(city.productionQueue[0].cost || 40);
      if (city.productionQueue[0].progress >= targetCost) {
        const completed = city.productionQueue.shift();
        addReport(db, city.playerId, `City ${city.id} completed ${completed.type}`);
      }
    }

    updateEntity('cities', city);
  });
}

function executeSetCityProduction(order, db) {
  const payload = getOrderPayload(order);
  const city = getById('cities', payload.cityId);
  if (!city) return;

  city.productionQueue = city.productionQueue || [];
  city.productionQueue[0] = {
    type: payload.productionType,
    cost: Number(payload.cost || 40),
    progress: Number(payload.progress || 0),
  };

  updateEntity('cities', city);
  addReport(db, order.playerId, `City ${city.id} set production: ${payload.productionType}`);
}

function applyUnitPhase(db, unitOrders) {
  // ВАЖНО: без скрытого reset moves в начале фазы.
  // movesLeft должен быть уже известен клиенту из worldBase.
  for (let i = 0; i < unitOrders.length; i++) {
    if (unitOrders[i].action === 'MOVE_UNIT') {
      executeMoveUnit(unitOrders[i], db);
    }
  }
}

function refreshUnitMovementPoolForNextTurn(db) {
  db.units.forEach((unit) => {
    unit.movesLeft = Number(unit.maxMoves || 2);
    updateEntity('units', unit);
  });
}

function applyCombatPhase(db, combatOrders) {
  combatOrders.forEach((order) => addReport(db, order.playerId, `Combat order accepted: ${order.id}`));
}

function applyEconomyPhase(db, economyOrders) {
  economyOrders.forEach((order) => addReport(db, order.playerId, `Economy order processed: ${order.id}`));

  db.players.forEach((player) => {
    player.gold = Number(player.gold || 0) + Number(player.goldPerTurn || 5);
    updateEntity('players', player);
  });
}

function executeMoveUnit(order, db) {
  const payload = getOrderPayload(order);
  const unit = getById('units', payload.unitId);
  const targetTile = getById('tiles', payload.toTileId);
  if (!unit || !targetTile) return;

  if ((unit.movesLeft || 0) < 1) {
    addReport(db, order.playerId, `Move failed for ${unit.id}: no movement points`);
    return;
  }

  const occupied = db.units.some((u) => u.id !== unit.id && u.tileId === targetTile.id);
  if (occupied) {
    addReport(db, order.playerId, `Move failed for ${unit.id}: destination occupied`);
    return;
  }

  unit.tileId = targetTile.id;
  unit.movesLeft = Number(unit.movesLeft || 0) - 1;
  updateEntity('units', unit);

  addReport(db, order.playerId, `Unit ${unit.id} moved to ${targetTile.id}`);
}

function executePlaceDistrict(order, db) {
  const payload = getOrderPayload(order);

  const city = getById('cities', payload.cityId);
  const tile = getById('tiles', payload.tileId);
  if (!city || !tile) return;

  const validation = validateDistrictPlacement(order, db);
  if (!validation.ok) {
    addReport(db, order.playerId, `District placement failed: ${validation.reason}`);
    return;
  }

  const districtType = payload.districtType || 'CAMPUS';
  const district = {
    id: `DISTRICT_${city.id}_${districtType}_${tile.id}`,
    type: 'District',
    cityId: city.id,
    tileId: tile.id,
    districtType: districtType,
    playerId: city.playerId,
    createdAtTurn: currentTurn(db),
  };

  updateEntity('districts', district);

  // Синхронизируем tile occupancy.
  tile.districtId = district.id;
  tile.cityId = tile.cityId || city.id;
  tile.ownerPlayerId = tile.ownerPlayerId || city.playerId;
  updateEntity('tiles', tile);

  addReport(db, order.playerId, `District ${districtType} placed on ${tile.id}`);
}

/** -------------------- PART 6. REPORTS -------------------- */

function addReport(db, playerId, message) {
  const report = {
    id: `REPORT_${new Date().getTime()}_${Math.floor(Math.random() * 100000)}`,
    type: 'Report',
    playerId: playerId,
    visibility: 'PRIVATE',
    message: message,
    createdAt: new Date().toISOString(),
    turn: currentTurn(db),
  };
  db.reports.push(report);
}

function addPublicReport(db, message) {
  const report = {
    id: `REPORT_PUBLIC_${new Date().getTime()}_${Math.floor(Math.random() * 100000)}`,
    type: 'Report',
    playerId: 'ALL',
    visibility: 'PUBLIC',
    message: message,
    createdAt: new Date().toISOString(),
    turn: currentTurn(db),
  };
  db.reports.push(report);
}

/** -------------------- PART 7. CLIENT LOGIC -------------------- */

/**
 * Нормализуем клиентский state к одной модели:
 * input: { worldBase, ordersDraft }
 * output: db-like объект (meta/rules/players/...)
 */
function normalizeClientState(stateEnvelope) {
  if (!stateEnvelope || !stateEnvelope.worldBase) {
    throw new Error('Client state must contain worldBase.');
  }

  const worldBase = deepClone(stateEnvelope.worldBase);
  worldBase.ordersDraft = deepClone(stateEnvelope.ordersDraft || []);
  return worldBase;
}

function validateOrderLocally(order, stateEnvelope) {
  const normalized = normalizeClientState(stateEnvelope);
  const projected = rebuildProjectedState(normalized, normalized.ordersDraft || []);

  if (!validateOrderSchema(order)) {
    return { ok: false, reason: 'Invalid schema' };
  }

  // Для локальной проверки используем тот же набор game-rules на projected state.
  setCurrentDB(projected);
  buildIndexes(projected);

  const validation = validateOrderGameRules(order, projected);
  order.clientValidation = validation;
  order.status = validation.ok ? 'DRAFT_VALID' : 'DRAFT_INVALID';

  return validation;
}

function applyOrderPreview(order, dbLikeState) {
  const next = deepClone(dbLikeState);

  if (!validateOrderSchema(order)) return next;

  setCurrentDB(next);
  buildIndexes(next);

  const validation = validateOrderGameRules(order, next);
  if (!validation.ok) return next;

  const payload = getOrderPayload(order);

  if (order.action === 'MOVE_UNIT') {
    const unit = next.units.find((u) => u.id === payload.unitId);
    if (unit) {
      unit.tileId = payload.toTileId;
      unit.movesLeft = Math.max(0, Number(unit.movesLeft || 0) - 1);
    }
  }

  if (order.action === 'SET_CITY_PRODUCTION') {
    const city = next.cities.find((c) => c.id === payload.cityId);
    if (city) {
      city.productionQueue = city.productionQueue || [];
      city.productionQueue[0] = {
        type: payload.productionType,
        cost: Number(payload.cost || 40),
        progress: Number(payload.progress || 0),
      };
    }
  }

  if (order.action === 'PLACE_DISTRICT') {
    const districtType = payload.districtType || 'CAMPUS';
    const previewDistrict = {
      id: `PREVIEW_DISTRICT_${payload.cityId}_${districtType}_${payload.tileId}`,
      type: 'District',
      cityId: payload.cityId,
      tileId: payload.tileId,
      districtType: districtType,
      playerId: order.playerId,
      isPreview: true,
    };

    next.districts.push(previewDistrict);

    const tile = next.tiles.find((t) => t.id === payload.tileId);
    if (tile) {
      tile.districtId = previewDistrict.id;
      tile.ownerPlayerId = tile.ownerPlayerId || order.playerId;
    }
  }

  return next;
}

function rebuildProjectedState(worldBase, ordersDraft) {
  let projected = deepClone(worldBase);
  const orders = ordersDraft || [];

  for (let i = 0; i < orders.length; i++) {
    projected = applyOrderPreview(orders[i], projected);
  }

  return projected;
}

/** -------------------- TEST/BOOTSTRAP HELPERS -------------------- */

/**
 * Полная очистка NR_DB (все ячейки в named range).
 */
function clearDB() {
  const range = getOrCreateDBRange();

  const rows = range.getNumRows();
  const cols = range.getNumColumns();
  const empty = Array.from({ length: rows }, () => Array(cols).fill(''));
  range.setValues(empty);
}

/**
 * Инициализация пустой игры с базовыми meta/rules.
 */
function initGame() {
  const db = {
    meta: [
      {
        id: 'META_TURN',
        type: 'Meta',
        turn: 1,
        updatedAt: new Date().toISOString(),
      },
      {
        id: 'META_GAME',
        type: 'Meta',
        gameState: 'RUNNING',
        createdAt: new Date().toISOString(),
      },
    ],
    rules: [
      {
        id: 'RULES_CORE',
        type: 'Rule',
        cityGrowthBaseFood: 10,
        cityProductionBaseCost: 40,
        districtPlacementRadius: 3,
        unitDefaultMaxMoves: 2,
      },
    ],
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

  setCurrentDB(db);
  buildIndexes(db);
  writeDB(db);
}

/**
 * Наполняет БД минимальным сценарным состоянием для ручного теста.
 */
function seedTestScenario() {
  const nowIso = new Date().toISOString();

  const db = {
    meta: [
      { id: 'META_TURN', type: 'Meta', turn: 1, updatedAt: nowIso },
      { id: 'META_GAME', type: 'Meta', gameState: 'RUNNING', createdAt: nowIso },
    ],
    rules: [
      {
        id: 'RULES_CORE',
        type: 'Rule',
        cityGrowthBaseFood: 10,
        cityProductionBaseCost: 40,
        districtPlacementRadius: 3,
        unitDefaultMaxMoves: 2,
      },
    ],
    players: [
      { id: 'P1', type: 'Player', name: 'Rome', gold: 50, goldPerTurn: 5 },
      { id: 'P2', type: 'Player', name: 'Egypt', gold: 50, goldPerTurn: 5 },
    ],
    cities: [
      {
        id: 'CITY_ROME',
        type: 'City',
        playerId: 'P1',
        tileId: 'T_0_0',
        population: 2,
        foodStorage: 4,
        foodYield: 3,
        productionYield: 3,
        productionQueue: [],
      },
      {
        id: 'CITY_MEMPHIS',
        type: 'City',
        playerId: 'P2',
        tileId: 'T_4_4',
        population: 2,
        foodStorage: 4,
        foodYield: 3,
        productionYield: 3,
        productionQueue: [],
      },
    ],
    units: [
      {
        id: 'UNIT_P1_WARRIOR_1',
        type: 'Unit',
        playerId: 'P1',
        tileId: 'T_0_1',
        maxMoves: 2,
        movesLeft: 2,
        canEmbark: false,
      },
      {
        id: 'UNIT_P2_WARRIOR_1',
        type: 'Unit',
        playerId: 'P2',
        tileId: 'T_4_3',
        maxMoves: 2,
        movesLeft: 2,
        canEmbark: false,
      },
    ],
    tiles: buildGridTilesForTest(),
    districts: [],
    buildings: [],
    orders: [],
    reports: [
      {
        id: 'REPORT_INIT_1',
        type: 'Report',
        playerId: 'ALL',
        visibility: 'PUBLIC',
        message: 'Test scenario seeded.',
        createdAt: nowIso,
        turn: 1,
      },
    ],
    indexes: [],
  };

  // Проставляем связь cityId/owner на стартовых city tiles.
  const t00 = db.tiles.find((t) => t.id === 'T_0_0');
  if (t00) {
    t00.cityId = 'CITY_ROME';
    t00.ownerPlayerId = 'P1';
  }
  const t44 = db.tiles.find((t) => t.id === 'T_4_4');
  if (t44) {
    t44.cityId = 'CITY_MEMPHIS';
    t44.ownerPlayerId = 'P2';
  }

  // Ближайшие tiles игрокам для district placement тестов.
  const t10 = db.tiles.find((t) => t.id === 'T_1_0');
  if (t10) t10.ownerPlayerId = 'P1';

  const t34 = db.tiles.find((t) => t.id === 'T_3_4');
  if (t34) t34.ownerPlayerId = 'P2';

  setCurrentDB(db);
  buildIndexes(db);
  writeDB(db);
}

function buildGridTilesForTest() {
  const tiles = [];
  for (let x = 0; x < 5; x++) {
    for (let y = 0; y < 5; y++) {
      tiles.push({
        id: `T_${x}_${y}`,
        type: 'Tile',
        x: x,
        y: y,
        terrain: 'PLAINS',
        isWater: false,
      });
    }
  }
  return tiles;
}

/**
 * Добавляет тестовые приказы в очередь ORDERS.
 * Использует новую схему приказа с payload.
 */
function addTestOrders() {
  const db = loadDB();
  setCurrentDB(db);
  buildIndexes(db);

  const turn = currentTurn(db);
  const ts = new Date().getTime();

  const ordersToAdd = [
    {
      id: `ORD_${turn}_P1_CITY_DISTRICT_${ts}`,
      type: 'Order',
      playerId: 'P1',
      phase: 'CITY',
      action: 'PLACE_DISTRICT',
      payload: {
        cityId: 'CITY_ROME',
        tileId: 'T_1_0',
        districtType: 'CAMPUS',
      },
      status: 'DRAFT',
      createdAt: new Date().toISOString(),
    },
    {
      id: `ORD_${turn}_P1_UNIT_MOVE_${ts}`,
      type: 'Order',
      playerId: 'P1',
      phase: 'UNIT',
      action: 'MOVE_UNIT',
      payload: {
        unitId: 'UNIT_P1_WARRIOR_1',
        toTileId: 'T_1_1',
      },
      status: 'DRAFT',
      createdAt: new Date().toISOString(),
    },
    {
      id: `ORD_${turn}_P2_CITY_PROD_${ts}`,
      type: 'Order',
      playerId: 'P2',
      phase: 'CITY',
      action: 'SET_CITY_PRODUCTION',
      payload: {
        cityId: 'CITY_MEMPHIS',
        productionType: 'MONUMENT',
        cost: 40,
        progress: 0,
      },
      status: 'DRAFT',
      createdAt: new Date().toISOString(),
    },
  ];

  for (let i = 0; i < ordersToAdd.length; i++) {
    if (validateOrderSchema(ordersToAdd[i])) {
      db.orders.push(ordersToAdd[i]);
    }
  }

  buildIndexes(db);
  writeDB(db);
}
