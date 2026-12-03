const SHEET_ID = '1XgL6X-wMNnhXyoOVBPcQhFVQBScbxulk9wNlRlZHqX0';
const LIBRARY_SHEET_ID = '1YeDC4uoZI2z8OT3XFzvSHBHiyIDEelPizeSJrc5sbEs';
const LIBRARY_TAB_NAME = 'Students';
const USERS_SHEET_NAME = 'Users';
const ROOM_CACHE_TTL = 21600; // 6 hours
const CONFIG_CACHE_TTL = 30;  // 30 seconds

const ALLOWED_API_ACTIONS = {
  getGameConfig: true,
  createRoom: true,
  joinRoom: true,
  addBot: true,
  startGame: true,
  getGameState: true,
  updateGameState: true,
  useActiveSkill: true,
  sendSticker: true,
  loginUser: true,
  getUserProfile: true,
  updateUserAvatar: true,
  recordUserMatchResult: true,
  purchaseCosmeticItem: true,
  equipUserCustomization: true,
  syncUserProgress: true,
  syncAllUpdatesToSheet: true
};

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj !== undefined ? obj : { status: 'success' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  if (e && e.parameter && e.parameter.action) {
    return handleApiCall(e.parameter.action, e.parameter.args ? JSON.parse(e.parameter.args) : []);
  }
  return jsonResponse({ ok: true, app: 'War of Wannakhadi API', status: 'running' });
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    return handleApiCall(payload.action, payload.args || []);
  } catch (err) {
    return jsonResponse({ error: err.message || String(err) });
  }
}

function handleApiCall(action, args) {
  try {
    if (!ALLOWED_API_ACTIONS[action]) {
      return jsonResponse({ error: 'ไม่พบฟังก์ชันที่อนุญาต: ' + action });
    }
    const fn = globalThis[action];
    if (typeof fn !== 'function') {
      return jsonResponse({ error: 'ไม่พบฟังก์ชัน: ' + action });
    }
    const result = fn.apply(null, Array.isArray(args) ? args : []);
    return jsonResponse(result);
  } catch (err) {
    return jsonResponse({ error: err.message || String(err) });
  }
}

function getSS() {
  try {
    return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SHEET_ID);
  } catch (e) {
    return null;
  }
}

function getOrCreateRoomsSheet(ss) {
  let sheet = ss.getSheetByName('Rooms');
  if (!sheet) {
    sheet = ss.insertSheet('Rooms');
    sheet.appendRow(['RoomCode', 'Status', 'Data', 'LastUpdated']);
  }
  return sheet;
}

function roomCacheKey(roomCode) {
  return 'wow_room_' + String(roomCode).trim();
}

function writeRoomCache(roomCode, status, gameData) {
  try {
    CacheService.getScriptCache().put(
      roomCacheKey(roomCode),
      JSON.stringify({ status: status, data: gameData }),
      ROOM_CACHE_TTL
    );
  } catch (e) {}
}

function pushGameLog(gameData, msgHtml) {
  if (!Array.isArray(gameData.logs)) gameData.logs = [];
  gameData.logs.unshift('<div class="log-entry">' + msgHtml + '</div>');
  if (gameData.logs.length > 3) gameData.logs.length = 3;
}

function findRoomRow(sheet, roomCode) {
  const code = String(roomCode).trim();
  const data = sheet.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][0]).trim() === code) {
      return { rowIndex: i + 1, status: data[i][1], rawData: data[i][2] };
    }
  }
  return null;
}

function saveRoomState(sheet, rowIndex, roomCode, status, gameData) {
  gameData.v = (Number(gameData.v) || 0) + 1;
  gameData.status = status;
  const serialized = JSON.stringify(gameData);
  writeRoomCache(roomCode, status, gameData);
  sheet.getRange(rowIndex, 2, 1, 3).setValues([[status, serialized, new Date()]]);
  return gameData;
}

function getGameConfig(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    try {
      const cached = cache.get('wow_game_config');
      if (cached) return JSON.parse(cached);
    } catch (e) {}
  }

  let config = { board: {}, items: {}, characters: [], events: {}, questions: [], error: '' };
  const ss = getSS();
  if (!ss) {
    config.error = '🚨 ไม่สามารถเชื่อมต่อกับ Google Sheets ได้';
    return config;
  }

  try {
    const sheetB = ss.getSheetByName('BoardConfig');
    if (sheetB) {
      const dataB = sheetB.getDataRange().getValues();
      for (let i = 1; i < dataB.length; i++) {
        const cellNum = parseInt(dataB[i][0], 10);
        if (cellNum > 0) {
          config.board[cellNum] = {
            msg: dataB[i][1] ? dataB[i][1].toString() : '',
            power: parseInt(dataB[i][2], 10) || 0,
            move: parseInt(dataB[i][3], 10) || 0,
            skip: parseInt(dataB[i][4], 10) || 0,
            item: dataB[i][5] ? dataB[i][5].toString().trim() : '',
            warpTo: parseInt(dataB[i][6], 10) || 0,
            damage: parseInt(dataB[i][7], 10) || 0,
            isShop: Boolean(dataB[i][8]),
            isEvent: Boolean(dataB[i][9]),
            bossPower: parseInt(dataB[i][10], 10) || 0,
            bossName: dataB[i][11] ? dataB[i][11].toString() : 'มอนสเตอร์ปริศนา',
            bossImg: dataB[i][12] ? dataB[i][12].toString() : 'https://cdn-icons-png.flaticon.com/512/3204/3204642.png',
            isChest: Boolean(dataB[i][14])
          };
        }
      }
    }

    const sheetI = ss.getSheetByName('Items');
    if (sheetI) {
      const dataI = sheetI.getDataRange().getValues();
      for (let i = 1; i < dataI.length; i++) {
        const id = dataI[i][0] ? dataI[i][0].toString().trim() : '';
        if (id) {
          config.items[id] = {
            name: dataI[i][1] ? dataI[i][1].toString().trim() : 'ไอเท็ม',
            type: dataI[i][2] ? dataI[i][2].toString().trim() : 'power',
            val: parseInt(dataI[i][3], 10) || 0,
            icon: dataI[i][4] ? dataI[i][4].toString().trim() : '📦',
            price: parseInt(dataI[i][5], 10) || 200
          };
        }
      }
    }

    const sheetC = ss.getSheetByName('Characters') || ss.getSheetByName('Charaters') || ss.getSheetByName('ตัวละคร');
    if (sheetC) {
      const dataC = sheetC.getDataRange().getValues();
      for (let i = 1; i < dataC.length; i++) {
        if (dataC[i][0] && dataC[i][1]) {
          const rawActive = dataC[i][5] ? dataC[i][5].toString() : '';
          const splitActive = rawActive.split('//');

          const skillName = (splitActive[0] && splitActive[0].trim()) || (dataC[i][6] ? dataC[i][6].toString().trim() : '');
          let effectType = (splitActive[1] && splitActive[1].trim()) || (dataC[i][7] ? dataC[i][7].toString().trim() : '');
          if (!effectType && skillName === 'ควบม้าสีหมอก') {
            effectType = 'move_boost';
          }

          config.characters.push({
            name: dataC[i][0].toString().trim(),
            img: dataC[i][1].toString().trim(),
            skillType: dataC[i][2] ? dataC[i][2].toString().trim() : '',
            skillVal: parseInt(dataC[i][3], 10) || 0,
            basePower: dataC[i][4] !== '' && dataC[i][4] !== undefined ? parseInt(dataC[i][4], 10) : 200,
            skill_name: skillName,
            effect_type: effectType,
            activeSkillVal: parseInt(splitActive[2], 10) || parseInt(dataC[i][8], 10) || 0,
            activeCost: parseInt(splitActive[3], 10) || parseInt(dataC[i][9], 10) || 0,
            activeCooldown: parseInt(splitActive[4], 10) || parseInt(dataC[i][10], 10) || 0,
            bio: dataC[i][11] ? dataC[i][11].toString().trim() : ''
          });
        }
      }
    } else {
      config.error = "🚨 หาแผ่นงานชื่อ 'Characters' ไม่เจอครับ";
    }

    const sheetE = ss.getSheetByName('Events');
    if (sheetE) {
      const dataE = sheetE.getDataRange().getValues();
      for (let i = 1; i < dataE.length; i++) {
        const id = dataE[i][0] ? dataE[i][0].toString().trim() : '';
        if (id) {
          config.events[id] = {
            name: dataE[i][1] ? dataE[i][1].toString().trim() : 'เหตุการณ์',
            type: dataE[i][2] ? dataE[i][2].toString().trim() : 'power_all',
            val: parseInt(dataE[i][3], 10) || 0
          };
        }
      }
    }

    const sheetQ = ss.getSheetByName('คำถาม');
    if (sheetQ) {
      const qData = sheetQ.getDataRange().getValues();
      for (let i = 1; i < qData.length; i++) {
        const row = qData[i];
        if (row[0]) {
          config.questions.push({
            q: row[0].toString(),
            choices: [
              row[1] !== undefined ? row[1].toString() : '',
              row[2] !== undefined ? row[2].toString() : '',
              row[3] !== undefined ? row[3].toString() : '',
              row[4] !== undefined ? row[4].toString() : ''
            ],
            ans: parseInt(row[5], 10) || 0,
            reward: parseInt(row[6], 10) || 500
          });
        }
      }
    }
  } catch (e) {
    config.error = '🚨 เกิดข้อผิดพลาดฝั่งเซิร์ฟเวอร์: ' + e.message;
  }

  if (config.characters.length === 0 && config.error === '') {
    config.characters = [{
      name: 'นักรบสำรอง',
      img: 'https://cdn-icons-png.flaticon.com/512/616/616430.png',
      skillType: '',
      skillVal: 0,
      basePower: 200,
      skill_name: '',
      effect_type: '',
      activeSkillVal: 0,
      activeCost: 0,
      activeCooldown: 0
    }];
  }

  if (config.error === '') {
    try {
      cache.put('wow_game_config', JSON.stringify(config), CONFIG_CACHE_TTL);
    } catch (e) {}
  }
  return config;
}

function buildPlayerObject(id, playerName, characterObj, isBot) {
  const basePower = characterObj.basePower !== undefined ? Number(characterObj.basePower) : 200;
  let initPower = basePower;
  let initLives = 3;

  if (characterObj.skillType === 'start_power' || characterObj.skillType === 'rich_start') {
    initPower += (characterObj.skillVal || 1000);
  }
  if (characterObj.skillType === 'extra_life') {
    initLives += (characterObj.skillVal || 1);
  }

  return {
    id: id,
    name: playerName,
    isBot: Boolean(isBot),
    pos: 1,
    power: initPower,
    basePower: basePower,
    itemsUsed: 0,
    bossKills: 0,
    pvpKills: 0,
    deaths: 0,
    tempBuff: 0,
    lives: initLives,
    maxLives: initLives,
    icon: characterObj.img,
    skinFilter: characterObj.skinFilter || '',
    skipTurns: 0,
    items: [],
    shield: false,
    evade: false,
    buffsInitialized: false,
    skillType: characterObj.skillType || '',
    skillVal: characterObj.skillVal || 0,
    skill_name: characterObj.skill_name || '',
    effect_type: characterObj.effect_type || '',
    activeSkillVal: characterObj.activeSkillVal || 0,
    activeCost: characterObj.activeCost || 0,
    activeCooldown: characterObj.activeCooldown || 0,
    currentCooldown: 0,
    status: []
  };
  if (characterObj && characterObj.profileFrame) player.profileFrame = String(characterObj.profileFrame);
  if (characterObj && characterObj.diceSkin) player.diceSkin = String(characterObj.diceSkin);
  if (characterObj && characterObj.activeTitle) player.activeTitle = String(characterObj.activeTitle);
  return player;
}

function cleanupExpiredRooms(sheet) {
  const data = sheet.getDataRange().getValues();
  if (data.length <= 20) return;
  const cutoff = Date.now() - 24 * 60 * 60 * 1000;
  for (let i = data.length - 1; i >= 1; i--) {
    const updated = data[i][3] instanceof Date ? data[i][3].getTime() : 0;
    if (updated > 0 && updated < cutoff) {
      sheet.deleteRow(i + 1);
    }
  }
}

function createRoom(playerName, characterObj) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return { success: false, msg: 'เซิร์ฟเวอร์กำลังยุ่ง กรุณาลองใหม่' };
  try {
    const ss = getSS();
    if (!ss) return { success: false, msg: 'เชื่อมต่อ Sheet ไม่ได้' };
    const sheet = getOrCreateRoomsSheet(ss);
    cleanupExpiredRooms(sheet);

    const existing = sheet.getDataRange().getValues().slice(1).map(r => String(r[0]).trim());
    let roomCode = '';
    for (let tries = 0; tries < 20; tries++) {
      const candidate = Math.floor(1000 + Math.random() * 9000).toString();
      if (existing.indexOf(candidate) === -1) {
        roomCode = candidate;
        break;
      }
    }
    if (!roomCode) roomCode = Math.floor(1000 + Math.random() * 9000).toString();

    const initialData = {
      v: 1,
      round: 1,
      matchId: 'm_' + Date.now() + '_' + Math.floor(Math.random() * 10000),
      players: [buildPlayerObject(0, playerName, characterObj, false)],
      turn: 0,
      status: 'Waiting',
      bossLevels: {},
      bossNerfs: {},
      logs: []
    };
    pushGameLog(initialData, '🚩 <b>' + playerName + '</b> สร้างห้องและรอผู้เล่น...');

    sheet.appendRow([roomCode, 'Waiting', JSON.stringify(initialData), new Date()]);
    writeRoomCache(roomCode, 'Waiting', initialData);
    return { success: true, roomCode: roomCode, myId: 0 };
  } finally {
    lock.releaseLock();
  }
}

function joinRoom(roomCode, playerName, characterObj) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return { success: false, msg: 'เซิร์ฟเวอร์กำลังยุ่ง กรุณาลองใหม่' };
  try {
    const ss = getSS();
    if (!ss) return { success: false, msg: 'เชื่อมต่อ Sheet ไม่ได้' };
    const sheet = getOrCreateRoomsSheet(ss);
    const found = findRoomRow(sheet, roomCode);

    if (!found || found.status !== 'Waiting') {
      return { success: false, msg: 'ไม่พบรหัสห้องนี้ หรือเกมเริ่มไปแล้ว' };
    }

    const gameData = JSON.parse(found.rawData);
    if (gameData.players.length >= 4) return { success: false, msg: 'ห้องนี้เต็มแล้ว (สูงสุด 4 คน)' };
    if (gameData.players.map(p => p.icon).indexOf(characterObj.img) !== -1) {
      return { success: false, msg: 'ตัวละครนี้มีคนเลือกไปแล้ว' };
    }

    const newId = gameData.players.length;
    gameData.players.push(buildPlayerObject(newId, playerName, characterObj, false));
    pushGameLog(gameData, '✨ <b>' + playerName + '</b> เข้าร่วมวงผจญภัย!');

    saveRoomState(sheet, found.rowIndex, roomCode, 'Waiting', gameData);
    return { success: true, roomCode: String(roomCode).trim(), myId: newId };
  } finally {
    lock.releaseLock();
  }
}

function addBot(roomCode) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { success: false, msg: 'เซิร์ฟเวอร์กำลังยุ่ง กรุณาลองใหม่' };
  try {
    const ss = getSS();
    if (!ss) return { success: false, msg: 'เชื่อมต่อ Sheet ไม่ได้' };
    const sheet = getOrCreateRoomsSheet(ss);
    const found = findRoomRow(sheet, roomCode);

    if (!found || found.status !== 'Waiting') {
      return { success: false, msg: 'ไม่พบรหัสห้องนี้ หรือเกมเริ่มไปแล้ว' };
    }

    const gameData = JSON.parse(found.rawData);
    if (gameData.players.length >= 4) return { success: false, msg: 'ห้องนี้เต็มแล้ว (สูงสุด 4 คน)' };

    const cfg = getGameConfig(false);
    const usedImgs = gameData.players.map(p => p.icon);
    const availableChars = (cfg.characters || []).filter(c => usedImgs.indexOf(c.img) === -1);
    if (availableChars.length === 0) return { success: false, msg: 'ไม่มีตัวละครเหลือสำหรับบอท' };

    const botChar = availableChars[Math.floor(Math.random() * availableChars.length)];
    const botSkins = ['', 'skin:h352,s1.12,l2', 'skin:h208,s1.10,l2', 'skin:h146,s1.05,l1', 'skin:h43,s1.16,l5', 'skin:h334,s1.02,l6', 'skin:h278,s1.10,l2'];
    botChar.skinFilter = botSkins[Math.floor(Math.random() * botSkins.length)];

    const newId = gameData.players.length;
    const botName = '🤖 ' + botChar.name;
    gameData.players.push(buildPlayerObject(newId, botName, botChar, true));
    pushGameLog(gameData, '🤖 เพิ่มบอท <b>' + botChar.name + '</b> เข้าร่วมปาร์ตี้!');

    const saved = saveRoomState(sheet, found.rowIndex, roomCode, 'Waiting', gameData);
    return { success: true, data: saved };
  } finally {
    lock.releaseLock();
  }
}

function startGame(roomCode) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return false;
  try {
    const ss = getSS();
    if (!ss) return false;
    const sheet = ss.getSheetByName('Rooms');
    if (!sheet) return false;
    const found = findRoomRow(sheet, roomCode);
    if (!found) return false;

    const gameData = JSON.parse(found.rawData);
    const cfg = getGameConfig(false);
    const itemKeys = Object.keys((cfg && cfg.items) || {});
    (gameData.players || []).forEach(p => {
      if (!p.buffsInitialized) {
        p.buffsInitialized = true;
        if (p.skillType === 'start_shield') p.shield = true;
        if (p.skillType === 'start_item' && itemKeys.length > 0) {
          const randKey = itemKeys[Math.floor(Math.random() * itemKeys.length)];
          if (randKey) p.items.push(randKey);
        }
      }
    });
    pushGameLog(gameData, '🚀 เกมเริ่มแล้ว! ขอให้โชคดี');
    saveRoomState(sheet, found.rowIndex, roomCode, 'Playing', gameData);
    return true;
  } finally {
    lock.releaseLock();
  }
}

function getGameState(roomCode, clientVersion) {
  const code = String(roomCode).trim();
  const cache = CacheService.getScriptCache();
  try {
    const cachedStr = cache.get(roomCacheKey(code));
    if (cachedStr) {
      const cached = JSON.parse(cachedStr);
      if (clientVersion !== undefined && clientVersion !== null && Number(clientVersion) === Number(cached.data.v || 0)) {
        return { unchanged: true, v: cached.data.v || 0, status: cached.status };
      }
      return cached;
    }
  } catch (e) {}

  const ss = getSS();
  if (!ss) return null;
  const sheet = ss.getSheetByName('Rooms');
  if (!sheet) return null;
  const found = findRoomRow(sheet, code);
  if (!found) return null;

  const gameData = JSON.parse(found.rawData);
  gameData.status = found.status;
  if (!gameData.v) gameData.v = 1;
  writeRoomCache(code, found.status, gameData);

  if (clientVersion !== undefined && clientVersion !== null && Number(clientVersion) === Number(gameData.v)) {
    return { unchanged: true, v: gameData.v, status: found.status };
  }
  return { status: found.status, data: gameData };
}

function updateGameState(roomCode, gameDataStr) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return false;
  try {
    const ss = getSS();
    if (!ss) return false;
    const sheet = ss.getSheetByName('Rooms');
    if (!sheet) return false;
    const found = findRoomRow(sheet, roomCode);
    if (!found) return false;

    const existing = JSON.parse(found.rawData || '{}');
    const gd = JSON.parse(gameDataStr);
    if (existing && existing.lastStickerEvent && existing.lastStickerEvent.id) {
      if (!gd.lastStickerEvent || existing.lastStickerEvent.id > gd.lastStickerEvent.id) {
        gd.lastStickerEvent = existing.lastStickerEvent;
      }
    }
    const baseV = Number(existing && existing.v ? existing.v : 0);
    gd.v = Math.max(baseV, Number(gd.v || 0));
    const status = gd.status === 'Finished' ? 'Finished' : (found.status || gd.status || 'Playing');
    const saved = saveRoomState(sheet, found.rowIndex, roomCode, status, gd);
    return { success: true, v: saved.v };
  } finally {
    lock.releaseLock();
  }
}

function useActiveSkill(roomCode, playerId, targetId) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { success: false, msg: 'เซิร์ฟเวอร์กำลังยุ่ง กรุณาลองใหม่' };
  try {
    const ss = getSS();
    if (!ss) return { success: false, msg: 'เชื่อมต่อ Sheet ไม่ได้' };
    const sheet = ss.getSheetByName('Rooms');
    if (!sheet) return { success: false, msg: 'ไม่พบข้อมูลห้อง' };
    const found = findRoomRow(sheet, roomCode);
    if (!found) return { success: false, msg: 'ไม่พบห้องเกม' };

    let gameData = JSON.parse(found.rawData);
    const playerIndex = gameData.players.findIndex(p => p.id === playerId);
    if (playerIndex === -1) return { success: false, msg: 'ไม่พบข้อมูลผู้เล่น' };

    let player = gameData.players[playerIndex];
    if (!player.skill_name) return { success: false, msg: 'ตัวละครนี้ไม่มี Active Skill' };
    if (player.currentCooldown > 0) return { success: false, msg: 'สกิลยังติดคูลดาวน์อีก ' + player.currentCooldown + ' เทิร์น' };
    let effectiveCost = player.activeCost || 0;
    if (player.skillType === 'skill_discount') {
      const pct = player.skillVal > 0 ? player.skillVal : 30;
      effectiveCost = Math.floor(effectiveCost * Math.max(0.2, 1 - pct / 100));
    }
    if (player.power < effectiveCost) {
      return { success: false, msg: 'พลังเวทย์ไม่พอใช้สกิล (ต้องการพลัง ' + effectiveCost + ')' };
    }

    player.power -= effectiveCost;

    let effectType = (player.effect_type || '').toLowerCase();
    if (!effectType && player.skill_name === 'ควบม้าสีหมอก') {
      effectType = 'move_boost';
    }

    let target = (targetId !== null && targetId !== undefined)
      ? gameData.players.find(p => p.id === targetId)
      : null;

    const targetWasAlive = target ? (target.lives > 0) : false;
    player.status = player.status || [];
    if (target) target.status = target.status || [];

    const skillResult = executeActiveSkill(effectType, player, target, gameData);
    player = skillResult.caster;
    gameData = skillResult.gameState;
    gameData.players[playerIndex] = player;

    if (target && skillResult.target) {
      const tIndex = gameData.players.findIndex(p => p.id === target.id);
      if (tIndex !== -1) {
        gameData.players[tIndex] = skillResult.target;
        handleServerPlayerDeath(gameData.players[tIndex], gameData);
        if (targetWasAlive && gameData.players[tIndex].lives <= 0 && target.id !== player.id) {
          gameData.players[playerIndex].pvpKills = (gameData.players[playerIndex].pvpKills || 0) + 1;
        }
      }
    }
    handleServerPlayerDeath(gameData.players[playerIndex], gameData);

    player.currentCooldown = player.activeCooldown || 0;

    const targetLabel = target ? (' ใส่ ' + target.name) : '';
    pushGameLog(gameData, '💥 <b>' + player.name + '</b> ใช้สกิล [' + player.skill_name + ']' + targetLabel + '!');
    gameData.broadcast = {
      id: Date.now(),
      pId: playerId,
      title: '⚡ ' + player.name,
      desc: 'กำลังใช้ ' + player.skill_name + targetLabel,
      img: '✨',
      fxType: effectType
    };

    // Check survivor win condition
    let nextStatus = found.status || gameData.status || 'Playing';
    const alive = gameData.players.filter(p => p.lives > 0);
    if (alive.length === 1 && gameData.players.length > 1) {
      nextStatus = 'Finished';
      gameData.winner = alive[0];
    }

    const saved = saveRoomState(sheet, found.rowIndex, roomCode, nextStatus, gameData);
    return { success: true, msg: 'ใช้สกิลสำเร็จ', data: saved };
  } finally {
    lock.releaseLock();
  }
}

function sendSticker(roomCode, playerId, stickerEmoji, stickerLabel) {
  const lock = LockService.getScriptLock();
  lock.waitLock(8000);
  try {
    const ss = getSS();
    if (!ss) return { success: false, msg: 'ไม่พบฐานข้อมูล' };
    const sheet = ss.getSheetByName('Rooms');
    if (!sheet) return { success: false, msg: 'ไม่พบห้อง' };

    const found = findRoomRow(sheet, roomCode);
    if (!found) return { success: false, msg: 'ไม่พบห้อง ' + roomCode };

    const gameData = JSON.parse(found.rawData);
    if (gameData.status !== 'Playing') return { success: false, msg: 'เกมไม่ได้กำลังเล่นอยู่' };
    const pIdx = gameData.players.findIndex(p => p.id === playerId);
    if (pIdx === -1) return { success: false, msg: 'ไม่พบผู้เล่น' };
    const p = gameData.players[pIdx];

    if (p.lives > 0) {
      if ((p.power || 0) < 10) return { success: false, msg: 'พลังเวทย์ไม่พอ (ต้องใช้ 10✨)' };
      p.power = Math.max(0, (p.power || 0) - 10);
    } else {
      p.power = Math.max(0, (p.power || 0) - Math.min(p.power || 0, 10));
    }

    gameData.lastStickerEvent = {
      id: Date.now() + Math.floor(Math.random() * 100),
      pId: p.id,
      name: p.name,
      emoji: String(stickerEmoji || '✨'),
      label: String(stickerLabel || '')
    };
    const saved = saveRoomState(sheet, found.rowIndex, roomCode, found.status || 'Playing', gameData);
    return { success: true, data: saved };
  } finally {
    lock.releaseLock();
  }
}

function handleServerPlayerDeath(p, gameData) {
  if (!p || p.lives > 0) return;
  p.status = p.status || [];
  const autoRevIdx = p.status.indexOf('auto_revive');
  if (autoRevIdx !== -1) {
    p.status.splice(autoRevIdx, 1);
    p.lives = 1;
    pushGameLog(gameData, '👼 <b>' + p.name + '</b> ฟื้นคืนชีพจากสกิล!');
    return;
  }
  if (p.skillType === 'revive_once' && !p.intrinsicReviveUsed) {
    p.intrinsicReviveUsed = true;
    p.lives = p.maxLives || 3;
    pushGameLog(gameData, '👼 <b>' + p.name + '</b> คืนชีพด้วยสกิลพิเศษ!');
    return;
  }
  if (p.skillType === 'last_stand' && !p.intrinsicLastStandUsed) {
    p.intrinsicLastStandUsed = true;
    p.lives = 1;
    p.power += (p.skillVal || 500);
    pushGameLog(gameData, '🔥 <b>' + p.name + '</b> ฮึดสู้รอดตายหวุดหวิด!');
    return;
  }
  p.lives = 0;
  p.pos = 1;
  p.power = p.basePower !== undefined ? p.basePower : 200;
  p.items = [];
  p.shield = false;
  p.immune = false;
  p.reflect = false;
  p.tempBuff = 0;
  p.deaths = (p.deaths || 0) + 1;
  pushGameLog(gameData, '💀 <b>' + p.name + '</b> สิ้นชีพ!');
}

function executeActiveSkill(skillName, caster, target, gameState) {
  const skillVal = caster.activeSkillVal > 0 ? caster.activeSkillVal : 1;

  switch (skillName) {
    // ---------------- กลุ่มโจมตีและทำความเสียหาย ----------------
    case 'stun':
      if (target) target.skipTurns = (target.skipTurns || 0) + 1;
      break;
    case 'damage_pierce':
      if (target) target.lives = Math.max(0, target.lives - skillVal);
      break;
    case 'damage_stun':
      if (target) {
        applyDamage(target, skillVal, caster);
        target.skipTurns = (target.skipTurns || 0) + 1;
      }
      break;
    case 'crit_execute':
      if (target) {
        if (target.lives <= 1) {
          target.lives = 0;
        } else {
          applyDamage(target, 2, caster);
        }
      }
      break;
    case 'burn_area':
      if (target && !target.immune && target.skillType !== 'item_immunity') {
        target.status.push('burn');
      }
      break;
    case 'damage_water':
      if (target) applyDamage(target, skillVal > 3 ? 1 : skillVal, caster);
      break;
    case 'poison_blind':
      if (target && !target.immune && target.skillType !== 'item_immunity') {
        target.status.push('poison');
      }
      break;

    // ---------------- กลุ่มป้องกันและฟื้นฟู ----------------
    case 'evade':
      caster.evade = true;
      break;
    case 'immune':
      caster.immune = true;
      break;
    case 'heal_aoe':
      gameState.players.forEach(p => {
        if (p.lives > 0) p.lives = Math.min(p.lives + skillVal, p.maxLives || 3);
      });
      break;
    case 'shield_hp':
      caster.shield = true;
      break;
    case 'reflect':
      caster.reflect = true;
      break;
    case 'cleanse_heal':
      caster.status = caster.status.filter(s => ['auto_revive', 'tank', 'invisible', 'move_boost'].indexOf(s) !== -1);
      caster.skipTurns = 0;
      caster.silenced = 0;
      caster.lives = Math.min(caster.lives + skillVal, caster.maxLives || 3);
      break;
    case 'revive':
      if (caster.status.indexOf('auto_revive') === -1) caster.status.push('auto_revive');
      break;
    case 'summon_tank':
      caster.status.push('tank');
      break;

    // ---------------- กลุ่มป่วนเป้าหมายและบัฟ ----------------
    case 'steal_money':
      if (target && !target.immune && target.skillType !== 'item_immunity') {
        const stealAmount = caster.activeSkillVal > 0 ? caster.activeSkillVal : 200;
        const stolen = Math.min(target.power, stealAmount);
        target.power -= stolen;
        caster.power += stolen;
      }
      break;
    case 'break_buff':
      if (target) {
        target.shield = false;
        target.evade = false;
        target.immune = false;
        target.reflect = false;
        target.status = target.status.filter(s => ['burn', 'poison', 'reduce_dice'].indexOf(s) !== -1);
      }
      break;
    case 'reduce_dice':
      if (target && !target.immune && target.skillType !== 'item_immunity') {
        target.status.push('reduce_dice');
      }
      break;
    case 'steal_buff':
      if (target) {
        if (target.shield) { target.shield = false; caster.shield = true; }
        if (target.evade) { target.evade = false; caster.evade = true; }
        if (target.immune) { target.immune = false; caster.immune = true; }
        if (target.reflect) { target.reflect = false; caster.reflect = true; }
      }
      break;
    case 'shuffle_item': {
      const allItems = [];
      gameState.players.forEach(p => {
        if (p.items) allItems.push.apply(allItems, p.items);
        p.items = [];
      });
      for (let i = allItems.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        const tmp = allItems[i];
        allItems[i] = allItems[j];
        allItems[j] = tmp;
      }
      let pIndex = 0;
      allItems.forEach(item => {
        gameState.players[pIndex].items.push(item);
        pIndex = (pIndex + 1) % gameState.players.length;
      });
      break;
    }
    case 'discard_item':
      if (target && target.items && target.items.length > 0 && !target.immune && target.skillType !== 'item_immunity') {
        const randIndex = Math.floor(Math.random() * target.items.length);
        target.items.splice(randIndex, 1);
      }
      break;
    case 'buff_stats':
      caster.power += (caster.activeSkillVal > 0 ? caster.activeSkillVal : 300);
      break;
    case 'half_op_power':
      if (target && !target.immune && target.skillType !== 'item_immunity') {
        target.power = Math.floor(target.power / 2);
      }
      break;

    // ---------------- กลุ่มควบคุมกระดานและการเคลื่อนที่ ----------------
    case 'pull_target':
      if (target && !target.immune && target.skillType !== 'item_immunity') {
        target.pos = caster.pos;
      }
      break;
    case 'swap_pos':
      if (target && !target.immune && target.skillType !== 'item_immunity') {
        const tempPos = caster.pos;
        caster.pos = target.pos;
        target.pos = tempPos;
      }
      break;
    case 'invis':
      caster.evade = true;
      if (caster.status.indexOf('invisible') === -1) caster.status.push('invisible');
      break;
    case 'move_boost':
      caster.status.push('move_boost');
      break;
    case 'warp_check':
      if (skillVal > 1 && skillVal <= 32) {
        caster.pos = skillVal;
      } else {
        caster.pos = ((caster.pos - 1 + 5) % 32) + 1;
      }
      break;
    case 'cancel_combat':
      caster.evade = true;
      if (caster.status.indexOf('peace') === -1) caster.status.push('peace');
      break;
    case 'peek_event':
      caster.shield = true;
      caster.power += (caster.activeSkillVal > 0 ? caster.activeSkillVal : 400);
      break;
    case 'reveal_map':
      caster.evade = true;
      caster.power += (caster.activeSkillVal > 0 ? caster.activeSkillVal : 500);
      break;
    // ---------------- สกิลเสริมใหม่สำหรับสร้างตัวละครอนาคต ----------------
    case 'heal_self':
      caster.lives = Math.min(caster.lives + skillVal, caster.maxLives || 3);
      break;
    case 'steal_life':
      if (target && !target.immune && target.skillType !== 'item_immunity') {
        const beforeLives = target.lives;
        applyDamage(target, 1, caster);
        if (target.lives < beforeLives) {
          caster.lives = Math.min(caster.lives + 1, caster.maxLives || 3);
        }
      }
      break;
    case 'power_burst_aoe': {
      const dmgPow = caster.activeSkillVal > 0 ? caster.activeSkillVal : 400;
      gameState.players.forEach(p => {
        if (p.id !== caster.id && p.lives > 0 && !p.immune && p.skillType !== 'item_immunity') {
          p.power = Math.max(0, p.power - dmgPow);
        }
      });
      break;
    }
    case 'dash_double':
      caster.status.push('double_dice');
      caster.power += (caster.activeSkillVal > 0 ? caster.activeSkillVal : 150);
      break;
    case 'curse_silence':
      if (target && !target.immune && target.skillType !== 'item_immunity') {
        target.silenced = (target.silenced || 0) + (skillVal > 0 ? skillVal : 2);
        target.power = Math.max(0, target.power - 200);
      }
      break;
  }

  return { caster: caster, target: target, gameState: gameState };
}

function applyDamage(target, damage, caster) {
  if (target.immune) return;
  if (target.evade) {
    target.evade = false;
    return;
  }
  if (target.reflect && caster) {
    target.reflect = false;
    caster.lives = Math.max(0, caster.lives - damage);
    return;
  }
  if (target.status && target.status.indexOf('tank') !== -1) {
    target.status = target.status.filter(s => s !== 'tank');
    return;
  }
  if (target.shield) {
    target.shield = false;
    return;
  }
  if (damage > 0) {
    target.lives = Math.max(0, target.lives - damage);
  }
}

function describeServerPassiveSkill(code, val) {
  const v = Number(val) || 0;
  const map = {
    item_immunity: 'กันไอเท็มและสกิลก่อกวนจากผู้เล่นอื่นทุกชนิด',
    world_event_immune: 'ไม่โดนผลกระทบแง่ลบจากเหตุการณ์โลกทุกชนิด',
    roll_bonus: 'ทอยเต๋าเดินหมากบวกแต้มพิเศษ +' + (v || 1) + ' เสมอ',
    extra_item_slot: 'กระเป๋าใหญ่ พกไอเท็มได้สูงสุด 4 ชิ้น',
    combat_power: 'เพิ่มพลังเวทย์ +' + (v || 100) + '✨ ก่อนเข้าต่อสู้ (PvP และบอส)',
    loop_power: 'รับโบนัสพลังเพิ่ม +' + (v || 150) + '✨ เมื่อผ่านจุดเริ่มต้น',
    start_item: 'เริ่มเกมพร้อมไอเท็มสุ่มฟรี 1 ชิ้น',
    revive_once: 'ตายครั้งแรกคืนชีพฟรีทันทีพร้อมพลังชีวิตเต็มหลอด',
    start_shield: 'เริ่มเกมพร้อมโล่และได้รับโล่เพิ่มทุกครั้งที่ผ่านช่อง 1',
    loop_item: 'ได้รับไอเท็มสุ่มฟรี 1 ชิ้นทุกครั้งที่ผ่านช่อง 1',
    combat_bonus: 'เมื่อแพ้ต่อสู้หรือจัดการบอส ได้พลังชดเชย +' + (v || 200) + '✨',
    extra_life: 'เพิ่มพลังชีวิตเริ่มต้น +' + (v || 1) + ' ดวง',
    bonus_chest: 'ทุกครั้งที่ได้รับไอเท็ม แถมไอเท็มสุ่มเพิ่มอีก 1 ชิ้น',
    discount_shop: 'ซื้อไอเท็มในร้านค้าราคาถูกลง 20%',
    vampire_strike: 'ชนะ PvP ดูดเลือดคืน +1 ดวง',
    counter_attack: 'แพ้ PvP มีโอกาส 50% สวนกลับ 1 ดาเมจ',
    double_reward: 'ตอบคำถามวรรณคดีถูกได้รางวัล x2',
    quiz_master: 'ตอบคำถามถูกได้รางวัล x2 พร้อมไอเท็มสุ่ม 1 ชิ้น',
    boss_slayer: 'สู้บอสทอยเต๋าคูณ x200 (ปกติ x100)',
    item_stealer: 'ชนะ PvP ขโมยไอเท็มคู่ต่อสู้ 1 ชิ้น',
    passive_heal: 'ฟื้นพลังชีวิต +1 ดวงทุกครั้งที่ผ่านช่อง 1',
    dice_master: 'ทอยลูกเต๋า 2 ลูกเสมอในการเดินหมาก',
    escape_artist: 'หนีบอสได้ 100% และหลบเหตุการณ์สุ่ม 50%',
    rich_start: 'รับโบนัสพลังเวทย์เพิ่ม +' + (v || 350) + '✨ ตอนเริ่มเกม',
    reflect_chance: 'แพ้ต่อสู้มีโอกาส ' + (v || 50) + '% สะท้อน 1 ดาเมจกลับ',
    power_step: 'รับพลังเวทย์ +' + (v || 10) + '✨ ทุกช่องที่เดิน',
    event_healer: 'เมื่อเกิดเหตุการณ์โลกฟื้น +' + (v || 1) + ' ดวงทันที',
    last_stand: 'ฮึดสู้คืน 1 ดวงพร้อมพลัง +' + (v || 500) + '✨ เมื่อใกล้ตาย 1 ครั้ง',
    shop_investor: 'รับโบนัสพลัง +' + (v || 500) + '✨ ทุกครั้งที่ตกช่องร้านค้า',
    critical_pvp: 'เข้าสู่ PvP รับพลังโจมตีพุ่งพล่าน +' + (v || 250) + '✨ ชั่วคราว',
    regen_turn: 'เริ่มเทิร์นฟื้นพลังชีวิต +' + (v || 1) + ' ดวงอัตโนมัติหากเลือดไม่เต็ม',
    tax_exempt: 'ยกเว้นภาษีสุริยุปราคาและรับพลัง +' + (v || 150) + '✨ แทน',
    chest_gold: 'เปิดหีบสมบัติรับพลังเพิ่ม +' + (v || 300) + '✨',
    skill_discount: 'ลดค่าร่าย Active Skill ลง ' + (v || 30) + '%'
  };
  return map[code] || '-';
}

function describeServerActiveSkill(code, val) {
  const v = (Number(val) || 0) > 0 ? Number(val) : 1;
  const k = String(code || '').trim().toLowerCase();
  const map = {
    stun: 'สาปเป้าหมายหยุดเดิน 1 เทิร์น',
    damage_pierce: 'โจมตีทะลุโล่ป้องกัน ลดพลังชีวิตเป้าหมาย ' + v + ' ดวง',
    damage_stun: 'ลดเลือดเป้าหมาย ' + v + ' ดวง และทำให้หยุดเดิน 1 เทิร์น',
    crit_execute: 'ปลิดชีพเป้าหมายทันทีหากเหลือ 1 ดวง (หรือลด 2 ดวง)',
    burn_area: 'เป้าหมายติดไฟเผาไหม้ เสีย 1 ดวงในเทิร์นถัดไป',
    steal_money: 'ขโมยพลังเวทย์จากเป้าหมาย ' + ((Number(val) || 0) > 0 ? Number(val) : 200) + '✨',
    break_buff: 'ล้างโล่ หลบหลีก สะท้อน และอมตะทั้งหมดของเป้าหมาย',
    half_op_power: 'ทอนพลังเวทย์ของเป้าหมายลงครึ่งหนึ่ง (หารสอง)',
    damage_water: 'โจมตีด้วยพลังน้ำ ลดเลือดเป้าหมาย 1 ดวง',
    evade: 'ซ่อนตัวหลบการปะทะ 1 ครั้ง',
    immune: 'อมตะป้องกันการโจมตีและสกิลก่อกวน 1 เทิร์น',
    heal_aoe: 'ฟื้นพลังชีวิต +' + v + ' ดวงให้ตัวเองและทุกคน',
    shield_hp: 'กางโล่ป้องกัน 1 ครั้ง',
    reflect: 'สะท้อนความเสียหายกลับ 1 ครั้ง',
    cleanse_heal: 'ล้างดีบัฟและฟื้นพลังชีวิต +' + v + ' ดวง',
    revive: 'ตั้งสถานะคืนชีพอัตโนมัติ 1 ดวงเมื่อตาย',
    pull_target: 'ดึงเป้าหมายมาตกช่องเดียวกับเรา',
    reduce_dice: 'ลดระยะเดินเป้าหมาย -2 ช่องในตาถัดไป',
    steal_buff: 'ขโมยโล่ หลบหลีก สะท้อน หรืออมตะจากเป้าหมาย',
    swap_pos: 'สลับตำแหน่งบนกระดานกับเป้าหมาย',
    invis: 'พรางตัวไม่ตกเป็นเป้า PvP/สกิล 1 เทิร์น',
    shuffle_item: 'สุ่มสลับไอเท็มของทุกคนบนกระดาน',
    poison_blind: 'เป้าหมายติดพิษ เสีย 1 ดวงในเทิร์นถัดไป',
    discard_item: 'สุ่มทำลายไอเท็มเป้าหมายทิ้ง 1 ชิ้น',
    buff_stats: 'เพิ่มพลังเวทย์ให้ตัวเองทันที +' + ((Number(val) || 0) > 0 ? Number(val) : 300) + '✨',
    move_boost: 'เพิ่มระยะเดินพิเศษ +' + v + ' ช่องในตาถัดไป',
    warp_check: 'วาร์ปเดินหน้า 5 ช่องทันที',
    summon_tank: 'อัญเชิญตัวแทนรับดาเมจแทน 1 ครั้ง',
    cancel_combat: 'ยกเลิกการต่อสู้ PvE/PvP เทิร์นนี้',
    peek_event: 'กางโล่พร้อมเพิ่มพลัง +' + ((Number(val) || 0) > 0 ? Number(val) : 400) + '✨',
    reveal_map: 'รับสถานะหลบหลีกพร้อมเพิ่มพลัง +' + ((Number(val) || 0) ? Number(val) : 500) + '✨',
    heal_self: 'ฟื้นฟูพลังชีวิตให้ตนเอง +' + v + ' ดวง และเสริมพลัง +200✨',
    steal_life: 'ดูดพลังชีวิตเป้าหมาย 1 ดวงมาเพิ่มให้ตัวเอง',
    power_burst_aoe: 'เพิ่มพลังตัวเอง +' + ((Number(val) || 0) > 0 ? Number(val) : 450) + '✨ และลดพลังคู่แข่งทุกคน 250✨',
    dash_double: 'ทอยเต๋า 2 ลูกในตาถัดไปพร้อมพลัง +200✨',
    curse_silence: 'สาปเป้าหมายติดใบ้ 2 เทิร์น และหยุดเดิน 1 เทิร์น'
  };
  return map[k] || '-';
}

// ฟังก์ชันสำหรับแอดมินกด "Run" ใน Apps Script Editor เพื่ออัปเดตสมดุล, ชื่อสกิลวรรณคดี, คอลัมน์ Bio และสร้างชีต SkillLibrary ลง Google Sheets โดยตรง
function applyBalancedSheetConfig() {
  return syncAllUpdatesToSheet();
}

function syncAllUpdatesToSheet() {
  const ss = getSS();
  if (!ss) throw new Error('ไม่สามารถเชื่อมต่อ Google Sheets ได้');

  const charBalance = {
    'ขุนแผน': { basePower: 300, activeCost: 950, activeCooldown: 4, bio: 'ยอดขุนพลแห่งกรุงศรีอยุธยา ผู้เปี่ยมด้วยวิชาอาคมและดาบฟ้าฟื้น คู่ใจม้าสีหมอก เก่งกาจทั้งการศึกและการประลองพลังเวทย์' },
    'ขุนช้าง': { basePower: 250, skillVal: 350, skill_name: 'มนต์มหาละลวย', effect_type: 'curse_silence', activeSkillVal: 2, activeCost: 400, activeCooldown: 3, bio: 'เศรษฐีผู้มั่งคั่งแห่งเมืองสุพรรณบุรี มีทรัพย์สมบัติมหาศาลและมนต์มหาละลวยสะกดคู่แข่งให้สิ้นฤทธิ์' },
    'นางวันทอง': { basePower: 300, skill_name: 'ควบม้าสีหมอก', effect_type: 'move_boost', activeSkillVal: 4, activeCost: 250, activeCooldown: 2, bio: 'สตรีงามผู้กุมหัวใจสองขุนศึกแห่งเสภาขุนช้างขุนแผน คล่องแคล่วในการเคลื่อนที่และสะสมของวิเศษ' },
    'พระสังข์': { basePower: 250, skill_name: 'มนต์จินดามณีเรียกทรัพย์', effect_type: 'power_burst_aoe', activeSkillVal: 450, activeCost: 500, activeCooldown: 3, bio: 'เจ้าชายในหอยสังข์ผู้เชี่ยวชาญมนต์จินดามณี มีปัญญาเป็นเลิศและเรียกทรัพย์พลังเวทย์ข่มคู่แข่งรอบกระดาน' },
    'นางรจนา': { basePower: 300, skillType: 'chest_gold', skillVal: 300, skill_name: 'เสี่ยงพวงมาลัย', effect_type: 'pull_target', activeCost: 400, activeCooldown: 3, bio: 'ธิดาองค์สุดท้องแห่งท้าวสามล ผู้มองเห็นทองแท้ภายในรูปเงาะป่า เปิดหีบสมบัติรับโชคพิเศษและดึงคู่ต่อสู้ด้วยพวงมาลัย' },
    'เงาะป่า': { basePower: 300, skillType: 'regen_turn', skillVal: 1, skill_name: 'ถอดรูปเงาะทอง', effect_type: 'buff_stats', activeSkillVal: 1050, activeCost: 600, activeCooldown: 3, bio: 'ร่างจำแลงของพระสังข์ที่ซ่อนกายาเนื้อทองไว้ ฟื้นฟูพลังชีวิตอัตโนมัติและถอดรูปเปล่งออร่าพลังมหาศาล' },
    'พระราม': { basePower: 300, skill_name: 'ศรพรหมาสตร์สยบมาร', effect_type: 'break_buff', activeCost: 350, activeCooldown: 2, bio: 'อวตารแห่งพระนารายณ์ ผู้นำทัพธรรมแห่งกรุงอโยธยา ทรงพลังทำลายม่านอาคมและปราบปรามจอมอสูรได้เด็ดขาด' },
    'พระลักษณ์': { basePower: 300, skillVal: 150, skill_name: 'เกราะเพชรเจ็ดสี', effect_type: 'immune', activeCost: 600, activeCooldown: 3, bio: 'พระอนุชาคู่พระทัยของพระราม มีจิตใจมั่นคงภักดี รอบรู้คาถาป้องกันภัยอันตราย' },
    'นางสีดา': { basePower: 300, skill_name: 'ลุยไฟพิสูจน์รัก', effect_type: 'evade', activeCost: 300, activeCooldown: 3, bio: 'อัครมเหสีผู้บริสุทธิ์แห่งพระราม เปี่ยมด้วยความศรัทธาอันแรงกล้า สามารถแคล้วคลาดจากภยันตรายทั้งปวง' },
    'ทศกัณฐ์': { basePower: 250, skillVal: 1, skill_name: 'กำแพงกรุงลงกา', effect_type: 'shield_hp', activeCost: 450, activeCooldown: 3, bio: 'เจ้ากรุงลงกาผู้มีสิบพักตร์ยี่สิบกร แข็งแกร่งด้วยพลังชีวิตอันมหาศาลและปราการคุ้มกันภัย' },
    'ไมยราพ': { basePower: 300, skill_name: 'ถอดดวงใจไว้ตรีกูฏ', effect_type: 'revive', activeSkillVal: 1, activeCost: 700, activeCooldown: 4, bio: 'พญายักษ์เจ้าแห่งเมืองบาดาล ผู้เรืองเวทย์วิชาสะกดทัพและถอดดวงใจไว้เป็นอมตะ' },
    'หนุมาน': { basePower: 300, skillVal: 200, skill_name: 'พยุหะวานรชาญสมร', effect_type: 'steal_money', activeSkillVal: 600, activeCost: 300, activeCooldown: 3, bio: 'ทหารเอกวานรเผือกบุตรพระพาย ฉลาดหลักแหลม คล่องแคล่ว และเก็บเกี่ยวพลังได้ทุกศึก' },
    'พาลี': { basePower: 300, skillType: 'critical_pvp', skillVal: 250, skill_name: 'พรพระอิศวรทอนกำลัง', effect_type: 'half_op_power', activeSkillVal: 0, activeCost: 650, activeCooldown: 4, bio: 'กษัตริย์วานรแห่งขีดขินผู้ได้รับพรลดทอนกำลังศัตรูลงกึ่งหนึ่ง ดุดันในศึก PvP และทอนพลังคู่แข่งครึ่งหนึ่งได้ทันที' },
    'สุครีพ': { basePower: 300, skill_name: 'ขวานฟ้าถล่มลงกา', effect_type: 'damage_stun', activeSkillVal: 1, activeCost: 900, activeCooldown: 4, bio: 'ขุนพลวานรสีชาดผู้ซื่อสัตย์แห่งกองทัพพระราม มีเกราะกำบังและหมัดสายฟ้าอันดุดัน' },
    'อิเหนา': { basePower: 300, skill_name: 'กริชระเด่นมนตรี', effect_type: 'steal_buff', activeCost: 450, activeCooldown: 3, bio: 'ระเด่นมนตรีแห่งกุเรปัน ผู้สง่างามและเจนจัดในการช่วงชิงความได้เปรียบจากศัตรู' },
    'นางบุษบา': { basePower: 300, skill_name: 'มนต์จันทราบริสุทธิ์', effect_type: 'cleanse_heal', activeSkillVal: 2, activeCost: 600, activeCooldown: 3, bio: 'เจ้าหญิงผู้เลอโฉมแห่งดาหา มีเมตตาบริสุทธิ์ช่วยชะล้างคำสาปและฟื้นฟูพลังชีวิตได้อย่างงดงาม' },
    'พระอภัยมณี': { basePower: 250, skill_name: 'เป่าปี่สะกดนิทรา', effect_type: 'reduce_dice', activeSkillVal: 1, activeCost: 250, activeCooldown: 2, bio: 'เจ้าชายผู้หลงใหลเสียงดนตรี มีเพลงปี่วิเศษที่ขับกล่อมสะกดใจศัตรูให้อ่อนแรงลง' },
    'สุดสาคร': { basePower: 300, skill_name: 'ไม้เท้ากายสิทธิ์เจรจา', effect_type: 'cancel_combat', activeCost: 300, activeCooldown: 3, bio: 'โอรสแห่งพระอภัยมณี ผู้เติบโตด้วยวิชาจากพระฤๅษี ฉลาดรู้ทันเล่ห์กลและรอดพ้นการปะทะได้' },
    'นางเงือก': { basePower: 300, skillVal: 2, skill_name: 'คลื่นสมุทรบาดาล', effect_type: 'damage_water', activeSkillVal: 1, activeCost: 650, activeCooldown: 3, bio: 'ราชินีแห่งท้องทะเลอันกว้างใหญ่ เคลื่อนไหวในกระแสน้ำได้รวดเร็วและเรียกคลื่นซัดศัตรู' },
    'พระฤๅษี': { basePower: 300, skill_name: 'น้ำทิพย์เกาะแก้วพิสดาร', effect_type: 'heal_aoe', activeSkillVal: 1, activeCost: 450, activeCooldown: 3, bio: 'มหาฤๅษีผู้ทรงศีลแห่งเกาะแก้วพิสดาร เปี่ยมด้วยเมตตาและศาสตร์แห่งการปรุงยาโอสถวิเศษ' },
    'ผีเสื้อสมุทร': { basePower: 350, skillType: 'tax_exempt', skillVal: 150, skill_name: 'ม่านหมอกอสูรทะเล', effect_type: 'invis', activeCost: 350, activeCooldown: 3, bio: 'ยักษีเจ้าแห่งท้องสมุทร ไม่ตกเป็นเป้าภาษีสุริยุปราคา ซ่อนกายาในม่านหมอกและอาศัยแรงคลื่นพลิกศึก' },
    'ม้านิลมังกร': { basePower: 300, skill_name: 'เขี้ยวเพชรสลับมิติ', effect_type: 'swap_pos', activeCost: 400, activeCooldown: 3, bio: 'สัตว์วิเศษคู่กายสุดสาคร เกล็ดนิลฟันเพชร กินแต่หินผา วิ่งทะยานข้ามมิติสลับที่ได้ดังใจนึก' },
    'พระอิศวร': { basePower: 250, skill_name: 'เนตรอัคคีบรรลัยกัลป์', effect_type: 'burn_area', activeSkillVal: 1, activeCost: 550, activeCooldown: 3, bio: 'มหาเทพผู้สร้างและทำลาย แวดล้อมด้วยเปลวเพลิงอมตะ ไม่มีมนต์ดำหรือไอเท็มใดกล้ำกรายได้' },
    'พระนารายณ์': { basePower: 300, skill_name: 'จักรนารายณ์สะท้อนเวทย์', effect_type: 'reflect', activeCost: 500, activeCooldown: 3, bio: 'มหาเทพผู้พิทักษ์จักรวาล มีสังข์ จักร คทา ตรีศูล ป้องกันภัยพิบัติโลกและสะท้อนการโจมตี' },
    'พระพรหม': { basePower: 250, skill_name: 'พรหมลิขิตสี่พักตร์', effect_type: 'peek_event', activeSkillVal: 800, activeCost: 500, activeCooldown: 3, bio: 'มหาเทพผู้กำหนดชะตากรรม ทอดพระเนตรรอบทิศ ทอยลูกเต๋าได้ครั้งละ 2 ลูกเสมอ' },
    'พระอินทร์': { basePower: 250, skill_name: 'เนตรทิพย์วชิราวุธ', effect_type: 'reveal_map', activeSkillVal: 850, activeCost: 500, activeCooldown: 3, bio: 'จอมเทพแห่งสวรรค์ชั้นดาวดึงส์ ผู้กุมสายฟ้าวชิราวุธและมีพรแห่งการฟื้นคืนชีพหนึ่งครั้ง' },
    'นางิ (ต่างโลก)': { basePower: 300, skill_name: 'ก้าวพริบตาข้ามมิติ', effect_type: 'warp_check', activeCost: 300, activeCooldown: 3, bio: 'นักเดินทางต่างมิติผู้มีความว่องไวเหนือมนุษย์ ถนัดการย่นระยะทางและหลบหลีกภัยอันตราย' },
    'ภัณฑกาฬ (ต่างโลก)': { basePower: 300, skillVal: 10, skill_name: 'อสนีทมิฬทะลวงเกราะ', effect_type: 'damage_pierce', activeSkillVal: 1, activeCost: 850, activeCooldown: 3, bio: 'นักรบผู้กุมสายฟ้าทมิฬ สะสมพลังเวทย์ทุกก้าวเดินและโจมตีเจาะเกราะได้โดยตรง' }
  };

  const itemBalance = {
    it01: { type: 'power_up', val: 150, price: 80 },
    it03: { type: 'silence', val: 0, price: 120 },
    it04: { type: 'skip_turn', val: 0, price: 120 },
    it05: { type: 'power_down_single', val: 300, price: 150 },
    it11: { type: 'move_boost_buff', val: 4, price: 250 },
    it12: { type: 'snare_bind', val: 400, price: 350 },
    it14: { type: 'power_down_all', val: 500, price: 800 },
    it16: { type: 'burn_strike', val: 1, price: 550 },
    it22: { type: 'pierce_shield', val: 0, price: 450 },
    it24: { type: 'power_surge_combat', val: 600, price: 750 },
    it25: { type: 'max_heal', val: 0, price: 850 },
    it27: { type: 'heal', val: 1, price: 750 },
    it28: { type: 'pierce_damage', val: 1, price: 1600 },
    it31: { type: 'attack', val: 1, price: 1400 },
    it32: { type: 'execute_low_hp', val: 2, price: 1650 },
    it33: { type: 'double_power', val: 0, price: 2000 },
    it34: { type: 'reveal_heal_buff', val: 350, price: 300 },
    it35: { type: 'heal_shield', val: 1, price: 900 },
    it36: { type: 'shield_all', val: 1, price: 650 },
    it37: { type: 'lullaby_slow', val: 200, price: 250 },
    it38: { type: 'dash_and_power', val: 4, price: 320 },
    it39: { type: 'steal_power', val: 500, price: 550 },
    it40: { type: 'x3_power', val: 0, price: 1600 },
    it41: { type: 'random_jackpot', val: 0, price: 320 },
    it42: { type: 'half_op_power', val: 0, price: 950 },
    it43: { type: 'phoenix_bell', val: 300, price: 950 }
  };

  const sheetC = ss.getSheetByName('Characters') || ss.getSheetByName('Charaters') || ss.getSheetByName('ตัวละคร');
  if (sheetC) {
    sheetC.getRange(1, 12).setValue('Bio');
    sheetC.getRange(1, 13).setValue('คำอธิบายสกิลติดตัว');
    sheetC.getRange(1, 14).setValue('คำอธิบายสกิลพิเศษ');
    const dataC = sheetC.getDataRange().getValues();
    for (let i = 1; i < dataC.length; i++) {
      const name = dataC[i][0] ? dataC[i][0].toString().trim() : '';
      const patch = charBalance[name];
      if (patch) {
        if (patch.skillType !== undefined) sheetC.getRange(i + 1, 3).setValue(patch.skillType);
        if (patch.skillVal !== undefined) sheetC.getRange(i + 1, 4).setValue(patch.skillVal);
        if (patch.basePower !== undefined) sheetC.getRange(i + 1, 5).setValue(patch.basePower);
        if (patch.bio !== undefined) sheetC.getRange(i + 1, 12).setValue(patch.bio);

        const rawActive = dataC[i][5] ? dataC[i][5].toString() : '';
        if (rawActive.indexOf('//') !== -1) {
          const parts = rawActive.split('//');
          const nextName = patch.skill_name || parts[0];
          const nextEff = patch.effect_type || parts[1];
          const nextVal = patch.activeSkillVal !== undefined ? patch.activeSkillVal : (parseInt(parts[2], 10) || 0);
          const nextCost = patch.activeCost !== undefined ? patch.activeCost : (parseInt(parts[3], 10) || 0);
          const nextCd = patch.activeCooldown !== undefined ? patch.activeCooldown : (parseInt(parts[4], 10) || 0);
          sheetC.getRange(i + 1, 6).setValue([nextName, nextEff, nextVal, nextCost, nextCd].join('//'));
        } else {
          if (patch.skill_name) sheetC.getRange(i + 1, 7).setValue(patch.skill_name);
          if (patch.effect_type) sheetC.getRange(i + 1, 8).setValue(patch.effect_type);
          if (patch.activeSkillVal !== undefined) sheetC.getRange(i + 1, 9).setValue(patch.activeSkillVal);
          if (patch.activeCost !== undefined) sheetC.getRange(i + 1, 10).setValue(patch.activeCost);
          if (patch.activeCooldown !== undefined) sheetC.getRange(i + 1, 11).setValue(patch.activeCooldown);
        }
      }
      if (name) {
        const curPassive = (patch && patch.skillType) || (dataC[i][2] ? dataC[i][2].toString().trim() : '');
        const curPassiveVal = (patch && patch.skillVal !== undefined) ? patch.skillVal : (parseInt(dataC[i][3], 10) || 0);
        const rawActNow = dataC[i][5] ? dataC[i][5].toString() : '';
        const actPartsNow = rawActNow.indexOf('//') !== -1 ? rawActNow.split('//') : [];
        const curEff = (patch && patch.effect_type) || (actPartsNow[1] ? actPartsNow[1].trim() : '') || (dataC[i][7] ? dataC[i][7].toString().trim() : '');
        const curActVal = (patch && patch.activeSkillVal !== undefined) ? patch.activeSkillVal : (parseInt(actPartsNow[2], 10) || parseInt(dataC[i][8], 10) || 0);
        sheetC.getRange(i + 1, 13).setValue(describeServerPassiveSkill(curPassive, curPassiveVal));
        sheetC.getRange(i + 1, 14).setValue(describeServerActiveSkill(curEff, curActVal));
      }
    }
  }

  const sheetI = ss.getSheetByName('Items');
  const newItems = [
    ['it34', 'แว่นแก้ววิเศษ', 'reveal_heal_buff', 350, '🦚', 300],
    ['it35', 'สังข์ทองมนต์ขลัง', 'heal_shield', 1, '🐚', 900],
    ['it36', 'เกราะสังข์เพชร', 'shield_all', 1, '🛡️', 650],
    ['it37', 'ขลุ่ยพระอภัย', 'lullaby_slow', 200, '🪈', 250],
    ['it38', 'อาชาสีหมอก', 'dash_and_power', 4, '🐎', 320],
    ['it39', 'กริชอาคม', 'steal_power', 500, '🗡️', 550],
    ['it40', 'ตรีศูลพระศิวะ', 'x3_power', 0, '🔱', 1600],
    ['it41', 'พวงมาลัยเสี่ยงทาย', 'random_jackpot', 0, '🌸', 320],
    ['it42', 'แก้วมณีโชติ', 'half_op_power', 0, '💎', 950],
    ['it43', 'ระฆังปลุกชีพ', 'phoenix_bell', 300, '🔔', 950]
  ];
  if (sheetI) {
    const dataI = sheetI.getDataRange().getValues();
    const existingItemIds = {};
    for (let i = 1; i < dataI.length; i++) {
      const id = dataI[i][0] ? dataI[i][0].toString().trim() : '';
      if (id) existingItemIds[id] = true;
      const patch = itemBalance[id];
      if (!patch) continue;
      if (patch.type !== undefined) sheetI.getRange(i + 1, 3).setValue(patch.type);
      if (patch.val !== undefined) sheetI.getRange(i + 1, 4).setValue(patch.val);
      if (patch.price !== undefined) sheetI.getRange(i + 1, 6).setValue(patch.price);
    }
    newItems.forEach(row => {
      if (!existingItemIds[row[0]]) sheetI.appendRow(row);
    });
  }

  const sheetE = ss.getSheetByName('Events');
  const eventUpdates = {
    ev2: { name: 'เทพประทานพร', type: 'power_all', val: 350 },
    ev3: { name: 'เทวาพิโรธ', type: 'halve_power_all', val: 25 },
    ev4: { name: 'โลกาวินาศ', type: 'drop_item_all', val: 1 },
    ev9: { name: 'พายุพัด', type: 'storm_back', val: 2 },
    ev10: { name: 'สายรุ้งพาดผ่าน', type: 'rainbow_blessing', val: 400 },
    ev13: { name: 'บ่อฟื้นฟู', type: 'healing_spring', val: 2 },
    ev14: { name: 'ตลาดมืดเปิด', type: 'black_market', val: 150 }
  };
  const newEvents = [
    ['ev16', 'จันทร์เพ็ญเมืองอโยธยา', 'power_all', 450],
    ['ev17', 'คลื่นยักษ์ผีเสื้อสมุทร', 'storm_back', 3],
    ['ev18', 'พระฤๅษีประทานพร', 'heal_all', 1],
    ['ev19', 'ม่านเกราะกรุงลงกา', 'divine_shield', 0],
    ['ev20', 'ท้องพระคลังสุวรรณภูมิ', 'gift_item_all', 0],
    ['ev21', 'พายุพระพายพัดส่ง', 'move_all', 3],
    ['ev22', 'อัคคีศรพรหมาสตร์', 'power_drain_all', 250],
    ['ev23', 'มนต์จินดามณี', 'rainbow_blessing', 350],
    ['ev24', 'วิชาสะกดทัพไมยราพ', 'reduce_dice_all', 0],
    ['ev25', 'วังน้ำวนเกาะแก้วพิสดาร', 'dimension_rift', 0],
    ['ev26', 'สุริยุปราคา', 'solar_eclipse', 10]
  ];
  if (sheetE) {
    const dataE = sheetE.getDataRange().getValues();
    const existingEvIds = {};
    for (let i = 1; i < dataE.length; i++) {
      const id = dataE[i][0] ? dataE[i][0].toString().trim() : '';
      if (id) existingEvIds[id] = true;
      const patch = eventUpdates[id];
      if (patch) {
        sheetE.getRange(i + 1, 2).setValue(patch.name);
        sheetE.getRange(i + 1, 3).setValue(patch.type);
        sheetE.getRange(i + 1, 4).setValue(patch.val);
      }
    }
    newEvents.forEach(row => {
      if (!existingEvIds[row[0]]) sheetE.appendRow(row);
    });
  }

  // สร้าง/อัปเดตแท็บ SkillLibrary รวบรวมสกิลทั้งหมด (รวมสกิลใหม่) สำหรับสร้างตัวละครเพิ่มในอนาคต
  let libSheet = ss.getSheetByName('SkillLibrary');
  if (!libSheet) libSheet = ss.insertSheet('SkillLibrary');
  libSheet.clear();
  const libRows = [
    ['Category', 'Code', 'RecommendedVal', 'RecommendedCost', 'RecommendedCooldown', 'Description'],
    ['Passive', 'item_immunity', 0, 0, 0, 'กันไอเท็มและสกิลก่อกวนจากผู้เล่นอื่นทุกชนิด'],
    ['Passive', 'world_event_immune', 0, 0, 0, 'ไม่โดนผลกระทบแง่ลบจากเหตุการณ์โลกทุกชนิด'],
    ['Passive', 'roll_bonus', 1, 0, 0, 'บวกแต้มเดินพิเศษตอนทอยเต๋า'],
    ['Passive', 'extra_item_slot', 0, 0, 0, 'เพิ่มช่องเก็บไอเท็มเป็น 4 ช่อง'],
    ['Passive', 'combat_power', 100, 0, 0, 'เพิ่มพลังก่อนเข้าสู้ PvP และบอส'],
    ['Passive', 'loop_power', 150, 0, 0, 'รับพลังเพิ่มเมื่อผ่านจุดเริ่มต้น'],
    ['Passive', 'start_item', 0, 0, 0, 'เริ่มเกมพร้อมไอเท็มสุ่ม 1 ชิ้น'],
    ['Passive', 'revive_once', 0, 0, 0, 'คืนชีพเต็มหลอดอัตโนมัติ 1 ครั้งเมื่อตาย'],
    ['Passive', 'start_shield', 0, 0, 0, 'กางโล่ตอนเริ่มเกมและทุกครั้งที่ผ่านช่อง 1'],
    ['Passive', 'loop_item', 0, 0, 0, 'ได้ไอเท็มสุ่มฟรีทุกครั้งที่ผ่านช่อง 1'],
    ['Passive', 'combat_bonus', 200, 0, 0, 'ได้พลังชดเชยเมื่อแพ้ PvP หรือสู้บอส'],
    ['Passive', 'extra_life', 1, 0, 0, 'เพิ่มพลังชีวิตเริ่มต้นเป็น 4 ดวง'],
    ['Passive', 'bonus_chest', 0, 0, 0, 'แถมไอเท็มสุ่มเพิ่ม 1 ชิ้นเมื่อได้รับไอเท็ม'],
    ['Passive', 'discount_shop', 0, 0, 0, 'ซื้อไอเท็มในร้านค้าถูกลง 20%'],
    ['Passive', 'vampire_strike', 0, 0, 0, 'ชนะ PvP ดูดเลือดคืน +1 ดวง'],
    ['Passive', 'counter_attack', 0, 0, 0, 'แพ้ PvP มีโอกาส 50% สวนกลับ 1 ดาเมจ'],
    ['Passive', 'double_reward', 0, 0, 0, 'ตอบคำถามถูกได้รางวัล x2'],
    ['Passive', 'quiz_master', 0, 0, 0, 'ตอบถูกได้ x2 พร้อมไอเท็มสุ่ม 1 ชิ้น'],
    ['Passive', 'boss_slayer', 0, 0, 0, 'สู้บอสทอยเต๋าคูณ x200'],
    ['Passive', 'item_stealer', 0, 0, 0, 'ชนะ PvP ขโมยไอเท็มคู่ต่อสู้ 1 ชิ้น'],
    ['Passive', 'passive_heal', 0, 0, 0, 'ฟื้น 1 ดวงทุกครั้งที่ผ่านจุดเริ่มต้น'],
    ['Passive', 'dice_master', 0, 0, 0, 'ทอยเต๋า 2 ลูกเสมอ'],
    ['Passive', 'escape_artist', 0, 0, 0, 'หนีบอสได้ 100% และหลบเหตุการณ์สุ่ม 50%'],
    ['Passive', 'rich_start', 350, 0, 0, 'รับโบนัสพลังเวทย์เพิ่มตอนเริ่มเกม'],
    ['Passive', 'reflect_chance', 50, 0, 0, 'แพ้ต่อสู้มีโอกาสสะท้อน 1 ดาเมจตามค่า %'],
    ['Passive', 'power_step', 10, 0, 0, 'รับพลังเวทย์เพิ่มทุกช่องที่เดิน'],
    ['Passive', 'event_healer', 1, 0, 0, 'เมื่อเกิดเหตุการณ์โลกฟื้น 1 ดวงทันที'],
    ['Passive', 'last_stand', 500, 0, 0, 'ฮึดสู้คืน 1 ดวงพร้อมพลังเพิ่มเมื่อใกล้ตาย 1 ครั้ง'],
    ['Passive', 'shop_investor', 500, 0, 0, 'รับพลังเพิ่มทุกครั้งที่ตกช่องร้านค้า'],
    ['Passive (ใหม่)', 'critical_pvp', 25, 0, 0, 'มีโอกาส % (เช่น 25%) สร้างความเสียหาย PvP เป็น 2 เท่า'],
    ['Passive (ใหม่)', 'regen_turn', 1, 0, 0, 'ฟื้นฟูพลังชีวิต +1 ดวงอัตโนมัติเมื่อเริ่มเทิร์นหากเลือดไม่เต็ม'],
    ['Passive (ใหม่)', 'tax_exempt', 150, 0, 0, 'ยกเว้นภาษีเวทย์สุริยุปราคา 10% และรับโบนัสพลังแทน'],
    ['Passive (ใหม่)', 'chest_gold', 300, 0, 0, 'ได้รับพลังเวทย์เพิ่มเมื่อเปิดหีบสมบัติ'],
    ['Passive (ใหม่)', 'skill_discount', 30, 0, 0, 'ลดค่าร่ายสกิลพิเศษ (Active) ลงตาม % (ค่าแนะนำ 30%)'],
    ['Active', 'crit_execute', 2, 950, 4, 'ปลิดชีพเป้าหมายที่เหลือ 1 ดวง หรือลด 2 ดวง'],
    ['Active', 'damage_pierce', 1, 850, 3, 'โจมตีทะลุโล่ป้องกัน'],
    ['Active', 'damage_stun', 1, 900, 4, 'ลดเลือดและทำให้เป้าหมายหยุดเดิน 1 ตา'],
    ['Active', 'damage_water', 1, 650, 3, 'โจมตีลดเลือด 1 ดวง'],
    ['Active', 'burn_area', 1, 550, 3, 'ติดไฟเผาไหม้ เสีย 1 ดวงในเทิร์นถัดไป'],
    ['Active', 'poison_blind', 1, 550, 3, 'ติดพิษ เสีย 1 ดวงในเทิร์นถัดไป'],
    ['Active', 'stun', 1, 450, 3, 'สาปเป้าหมายหยุดเดิน 1 เทิร์น'],
    ['Active', 'steal_money', 600, 300, 3, 'ขโมยพลังเวทย์จากเป้าหมาย'],
    ['Active', 'buff_stats', 1050, 600, 3, 'เพิ่มพลังเวทย์ให้ตัวเองทันที'],
    ['Active', 'move_boost', 4, 250, 2, 'เพิ่มระยะเดินพิเศษในตาถัดไป'],
    ['Active', 'warp_check', 0, 300, 3, 'วาร์ปเดินหน้า 5 ช่องทันที'],
    ['Active', 'pull_target', 0, 400, 3, 'ดึงเป้าหมายมาตกช่องเดียวกับเรา'],
    ['Active', 'swap_pos', 0, 400, 3, 'สลับตำแหน่งกับเป้าหมาย'],
    ['Active', 'reduce_dice', 1, 250, 2, 'ลดระยะเดินเป้าหมายลง 2 ช่อง'],
    ['Active', 'break_buff', 0, 350, 2, 'ล้างโล่/อมตะ/หลบ/สะท้อนของเป้าหมาย'],
    ['Active', 'half_op_power', 0, 650, 4, 'ทอนพลังเวทย์ของเป้าหมายลงครึ่งหนึ่ง (หารสอง)'],
    ['Active', 'steal_buff', 0, 450, 3, 'ขโมยโล่/อมตะ/หลบ/สะท้อนของเป้าหมาย'],
    ['Active', 'shield_hp', 1, 450, 3, 'กางโล่ป้องกัน 1 ครั้ง'],
    ['Active', 'evade', 0, 300, 3, 'ซ่อนตัวหลบการปะทะ 1 ครั้ง'],
    ['Active', 'invis', 0, 350, 3, 'พรางตัว 1 เทิร์น'],
    ['Active', 'reflect', 0, 500, 3, 'สะท้อนดาเมจกลับ 1 ครั้ง'],
    ['Active', 'immune', 0, 600, 3, 'อมตะป้องกันไอเท็ม/สกิล 1 เทิร์น'],
    ['Active', 'revive', 1, 700, 4, 'ตั้งสถานะคืนชีพอัตโนมัติ 1 ครั้ง'],
    ['Active', 'heal_aoe', 1, 450, 3, 'ฮีลทุกคน +1 ดวง'],
    ['Active', 'cleanse_heal', 2, 600, 3, 'ล้างดีบัฟและฮีลตัวเอง +2 ดวง'],
    ['Active', 'cancel_combat', 0, 300, 3, 'ยกเลิกการต่อสู้ PvE/PvP เทิร์นนี้'],
    ['Active', 'peek_event', 800, 500, 3, 'กางโล่พร้อมเพิ่มพลังให้ตัวเอง'],
    ['Active', 'reveal_map', 850, 500, 3, 'หลบหลีกพร้อมเพิ่มพลังให้ตัวเอง'],
    ['Active (ใหม่)', 'heal_self', 2, 450, 3, 'ฟื้นฟูพลังชีวิตให้ตัวเองเท่านั้น +2 ดวง'],
    ['Active (ใหม่)', 'steal_life', 1, 750, 4, 'ดูดพลังชีวิตเป้าหมาย 1 ดวงมาเพิ่มให้ตัวเอง'],
    ['Active (ใหม่)', 'power_burst_aoe', 450, 500, 3, 'เพิ่มพลังตัวเอง +450✨ และลดพลังคู่แข่งทุกคน 250✨'],
    ['Active (ใหม่)', 'dash_double', 150, 350, 3, 'รับสิทธิ์ทอยเต๋า 2 ลูกในเทิร์นนี้ + พลัง 150✨'],
    ['Active (ใหม่)', 'curse_silence', 2, 400, 3, 'ทำให้เป้าหมายติดใบ้ 2 เทิร์น และหยุดเดิน 1 เทิร์น']
  ];
  libSheet.getRange(1, 1, libRows.length, 6).setValues(libRows);

  getOrCreateUsersSheet(ss);
  CacheService.getScriptCache().remove('wow_game_config');
  return { success: true, msg: 'อัปเดตสมดุล สกิล/ไอเท็มไม่ซ้ำ คอลัมน์ Bio และชีต Users/SkillLibrary เรียบร้อย!' };
}

const COSMETIC_CATALOG_SERVER = {
  skin: { rainbow: 40, neon_cyan: 50, rose_gold: 60, obsidian: 80 },
  frame: { frame_gold: 30, frame_lotus: 40, frame_dragon: 60, frame_royal: 100 },
  dice: { jade: 35, ruby: 50, galaxy: 75, gold_royal: 100 }
};

function safeJsonParse(raw, fallback) {
  if (!raw || typeof raw !== 'string') return fallback;
  try {
    const parsed = JSON.parse(raw);
    return (parsed && typeof parsed === 'object') ? parsed : fallback;
  } catch (e) {
    return fallback;
  }
}

function normalizeUserCosmetics(raw) {
  const c = safeJsonParse(raw, {});
  return {
    unlockedSkins: Array.isArray(c.unlockedSkins) ? c.unlockedSkins : [],
    unlockedFrames: Array.isArray(c.unlockedFrames) ? c.unlockedFrames : [],
    unlockedDice: Array.isArray(c.unlockedDice) ? c.unlockedDice : [],
    equippedFrame: typeof c.equippedFrame === 'string' && c.equippedFrame ? c.equippedFrame : 'default',
    equippedDice: typeof c.equippedDice === 'string' && c.equippedDice ? c.equippedDice : 'classic'
  };
}

function normalizeUserAlbum(raw) {
  const a = safeJsonParse(raw, {});
  return {
    chars: Array.isArray(a.chars) ? a.chars : [],
    bosses: Array.isArray(a.bosses) ? a.bosses : [],
    events: Array.isArray(a.events) ? a.events : []
  };
}

function normalizeUserBadges(raw) {
  const b = safeJsonParse(raw, {});
  return {
    unlocked: Array.isArray(b.unlocked) ? b.unlocked : [],
    activeTitle: typeof b.activeTitle === 'string' ? b.activeTitle : '',
    bossKills: Number(b.bossKills) || 0,
    quizCorrect: Number(b.quizCorrect) || 0,
    maxStreak: Number(b.maxStreak) || 0
  };
}

function mergeUniqueStrList(baseArr, addArr) {
  const set = {};
  (Array.isArray(baseArr) ? baseArr : []).forEach(v => { const s = String(v || '').trim(); if (s) set[s] = true; });
  (Array.isArray(addArr) ? addArr : []).forEach(v => { const s = String(v || '').trim(); if (s) set[s] = true; });
  return Object.keys(set);
}

function getOrCreateUsersSheet(ss) {
  let sheet = ss.getSheetByName(USERS_SHEET_NAME);
  const fullHeaders = ['UserID', 'Name', 'Class', 'GamesPlayed', 'Wins', 'PvPKills', 'GameScore', 'Avatar', 'LastUpdated', 'LastMatchId', 'CosmeticsJson', 'AlbumJson', 'BadgesJson'];
  if (!sheet) {
    sheet = ss.insertSheet(USERS_SHEET_NAME);
    sheet.appendRow(fullHeaders);
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(fullHeaders);
  } else if (sheet.getLastColumn() < 13) {
    const existingHdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    for (let c = existingHdr.length; c < fullHeaders.length; c++) {
      sheet.getRange(1, c + 1).setValue(fullHeaders[c]);
    }
  }
  return sheet;
}

function findStudentInLibrarySheet(userId) {
  const code = String(userId || '').trim();
  if (!code) return { ok: false, error: 'กรุณากรอกรหัสผู้ใช้งาน' };
  let libSS = null;
  try {
    libSS = SpreadsheetApp.openById(LIBRARY_SHEET_ID);
  } catch (e) {
    return { ok: false, error: 'ไม่สามารถเชื่อมต่อ Google Sheet ห้องสมุดได้ (' + e.message + ')' };
  }
  if (!libSS) return { ok: false, error: 'ไม่พบไฟล์ Google Sheet ห้องสมุด' };
  const sheet = libSS.getSheetByName(LIBRARY_TAB_NAME);
  if (!sheet) return { ok: false, error: 'ไม่พบแท็บชื่อ "' + LIBRARY_TAB_NAME + '" ในชีตห้องสมุด' };

  const values = sheet.getDataRange().getValues();
  const norm = code.toLowerCase();
  for (let i = 1; i < values.length; i++) {
    const cellId = String(values[i][0] !== undefined ? values[i][0] : '').trim();
    if (cellId && cellId.toLowerCase() === norm) {
      return {
        ok: true,
        sheet: sheet,
        rowIndex: i + 1,
        id: cellId,
        name: String(values[i][1] || '').trim(),
        className: String(values[i][2] || '').trim(),
        score: Number(values[i][3]) || 0
      };
    }
  }
  return { ok: false, error: 'ไม่พบรหัสผู้ใช้งาน "' + code + '" ในระบบห้องสมุด' };
}

function findOrCreateGameUserRow(usersSheet, studentInfo) {
  const data = usersSheet.getDataRange().getValues();
  const norm = String(studentInfo.id).trim().toLowerCase();
  for (let i = 1; i < data.length; i++) {
    const rowId = String(data[i][0] !== undefined ? data[i][0] : '').trim();
    if (rowId && rowId.toLowerCase() === norm) {
      const rowNum = i + 1;
      if (studentInfo.name && String(data[i][1] || '').trim() !== studentInfo.name) {
        usersSheet.getRange(rowNum, 2).setValue(studentInfo.name);
      }
      if (studentInfo.className && String(data[i][2] || '').trim() !== studentInfo.className) {
        usersSheet.getRange(rowNum, 3).setValue(studentInfo.className);
      }
      return {
        rowIndex: rowNum,
        id: rowId,
        name: studentInfo.name || String(data[i][1] || '').trim(),
        className: studentInfo.className || String(data[i][2] || '').trim(),
        gamesPlayed: Number(data[i][3]) || 0,
        wins: Number(data[i][4]) || 0,
        kills: Number(data[i][5]) || 0,
        gameScore: Number(data[i][6]) || 0,
        avatar: String(data[i][7] || '').trim(),
        lastMatchId: String(data[i][9] || '').trim(),
        cosmetics: normalizeUserCosmetics(String(data[i][10] || '')),
        album: normalizeUserAlbum(String(data[i][11] || '')),
        badges: normalizeUserBadges(String(data[i][12] || ''))
      };
    }
  }

  usersSheet.appendRow([
    studentInfo.id,
    studentInfo.name || '',
    studentInfo.className || '',
    0,
    0,
    0,
    0,
    '',
    new Date(),
    '',
    '',
    '',
    ''
  ]);
  const newRowIdx = usersSheet.getLastRow();
  return {
    rowIndex: newRowIdx,
    id: studentInfo.id,
    name: studentInfo.name || '',
    className: studentInfo.className || '',
    gamesPlayed: 0,
    wins: 0,
    kills: 0,
    gameScore: 0,
    avatar: '',
    lastMatchId: '',
    cosmetics: normalizeUserCosmetics(''),
    album: normalizeUserAlbum(''),
    badges: normalizeUserBadges('')
  };
}

function buildUserResponseObj(uRow, libScore) {
  return {
    id: uRow.id,
    name: uRow.name,
    className: uRow.className,
    libraryScore: Number(libScore) || 0,
    gamesPlayed: uRow.gamesPlayed,
    wins: uRow.wins,
    kills: uRow.kills,
    gameScore: uRow.gameScore,
    avatar: uRow.avatar,
    cosmetics: uRow.cosmetics || normalizeUserCosmetics(''),
    album: uRow.album || normalizeUserAlbum(''),
    badges: uRow.badges || normalizeUserBadges('')
  };
}

function parseGameUserRowAt(dataRow, rowNum, studentInfo) {
  return {
    rowIndex: rowNum,
    id: String(dataRow[0] || '').trim(),
    name: (studentInfo && studentInfo.name) || String(dataRow[1] || '').trim(),
    className: (studentInfo && studentInfo.className) || String(dataRow[2] || '').trim(),
    gamesPlayed: Number(dataRow[3]) || 0,
    wins: Number(dataRow[4]) || 0,
    kills: Number(dataRow[5]) || 0,
    gameScore: Number(dataRow[6]) || 0,
    avatar: String(dataRow[7] || '').trim(),
    lastMatchId: String(dataRow[9] || '').trim(),
    cosmetics: normalizeUserCosmetics(String(dataRow[10] || '')),
    album: normalizeUserAlbum(String(dataRow[11] || '')),
    badges: normalizeUserBadges(String(dataRow[12] || ''))
  };
}

function loginUser(userId) {
  const stu = findStudentInLibrarySheet(userId);
  if (!stu.ok) return { success: false, msg: stu.error };
  const ss = getSS();
  if (!ss) return { success: false, msg: 'เชื่อมต่อฐานข้อมูลเกมไม่ได้' };

  const existingSheet = ss.getSheetByName(USERS_SHEET_NAME);
  if (existingSheet && existingSheet.getLastColumn() >= 13) {
    const data = existingSheet.getDataRange().getValues();
    const norm = String(stu.id).trim().toLowerCase();
    for (let i = 1; i < data.length; i++) {
      const rowId = String(data[i][0] !== undefined ? data[i][0] : '').trim();
      if (rowId && rowId.toLowerCase() === norm) {
        const sameName = !stu.name || String(data[i][1] || '').trim() === stu.name;
        const sameClass = !stu.className || String(data[i][2] || '').trim() === stu.className;
        if (sameName && sameClass) {
          return { success: true, user: buildUserResponseObj(parseGameUserRowAt(data[i], i + 1, stu), stu.score) };
        }
        break;
      }
    }
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return { success: false, msg: 'เซิร์ฟเวอร์กำลังยุ่ง กรุณาลองใหม่' };
  try {
    const usersSheet = getOrCreateUsersSheet(ss);
    const uRow = findOrCreateGameUserRow(usersSheet, stu);
    return { success: true, user: buildUserResponseObj(uRow, stu.score) };
  } finally {
    lock.releaseLock();
  }
}

function getUserProfile(userId) {
  const stu = findStudentInLibrarySheet(userId);
  if (!stu.ok) return { success: false, msg: stu.error };
  const ss = getSS();
  if (!ss) return { success: false, msg: 'เชื่อมต่อฐานข้อมูลเกมไม่ได้' };
  const usersSheet = getOrCreateUsersSheet(ss);
  const uRow = findOrCreateGameUserRow(usersSheet, stu);
  return { success: true, user: buildUserResponseObj(uRow, stu.score) };
}

function updateUserAvatar(userId, avatarUrl) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return { success: false, msg: 'เซิร์ฟเวอร์กำลังยุ่ง กรุณาลองใหม่' };
  try {
    const stu = findStudentInLibrarySheet(userId);
    if (!stu.ok) return { success: false, msg: stu.error };
    const ss = getSS();
    if (!ss) return { success: false, msg: 'เชื่อมต่อฐานข้อมูลเกมไม่ได้' };
    const usersSheet = getOrCreateUsersSheet(ss);
    const uRow = findOrCreateGameUserRow(usersSheet, stu);
    const nextAvatar = String(avatarUrl || '').trim();
    usersSheet.getRange(uRow.rowIndex, 8, 1, 2).setValues([[nextAvatar, new Date()]]);
    return { success: true, avatar: nextAvatar };
  } finally {
    lock.releaseLock();
  }
}

function computeEarnedBadges(uRow) {
  const badges = uRow.badges || normalizeUserBadges('');
  const album = uRow.album || normalizeUserAlbum('');
  const set = {};
  (badges.unlocked || []).forEach(id => { set[id] = true; });
  if ((uRow.gamesPlayed || 0) >= 1) set['first_step'] = true;
  if ((uRow.wins || 0) >= 1) set['champion'] = true;
  if ((badges.bossKills || 0) >= 3) set['boss_slayer'] = true;
  if ((badges.quizCorrect || 0) >= 10 || (badges.maxStreak || 0) >= 3) set['wise_scholar'] = true;
  if ((uRow.kills || 0) >= 5) set['pvp_warrior'] = true;
  const albumCount = (album.chars ? album.chars.length : 0) + (album.bosses ? album.bosses.length : 0) + (album.events ? album.events.length : 0);
  if (albumCount >= 10) set['collector'] = true;
  badges.unlocked = Object.keys(set);
  return badges;
}

function applyProgressPatchToRow(uRow, patch) {
  const p = (patch && typeof patch === 'object') ? patch : {};
  const album = uRow.album || normalizeUserAlbum('');
  album.chars = mergeUniqueStrList(album.chars, p.addChars);
  album.bosses = mergeUniqueStrList(album.bosses, p.addBosses);
  album.events = mergeUniqueStrList(album.events, p.addEvents);

  const badges = uRow.badges || normalizeUserBadges('');
  badges.bossKills = (badges.bossKills || 0) + Math.max(0, parseInt(p.addBossKills, 10) || 0);
  badges.quizCorrect = (badges.quizCorrect || 0) + Math.max(0, parseInt(p.addQuizCorrect, 10) || 0);
  badges.maxStreak = Math.max(badges.maxStreak || 0, parseInt(p.maxQuizStreak, 10) || 0);
  if (Array.isArray(p.unlockBadges)) {
    badges.unlocked = mergeUniqueStrList(badges.unlocked, p.unlockBadges);
  }
  uRow.album = album;
  uRow.badges = computeEarnedBadges(uRow);
}

function purchaseCosmeticItem(userId, category, itemId) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { success: false, msg: 'เซิร์ฟเวอร์กำลังยุ่ง กรุณาลองใหม่' };
  try {
    const cat = String(category || '').trim();
    const id = String(itemId || '').trim();
    if (!COSMETIC_CATALOG_SERVER[cat] || COSMETIC_CATALOG_SERVER[cat][id] === undefined) {
      return { success: false, msg: 'ไม่พบรายการของตกแต่งนี้' };
    }
    const price = COSMETIC_CATALOG_SERVER[cat][id];
    const stu = findStudentInLibrarySheet(userId);
    if (!stu.ok) return { success: false, msg: stu.error };
    const ss = getSS();
    if (!ss) return { success: false, msg: 'เชื่อมต่อฐานข้อมูลเกมไม่ได้' };
    const usersSheet = getOrCreateUsersSheet(ss);
    const uRow = findOrCreateGameUserRow(usersSheet, stu);
    const cos = uRow.cosmetics;
    const listKey = cat === 'skin' ? 'unlockedSkins' : (cat === 'frame' ? 'unlockedFrames' : 'unlockedDice');
    if (cos[listKey].indexOf(id) !== -1) {
      return { success: true, alreadyOwned: true, user: buildUserResponseObj(uRow, stu.score) };
    }
    const curScore = Number(stu.score) || 0;
    if (curScore < price) {
      return { success: false, msg: 'คะแนนห้องสมุดไม่พอ (ต้องการ ' + price + ' คะแนน)' };
    }
    const nextScore = curScore - price;
    cos[listKey].push(id);
    if (cat === 'frame') cos.equippedFrame = id;
    if (cat === 'dice') cos.equippedDice = id;

    stu.sheet.getRange(stu.rowIndex, 4).setValue(nextScore);
    usersSheet.getRange(uRow.rowIndex, 9).setValue(new Date());
    usersSheet.getRange(uRow.rowIndex, 11).setValue(JSON.stringify(cos));
    uRow.cosmetics = cos;
    return { success: true, alreadyOwned: false, spent: price, libraryScore: nextScore, user: buildUserResponseObj(uRow, nextScore) };
  } finally {
    lock.releaseLock();
  }
}

function equipUserCustomization(userId, payload) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return { success: false, msg: 'เซิร์ฟเวอร์กำลังยุ่ง กรุณาลองใหม่' };
  try {
    const stu = findStudentInLibrarySheet(userId);
    if (!stu.ok) return { success: false, msg: stu.error };
    const ss = getSS();
    if (!ss) return { success: false, msg: 'เชื่อมต่อฐานข้อมูลเกมไม่ได้' };
    const usersSheet = getOrCreateUsersSheet(ss);
    const uRow = findOrCreateGameUserRow(usersSheet, stu);
    const req = (payload && typeof payload === 'object') ? payload : {};
    const cos = uRow.cosmetics;
    const badges = uRow.badges;

    if (req.frame !== undefined) {
      const f = String(req.frame || 'default').trim();
      if (f === 'default' || cos.unlockedFrames.indexOf(f) !== -1) cos.equippedFrame = f;
    }
    if (req.dice !== undefined) {
      const d = String(req.dice || 'classic').trim();
      if (d === 'classic' || cos.unlockedDice.indexOf(d) !== -1) cos.equippedDice = d;
    }
    if (req.activeTitle !== undefined) {
      const t = String(req.activeTitle || '').trim();
      if (!t || badges.unlocked.indexOf(t) !== -1) badges.activeTitle = t;
    }

    usersSheet.getRange(uRow.rowIndex, 9).setValue(new Date());
    usersSheet.getRange(uRow.rowIndex, 11).setValue(JSON.stringify(cos));
    usersSheet.getRange(uRow.rowIndex, 13).setValue(JSON.stringify(badges));
    uRow.cosmetics = cos;
    uRow.badges = badges;
    return { success: true, user: buildUserResponseObj(uRow, stu.score) };
  } finally {
    lock.releaseLock();
  }
}

function syncUserProgress(userId, progressPatch) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return { success: false, msg: 'เซิร์ฟเวอร์กำลังยุ่ง กรุณาลองใหม่' };
  try {
    const stu = findStudentInLibrarySheet(userId);
    if (!stu.ok) return { success: false, msg: stu.error };
    const ss = getSS();
    if (!ss) return { success: false, msg: 'เชื่อมต่อฐานข้อมูลเกมไม่ได้' };
    const usersSheet = getOrCreateUsersSheet(ss);
    const uRow = findOrCreateGameUserRow(usersSheet, stu);
    applyProgressPatchToRow(uRow, progressPatch);
    usersSheet.getRange(uRow.rowIndex, 9).setValue(new Date());
    usersSheet.getRange(uRow.rowIndex, 12, 1, 2).setValues([[JSON.stringify(uRow.album), JSON.stringify(uRow.badges)]]);
    return { success: true, user: buildUserResponseObj(uRow, stu.score) };
  } finally {
    lock.releaseLock();
  }
}

function recordUserMatchResult(userId, matchId, rank, pvpKills, isOfflineMode, extraStats) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { success: false, msg: 'เซิร์ฟเวอร์กำลังยุ่ง กรุณาลองใหม่' };
  try {
    const code = String(userId || '').trim();
    const mId = String(matchId || '').trim();
    if (!code) return { success: false, msg: 'ไม่พบรหัสผู้ใช้' };

    const recKey = mId ? ('wow_rec_' + mId + '_' + code.toLowerCase()) : '';
    const cache = CacheService.getScriptCache();
    if (recKey && cache.get(recKey)) {
      return { success: true, alreadyRecorded: true, pointsEarned: 0 };
    }

    const stu = findStudentInLibrarySheet(code);
    if (!stu.ok) return { success: false, msg: stu.error };
    const ss = getSS();
    if (!ss) return { success: false, msg: 'เชื่อมต่อฐานข้อมูลเกมไม่ได้' };
    const usersSheet = getOrCreateUsersSheet(ss);
    const uRow = findOrCreateGameUserRow(usersSheet, stu);

    if (mId && uRow.lastMatchId === mId) {
      if (recKey) cache.put(recKey, '1', 21600);
      return { success: true, alreadyRecorded: true, pointsEarned: 0 };
    }

    const rankNum = parseInt(rank, 10) || 4;
    const rankTable = { 1: 50, 2: 30, 3: 10, 4: 0 };
    let pts = rankTable[rankNum] !== undefined ? rankTable[rankNum] : 0;
    if (isOfflineMode) pts = Math.floor(pts / 2);

    const addKills = Math.max(0, parseInt(pvpKills, 10) || 0);
    const nextPlayed = uRow.gamesPlayed + 1;
    const nextWins = uRow.wins + (rankNum === 1 ? 1 : 0);
    const nextKills = uRow.kills + addKills;
    const nextGameScore = uRow.gameScore + pts;
    const nextLibScore = (Number(stu.score) || 0) + pts;

    uRow.gamesPlayed = nextPlayed;
    uRow.wins = nextWins;
    uRow.kills = nextKills;
    uRow.gameScore = nextGameScore;
    applyProgressPatchToRow(uRow, extraStats);

    usersSheet.getRange(uRow.rowIndex, 4, 1, 10).setValues([[
      nextPlayed,
      nextWins,
      nextKills,
      nextGameScore,
      uRow.avatar,
      new Date(),
      mId,
      JSON.stringify(uRow.cosmetics),
      JSON.stringify(uRow.album),
      JSON.stringify(uRow.badges)
    ]]);

    if (pts > 0) {
      stu.sheet.getRange(stu.rowIndex, 4).setValue(nextLibScore);
    }

    if (recKey) cache.put(recKey, '1', 21600);
    return {
      success: true,
      alreadyRecorded: false,
      pointsEarned: pts,
      libraryScore: nextLibScore,
      user: buildUserResponseObj(uRow, nextLibScore)
    };
  } finally {
    lock.releaseLock();
  }
}
