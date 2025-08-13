/**
 * 言霊召喚バトル GAS WebApp
 * コンテナバウンドスクリプト版（スプレッドシートID不要）
 */

const SHEET_NAME = 'Games';
const POLL_INTERVAL_SEC = 5;

// フロントエンド配信
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('言霊召喚バトル')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ========= データ層 ========= */

function getGamesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.getRange(1,1,1,3).setValues([['gameId','createdAt','stateJson']]);
    sheet.getRange(1,1,1,3).setFontWeight('bold');
  }
  return sheet;
}

function findRowByGameId_(gameId) {
  const sh = getGamesSheet_();
  const last = sh.getLastRow();
  if (last < 2) return null;
  const values = sh.getRange(2,1,last-1,1).getValues();
  for (let i=0;i<values.length;i++){
    if (values[i][0] === gameId) return i+2;
  }
  return null;
}

function loadState_(gameId) {
  const row = findRowByGameId_(gameId);
  if (!row) return null;
  const json = getGamesSheet_().getRange(row,3).getValue();
  if (!json) return null;
  try {
    return JSON.parse(json);
  } catch (e) {
    console.error('JSON parse error:', e);
    return null;
  }
}

function saveState_(state) {
  const sh = getGamesSheet_();
  const row = findRowByGameId_(state.id);
  const json = JSON.stringify(state);
  if (row) {
    sh.getRange(row,3).setValue(json);
  } else {
    sh.appendRow([state.id, new Date(), json]);
  }
}

/* ========= ユーティリティ ========= */

function newId_(prefix) {
  return prefix + '_' + Math.random().toString(36).slice(2,10) + Date.now().toString(36).slice(-4);
}

function now_() {
  return new Date().toISOString();
}

function shuffle_(arr) {
  const a = arr.slice();
  for (let i=a.length-1;i>0;i--){
    const j = Math.floor(Math.random()*(i+1));
    [a[i],a[j]] = [a[j],a[i]];
  }
  return a;
}

function clone_(obj) {
  return JSON.parse(JSON.stringify(obj));
}

/* ========= カード定義 ========= */

function CARD_DB_() {
  return {
    // 召喚時効果カード
    JI:   { baseId:'JI',   name:'字の漢霊',   cost:2, atk:1, hp:2, type:'SUMMON_DRAW1' },
    KIN:  { baseId:'KIN',  name:'金の漢霊',   cost:2, atk:1, hp:2, type:'SUMMON_INK1' },
    ISHI: { baseId:'ISHI', name:'石の漢霊',   cost:3, atk:2, hp:2, type:'SUMMON_BUFF_SELF' },
    
    // 起動効果カード
    HI:   { baseId:'HI',   name:'火の漢霊',   cost:3, atk:2, hp:2, type:'ACT_FIRE' },
    MIZU: { baseId:'MIZU', name:'水の漢霊',   cost:3, atk:1, hp:3, type:'ACT_WATER' },
    
    // 永続効果カード
    YAMA: { baseId:'YAMA', name:'山の漢霊',   cost:2, atk:1, hp:2, type:'AURA_HP_PLUS1' },
    TSUCHI:{ baseId:'TSUCHI',name:'土の漢霊', cost:2, atk:1, hp:2, type:'AURA_COST_MINUS1' },
    
    // 破壊時効果カード
    TAMA: { baseId:'TAMA', name:'玉の漢霊',   cost:1, atk:1, hp:1, type:'DEATH_DRAW1' },
    CHIKARA:{ baseId:'CHIKARA',name:'力の漢霊',cost:2, atk:2, hp:1, type:'DEATH_FACE2' },
    
    // 基本カード（効果なし）
    HITO: { baseId:'HITO', name:'人の漢霊',   cost:1, atk:1, hp:1, type:'NORMAL' },
    KUCHI:{ baseId:'KUCHI',name:'口の漢霊',   cost:1, atk:2, hp:1, type:'NORMAL' },
    NICHI:{ baseId:'NICHI',name:'日の漢霊',   cost:4, atk:4, hp:3, type:'NORMAL' }
  };
}

function makeInstance_(baseId, owner) {
  const base = CARD_DB_()[baseId];
  if (!base) {
    throw new Error(`Unknown card baseId: ${baseId}`);
  }
  return {
    instId: newId_('U'),
    owner,
    baseId: base.baseId,
    name: base.name,
    cost: base.cost,
    atk: base.atk,
    maxHp: base.hp,
    hp: base.hp,
    type: base.type,
    summoningSickness: true,
    hasAttackedThisTurn: false,
    activatedUsedThisTurn: false
  };
}

/* ========= ゲームロジック ========= */

function buildRandomDeck_() {
  // 12種のカードからランダムで20枚構成
  const cardIds = Object.keys(CARD_DB_());
  const picks = [];
  while (picks.length < 20) {
    picks.push(cardIds[Math.floor(Math.random() * cardIds.length)]);
  }
  return shuffle_(picks);
}

function emptyPlayer_(name) {
  return {
    name,
    life: 10,
    ink: 0,
    deck: [],
    hand: [],
    field: [],
    grave: [],
    maxField: 5,
    convertedThisTurn: false
  };
}

function newGameState_(creatorName) {
  return {
    id: newId_('G'),
    createdAt: now_(),
    players: {
      A: emptyPlayer_(creatorName),
      B: null
    },
    seats: { A: null, B: null },
    currentPlayer: 'A',
    phase: 'LOBBY',
    turn: 0,
    winner: null,
    logs: [],
    lastUpdate: now_()
  };
}

function log_(state, msg) {
  state.logs.push({ t: now_(), msg });
  if (state.logs.length > 200) state.logs.shift();
}

function ensureStartIfReady_(state) {
  if (state.phase !== 'LOBBY') return;
  if (state.players.A && state.players.B) {
    // ゲーム開始準備
    state.players.A.deck = buildRandomDeck_();
    state.players.B.deck = buildRandomDeck_();
    
    // 初期手札配布
    for (let i = 0; i < 5; i++) {
      if (state.players.A.deck.length > 0) {
        const cardId = state.players.A.deck.pop();
        state.players.A.hand.push(makeInstance_(cardId, 'A'));
      }
      if (state.players.B.deck.length > 0) {
        const cardId = state.players.B.deck.pop();
        state.players.B.hand.push(makeInstance_(cardId, 'B'));
      }
    }
    
    state.turn = 1;
    state.currentPlayer = 'A';
    state.phase = 'START';
    log_(state, 'ゲーム開始！ 先攻はA');
    
    // 最初のターン処理
    startPhase_(state);
    state.phase = 'DRAW';
    drawPhase_(state);
    state.phase = 'MAIN';
    state.lastUpdate = now_();
  }
}

function countAura_(state, seat, type) {
  const p = state.players[seat];
  if (!p) return 0;
  return p.field.filter(u => u.type === type).length;
}

function effectiveMaxHp_(state, unit) {
  const yamaCount = countAura_(state, unit.owner, 'AURA_HP_PLUS1');
  return unit.maxHp + yamaCount;
}

function effectiveCurrentHp_(state, unit) {
  return unit.hp + countAura_(state, unit.owner, 'AURA_HP_PLUS1');
}

function summonCost_(state, seat, baseCost) {
  const minus = countAura_(state, seat, 'AURA_COST_MINUS1');
  return Math.max(0, baseCost - minus);
}

function drawN_(state, seat, n) {
  const p = state.players[seat];
  for (let i=0;i<n;i++){
    if (p.deck.length === 0) break;
    const baseId = p.deck.pop();
    p.hand.push(makeInstance_(baseId, seat));
  }
}

function startPhase_(state) {
  const cur = state.currentPlayer;
  const p = state.players[cur];
  p.ink += 3;
  p.convertedThisTurn = false;
  
  // ターン開始時のフラグリセット
  p.field.forEach(u => {
    u.summoningSickness = false;
    u.hasAttackedThisTurn = false;
    u.activatedUsedThisTurn = false;
  });
  log_(state, `${p.name} のターン開始（墨+3）`);
}

function drawPhase_(state) {
  const cur = state.currentPlayer;
  const p = state.players[cur];
  
  if (p.deck.length === 0) {
    const opp = cur === 'A' ? 'B' : 'A';
    state.winner = opp;
    log_(state, `${p.name} は山札切れ。${state.players[opp].name} の勝ち！`);
    return;
  }
  drawN_(state, cur, 1);
  log_(state, `${p.name} は1枚ドロー`);
}

function nextPhase_(state) {
  if (state.winner) return;
  const order = ['START','DRAW','MAIN','BATTLE','END'];
  const idx = order.indexOf(state.phase);
  if (idx === -1) return;
  
  if (order[idx] === 'MAIN') {
    state.phase = 'BATTLE';
    log_(state, 'バトルフェイズへ');
  } else if (order[idx] === 'BATTLE') {
    state.phase = 'END';
    log_(state, 'エンドフェイズへ');
  } else if (order[idx] === 'END') {
    // ターン終了処理
    const cur = state.currentPlayer;
    state.currentPlayer = cur === 'A' ? 'B' : 'A';
    state.turn += 1;
    state.phase = 'START';
    startPhase_(state);
    state.phase = 'DRAW';
    drawPhase_(state);
    if (!state.winner) state.phase = 'MAIN';
  }
  state.lastUpdate = now_();
  cleanupDeathsAndWinCheck_(state);
}

function cleanupDeathsAndWinCheck_(state) {
  // 破壊判定
  let changed = true;
  while (changed) {
    changed = false;
    ['A','B'].forEach(seat => {
      const p = state.players[seat];
      const keep = [];
      for (const u of p.field) {
        if (effectiveCurrentHp_(state, u) <= 0) {
          onDestroyed_(state, u);
          p.grave.push(u);
          log_(state, `${p.name} の ${u.name} が破壊された`);
          changed = true;
        } else {
          keep.push(u);
        }
      }
      p.field = keep;
    });
  }

  // 勝敗判定
  const A = state.players.A ? state.players.A.life : 0;
  const B = state.players.B ? state.players.B.life : 0;
  if (A <= 0 && B <= 0) {
    state.winner = 'DRAW';
    log_(state, '相打ち！ 引き分け');
  } else if (A <= 0) {
    state.winner = 'B';
    log_(state, `${state.players.B.name} の勝ち！`);
  } else if (B <= 0) {
    state.winner = 'A';
    log_(state, `${state.players.A.name} の勝ち！`);
  }
}

function onDestroyed_(state, unit) {
  const owner = unit.owner;
  const opp = owner === 'A' ? 'B' : 'A';
  if (unit.type === 'DEATH_DRAW1') {
    drawN_(state, owner, 1);
    log_(state, `${state.players[owner].name} は破壊時効果で1枚ドロー`);
  } else if (unit.type === 'DEATH_FACE2') {
    state.players[opp].life -= 2;
    log_(state, `${state.players[opp].name} に2ダメージ（破壊時効果）`);
  }
}

function requireActionAllowed_(state, token, mustSeatTurn=true) {
  const seat = seatByToken_(state, token);
  if (!seat) throw new Error('無効なトークンです');
  if (state.winner) throw new Error('ゲームは終了しています');
  if (mustSeatTurn && seat !== state.currentPlayer) throw new Error('相手のターンです');
  return seat;
}

function seatByToken_(state, token) {
  if (state.seats.A === token) return 'A';
  if (state.seats.B === token) return 'B';
  return null;
}

/* ========= 公開API ========= */

function createGame(playerName) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(5000);
    const state = newGameState_(playerName || 'プレイヤーA');
    const token = newId_('T');
    state.seats.A = token;
    saveState_(state);
    return {
      gameId: state.id,
      token,
      seat: 'A',
      state: publicStateFor_(state, token)
    };
  } catch (e) {
    throw new Error('ゲーム作成に失敗しました: ' + e.message);
  } finally {
    lock.releaseLock();
  }
}

function joinGame(gameId, playerName) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(5000);
    const state = loadState_(gameId);
    if (!state) throw new Error('ゲームが見つかりません');
    if (state.players.B && state.seats.B) {
      throw new Error('このゲームは満席です');
    }
    const token = newId_('T');
    state.players.B = emptyPlayer_(playerName || 'プレイヤーB');
    state.seats.B = token;
    log_(state, `${state.players.B.name} が参加しました`);
    ensureStartIfReady_(state);
    saveState_(state);
    return {
      gameId: state.id,
      token,
      seat: 'B',
      state: publicStateFor_(state, token)
    };
  } catch (e) {
    throw new Error('ゲーム参加に失敗しました: ' + e.message);
  } finally {
    lock.releaseLock();
  }
}

function getState(gameId, token) {
  try {
    const state = loadState_(gameId);
    if (!state) throw new Error('ゲームが見つかりません');
    return publicStateFor_(state, token);
  } catch (e) {
    throw new Error('状態取得に失敗しました: ' + e.message);
  }
}

function nextPhase(gameId, token) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(5000);
    const state = loadState_(gameId);
    if (!state) throw new Error('ゲームが見つかりません');
    const seat = requireActionAllowed_(state, token, true);
    nextPhase_(state);
    saveState_(state);
    return publicStateFor_(state, token);
  } catch (e) {
    throw new Error('フェーズ進行に失敗しました: ' + e.message);
  } finally {
    lock.releaseLock();
  }
}

function endTurn(gameId, token) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(5000);
    const state = loadState_(gameId);
    if (!state) throw new Error('ゲームが見つかりません');
    const seat = requireActionAllowed_(state, token, true);
    state.phase = 'END';
    nextPhase_(state);
    saveState_(state);
    return publicStateFor_(state, token);
  } catch (e) {
    throw new Error('ターン終了に失敗しました: ' + e.message);
  } finally {
    lock.releaseLock();
  }
}

function convertToInk(gameId, token, handInstId) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(5000);
    const state = loadState_(gameId);
    if (!state) throw new Error('ゲームが見つかりません');
    const seat = requireActionAllowed_(state, token, true);
    if (state.phase !== 'MAIN') throw new Error('メインフェイズでのみ実行できます');
    const p = state.players[seat];
    if (p.convertedThisTurn) throw new Error('このターンは既に墨へ変換しています');
    const idx = p.hand.findIndex(u => u.instId === handInstId);
    if (idx === -1) throw new Error('カードが見つかりません');
    const card = p.hand[idx];
    const gain = Math.floor(card.cost / 2);
    p.ink += gain;
    p.grave.push(card);
    p.hand.splice(idx,1);
    p.convertedThisTurn = true;
    log_(state, `${p.name} は手札を墨へ変換（+${gain}）`);
    saveState_(state);
    return publicStateFor_(state, token);
  } catch (e) {
    throw new Error('墨変換に失敗しました: ' + e.message);
  } finally {
    lock.releaseLock();
  }
}

function summon(gameId, token, handInstId) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(5000);
    const state = loadState_(gameId);
    if (!state) throw new Error('ゲームが見つかりません');
    const seat = requireActionAllowed_(state, token, true);
    if (state.phase !== 'MAIN') throw new Error('召喚はメインフェイズのみ');
    const p = state.players[seat];
    if (p.field.length >= p.maxField) throw new Error('場がいっぱいです');
    const idx = p.hand.findIndex(u => u.instId === handInstId);
    if (idx === -1) throw new Error('手札にありません');
    const card = p.hand[idx];
    const cost = summonCost_(state, seat, card.cost);
    if (p.ink < cost) throw new Error(`墨が足りません（必要:${cost}）`);
    
    p.ink -= cost;
    card.summoningSickness = true;
    card.hasAttackedThisTurn = false;
    card.activatedUsedThisTurn = false;
    p.field.push(card);
    p.hand.splice(idx,1);
    log_(state, `${p.name} が「${card.name}」を召喚（消費:${cost}）`);

    // 召喚時効果処理
    if (card.type === 'SUMMON_DRAW1') {
      drawN_(state, seat, 1);
      log_(state, `${p.name} は召喚時効果で1枚ドロー`);
    } else if (card.type === 'SUMMON_INK1') {
      p.ink += 1;
      log_(state, `${p.name} は召喚時効果で墨+1`);
    } else if (card.type === 'SUMMON_BUFF_SELF') {
      card.atk += 1;
      card.maxHp += 1;
      card.hp += 1;
      log_(state, `${p.name} の ${card.name} は+1/+1`);
    }

    cleanupDeathsAndWinCheck_(state);
    saveState_(state);
    return publicStateFor_(state, token);
  } catch (e) {
    throw new Error('召喚に失敗しました: ' + e.message);
  } finally {
    lock.releaseLock();
  }
}

function activate(gameId, token, fieldInstId, target) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(5000);
    const state = loadState_(gameId);
    if (!state) throw new Error('ゲームが見つかりません');
    const seat = requireActionAllowed_(state, token, true);
    if (state.phase !== 'MAIN') throw new Error('起動効果はメインフェイズのみ');
    const p = state.players[seat];
    const unit = p.field.find(u => u.instId === fieldInstId);
    if (!unit) throw new Error('自軍の場にありません');
    if (unit.activatedUsedThisTurn) throw new Error('このターンは既に使用しています');
    if (!(unit.type === 'ACT_FIRE' || unit.type === 'ACT_WATER')) throw new Error('起動効果を持ちません');
    if (p.ink < 1) throw new Error('墨が足りません（必要:1）');

    if (unit.type === 'ACT_FIRE') {
      p.ink -= 1;
      if (target.kind === 'player') {
        const opp = seat === 'A' ? 'B' : 'A';
        state.players[opp].life -= 1;
        log_(state, `${p.name} の「火」起動: 敵プレイヤーに1ダメージ`);
      } else if (target.kind === 'unit') {
        const oppP = state.players[target.seat];
        const tgt = oppP.field.find(u => u.instId === target.instId);
        if (!tgt) throw new Error('対象のユニットが見つかりません');
        tgt.hp -= 1;
        log_(state, `${p.name} の「火」起動: ユニットに1ダメージ`);
      }
      unit.activatedUsedThisTurn = true;
    } else if (unit.type === 'ACT_WATER') {
      p.ink -= 1;
      if (target.kind === 'player') {
        const healSeat = target.seat;
        state.players[healSeat].life += 1;
        log_(state, `${p.name} の「水」起動: プレイヤーを1回復`);
      } else if (target.kind === 'unit') {
        const tgtOwner = target.seat;
        const tgtP = state.players[tgtOwner];
        const tgt = tgtP.field.find(u => u.instId === target.instId);
        if (!tgt) throw new Error('対象のユニットが見つかりません');
        const effMax = effectiveMaxHp_(state, tgt);
        tgt.hp = Math.min(tgt.hp + 1, effMax);
        log_(state, `${p.name} の「水」起動: ユニットを1回復`);
      }
      unit.activatedUsedThisTurn = true;
    }

    cleanupDeathsAndWinCheck_(state);
    saveState_(state);
    return publicStateFor_(state, token);
  } catch (e) {
    throw new Error('起動効果に失敗しました: ' + e.message);
  } finally {
    lock.releaseLock();
  }
}

function attack(gameId, token, attackerInstId, target) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(5000);
    const state = loadState_(gameId);
    if (!state) throw new Error('ゲームが見つかりません');
    const seat = requireActionAllowed_(state, token, true);
    if (state.phase !== 'BATTLE') throw new Error('攻撃はバトルフェイズのみ');
    const p = state.players[seat];
    const opp = seat === 'A' ? 'B' : 'A';
    const meUnit = p.field.find(u => u.instId === attackerInstId);
    if (!meUnit) throw new Error('攻撃ユニットが見つかりません');
    if (meUnit.summoningSickness) throw new Error('召喚ターンは攻撃できません');
    if (meUnit.hasAttackedThisTurn) throw new Error('このターンは既に攻撃しました');

    if (target.kind === 'player') {
      state.players[opp].life -= meUnit.atk;
      log_(state, `${p.name} の ${meUnit.name} がプレイヤーを攻撃（${meUnit.atk}ダメージ）`);
    } else if (target.kind === 'unit') {
      const oppP = state.players[opp];
      const tgt = oppP.field.find(u => u.instId === target.instId);
      if (!tgt) throw new Error('対象ユニットが見つかりません');
      
      tgt.hp -= meUnit.atk;
      meUnit.hp -= tgt.atk;
      log_(state, `${p.name} の ${meUnit.name} が${state.players[opp].name}の${tgt.name}と交戦`);
    }

    meUnit.hasAttackedThisTurn = true;
    cleanupDeathsAndWinCheck_(state);
    saveState_(state);
    return publicStateFor_(state, token);
  } catch (e) {
    throw new Error('攻撃に失敗しました: ' + e.message);
  } finally {
    lock.releaseLock();
  }
}

function publicStateFor_(state, token) {
  const seat = seatByToken_(state, token);
  const me = seat || 'A';
  const opp = me === 'A' ? 'B' : 'A';
  const safe = {
    id: state.id,
    createdAt: state.createdAt,
    turn: state.turn,
    currentPlayer: state.currentPlayer,
    phase: state.phase,
    winner: state.winner,
    me: {
      seat: me,
      name: state.players[me] ? state.players[me].name : '',
      life: state.players[me] ? state.players[me].life : 0,
      ink: state.players[me] ? state.players[me].ink : 0,
      deckCount: state.players[me] ? state.players[me].deck.length : 0,
      hand: state.players[me] ? state.players[me].hand : [],
      field: state.players[me] ? state.players[me].field : [],
      graveCount: state.players[me] ? state.players[me].grave.length : 0,
      convertedThisTurn: state.players[me] ? state.players[me].convertedThisTurn : false
    },
    opp: {
      seat: opp,
      name: state.players[opp] ? state.players[opp].name : '',
      life: state.players[opp] ? state.players[opp].life : 0,
      ink: state.players[opp] ? state.players[opp].ink : 0,
      deckCount: state.players[opp] ? state.players[opp].deck.length : 0,
      handCount: state.players[opp] ? state.players[opp].hand.length : 0,
      field: state.players[opp] ? state.players[opp].field.map(u => {
        return {
          instId: u.instId,
          baseId: u.baseId,
          name: u.name,
          atk: u.atk,
          hp: effectiveCurrentHp_(state, u),
          maxHp: effectiveMaxHp_(state, u)
        };
      }): [],
      graveCount: state.players[opp] ? state.players[opp].grave.length : 0
    },
    logs: state.logs.slice(-30),
    lastUpdate: state.lastUpdate
  };
  
  // 自分フィールドの表示も効果込みHPに変換
  safe.me.field = safe.me.field.map(u => {
    return Object.assign({}, u, {
      hp: effectiveCurrentHp_(state, u),
      maxHp: effectiveMaxHp_(state, u)
    });
  });
  return safe;
}

/* ========= テスト・デバッグ用関数 ========= */

function testCreateAndJoin() {
  const res1 = createGame('テストA');
  console.log('Created game:', res1.gameId);
  
  const res2 = joinGame(res1.gameId, 'テストB');
  console.log('Joined game, phase:', res2.state.phase);
  
  return { gameId: res1.gameId, tokenA: res1.token, tokenB: res2.token };
}

function clearAllGames() {
  const sheet = getGamesSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, 3).clearContent();
  }
  console.log('All games cleared');
}
