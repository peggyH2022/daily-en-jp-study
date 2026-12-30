/** @OnlyCurrentDoc */

function getProfileMap_(sheet) {
  const data = sheet.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) map[data[i][0]] = { value: data[i][1], row: i + 1 };
  }
  return map;
}

function setProfileValue_(profileSheet, profile, key, value) {
  if (profile[key] && profile[key].row) {
    profileSheet.getRange(profile[key].row, 2).setValue(value);
    profile[key].value = value;
  } else {
    profileSheet.appendRow([key, value]);
    profile[key] = { value: value, row: profileSheet.getLastRow() };
  }
}

function getLevelConfig_(profile) {
  let target = 50;
  if (profile && profile['Level_Up_Target'] && profile['Level_Up_Target'].value !== '') {
    const parsed = Number(profile['Level_Up_Target'].value);
    if (!isNaN(parsed) && parsed >= 5) target = Math.floor(parsed);
  }
  let topicRotate = 7;
  if (profile && profile['Topic_Rotate_Count'] && profile['Topic_Rotate_Count'].value !== '') {
    const parsedT = Number(profile['Topic_Rotate_Count'].value);
    if (!isNaN(parsedT) && parsedT >= 1) topicRotate = Math.floor(parsedT);
  }
  let autoLevelEnabled = true;
  if (profile && profile['Auto_Level_Enabled'] && profile['Auto_Level_Enabled'].value !== '') {
    const raw = profile['Auto_Level_Enabled'].value;
    if (raw === false) {
      autoLevelEnabled = false;
    } else {
      const u = String(raw).trim().toUpperCase();
      if (u === 'FALSE' || u === 'NO' || u === 'OFF' || u === '0') autoLevelEnabled = false;
    }
  }
  return {
    target: target,
    topicRotate: topicRotate,
    wrongStreakLimit: 3,
    downgradeKeepProgress: Math.max(0, Math.round(target * 0.7)),
    autoLevelEnabled: autoLevelEnabled,
    ladders: {
      JP: ['N5', 'N4', 'N3', 'N2', 'N1'],
      EN: ['A1', 'A2', 'B1', 'B2', 'C1']
    }
  };
}

function normalizeLevel_(langKey, rawLevel, ladders) {
  const ladder = ladders[langKey] || [];
  const upper = String(rawLevel || '').trim().toUpperCase();
  for (let i = 0; i < ladder.length; i++) {
    if (upper === ladder[i]) return { code: ladder[i], index: i };
  }
  const rx = langKey === 'JP' ? /\b(N[1-5])\b/ : /\b([ABC][12])\b/;
  const m = upper.match(rx);
  if (m) {
    const idx = ladder.indexOf(m[1]);
    if (idx !== -1) return { code: m[1], index: idx };
  }
  return { code: String(rawLevel || '').trim(), index: -1 };
}

function getDifficultyStageHint_(langKey, rawLevel, progress, config) {
  const label = langKey === 'JP' ? '日文' : '英文';
  const target = config.target;
  const safeProgress = Math.max(0, Number(progress || 0));
  const info = normalizeLevel_(langKey, rawLevel, config.ladders);
  const ladder = config.ladders[langKey] || [];
  const nextLevel = (info.index >= 0 && info.index < ladder.length - 1) ? ladder[info.index + 1] : '';
  const ratio = target > 0 ? (safeProgress / target) : 0;

  if (ratio < 0.32) {
    return label + '目前在 ' + info.code + ' 適應期（' + safeProgress + '/' + target + '），請以基礎高頻核心句型與簡潔短句為主，建立穩定語感。';
  }
  if (ratio < 0.72) {
    return label + '目前在 ' + info.code + ' 穩定期（' + safeProgress + '/' + target + '），請使用標準複合句並適度加入常見口語或禮貌變化。';
  }
  return label + '目前在 ' + info.code + ' 衝刺銜接期（' + safeProgress + '/' + target + '），請使用進階自然表達' +
    (nextLevel ? ('，並自然融入少量 ' + nextLevel + ' 常見詞彙或句型作為升級預熱') : '') + '。';
}

function updateLanguageProgression_(profileSheet, profile, langKey, isCorrect, config) {
  const levelKey = langKey + '_Level';
  const progressKey = langKey + '_Progress';
  const wrongKey = langKey + '_Wrong_Streak';
  const langLabel = langKey === 'JP' ? '日文' : '英文';

  const rawLevel = (profile[levelKey] && profile[levelKey].value !== undefined) ? profile[levelKey].value : '';
  const info = normalizeLevel_(langKey, rawLevel, config.ladders);
  const ladder = config.ladders[langKey] || [];

  let progress = (profile[progressKey] && profile[progressKey].value !== '')
    ? (Number(profile[progressKey].value) || 0) : 0;
  let wrongStreak = (profile[wrongKey] && profile[wrongKey].value !== '')
    ? (Number(profile[wrongKey].value) || 0) : 0;

  if (isCorrect) {
    wrongStreak = 0;
    progress += 1;
    if (config.autoLevelEnabled && info.index >= 0 && progress >= config.target) {
      if (info.index < ladder.length - 1) {
        const nextLevel = ladder[info.index + 1];
        setProfileValue_(profileSheet, profile, levelKey, nextLevel);
        setProfileValue_(profileSheet, profile, progressKey, 0);
        setProfileValue_(profileSheet, profile, wrongKey, 0);
        return {
          type: 'ok',
          message: langLabel + '已於 ' + info.code + ' 累積答對 ' + config.target + ' 句，恭喜自動升級為 ' + nextLevel + '！'
        };
      }
      setProfileValue_(profileSheet, profile, progressKey, progress);
      setProfileValue_(profileSheet, profile, wrongKey, 0);
      if (progress === config.target) {
        return {
          type: 'ok',
          message: langLabel + '已於最高階 ' + info.code + ' 累積答對 ' + config.target + ' 句，太厲害了！'
        };
      }
      return null;
    }
    setProfileValue_(profileSheet, profile, progressKey, progress);
    setProfileValue_(profileSheet, profile, wrongKey, 0);
    return null;
  }

  wrongStreak += 1;
  if (config.autoLevelEnabled && info.index > 0 && wrongStreak >= config.wrongStreakLimit) {
    const prevLevel = ladder[info.index - 1];
    const keptProgress = config.downgradeKeepProgress;
    setProfileValue_(profileSheet, profile, levelKey, prevLevel);
    setProfileValue_(profileSheet, profile, progressKey, keptProgress);
    setProfileValue_(profileSheet, profile, wrongKey, 0);
    return {
      type: 'bad',
      message: '系統偵測' + langLabel + '近期連續 ' + config.wrongStreakLimit + ' 題較吃力，已先為您調回 ' + prevLevel + ' 衝刺期（' + keptProgress + '/' + config.target + '）暖身，再答對 ' + (config.target - keptProgress) + ' 句即可再次挑戰升級。'
    };
  }
  if (wrongStreak >= config.wrongStreakLimit && info.index <= 0) {
    wrongStreak = 0;
  }
  setProfileValue_(profileSheet, profile, progressKey, progress);
  setProfileValue_(profileSheet, profile, wrongKey, wrongStreak);
  return null;
}

function updateTopicRotation_(ss, profileSheet, profile, manualNewTopic, config) {
  if (manualNewTopic) {
    setProfileValue_(profileSheet, profile, 'Current_Topic', manualNewTopic);
    setProfileValue_(profileSheet, profile, 'Topic_Progress', 0);
    return {
      type: 'ok',
      message: '已將明天的主題切換為：' + manualNewTopic + '（新領域進度 0/' + config.topicRotate + '）'
    };
  }

  let topicProgress = (profile['Topic_Progress'] && profile['Topic_Progress'].value !== '')
    ? (Number(profile['Topic_Progress'].value) || 0) : 0;
  topicProgress += 1;

  if (topicProgress >= config.topicRotate) {
    const topicsSheet = ss.getSheetByName('Topics');
    const topicList = [];
    if (topicsSheet) {
      const topicsData = topicsSheet.getDataRange().getValues();
      for (let i = 1; i < topicsData.length; i++) {
        if (topicsData[i][1]) topicList.push(String(topicsData[i][1]).trim());
      }
    }
    if (topicList.length > 1) {
      const currentTopic = (profile['Current_Topic'] && profile['Current_Topic'].value)
        ? String(profile['Current_Topic'].value).trim() : '';
      const curIdx = topicList.indexOf(currentTopic);
      const nextIdx = (curIdx === -1) ? 0 : ((curIdx + 1) % topicList.length);
      const nextTopic = topicList[nextIdx];
      setProfileValue_(profileSheet, profile, 'Current_Topic', nextTopic);
      setProfileValue_(profileSheet, profile, 'Topic_Progress', 0);
      return {
        type: 'ok',
        message: '目前領域已學滿 ' + config.topicRotate + ' 句！明天將自動切換至下一個領域：「' + nextTopic + '」'
      };
    }
  }

  setProfileValue_(profileSheet, profile, 'Topic_Progress', topicProgress);
  return null;
}

function getWebAppToken_() {
  const props = PropertiesService.getScriptProperties();
  let token = props.getProperty('WEB_APP_TOKEN');
  if (!token) {
    token = Utilities.getUuid().replace(/-/g, '');
    props.setProperty('WEB_APP_TOKEN', token);
  }
  return token;
}

function getWebAppBaseUrl_() {
  return PropertiesService.getScriptProperties().getProperty('WEB_APP_URL')
    || ScriptApp.getService().getUrl()
    || '';
}

function parseCentralTierValue_(rawVal) {
  const s = String(rawVal || '').trim().toUpperCase();
  if (s === 'FREE' || s === 'PRO' || s === 'AUTO') return s;
  return '';
}

function parseCentralBoolValue_(rawVal) {
  if (rawVal === true) return true;
  if (rawVal === false) return false;
  const s = String(rawVal === null || rawVal === undefined ? '' : rawVal).trim().toLowerCase();
  if (s === 'true' || s === '1' || s === 'yes' || s === 'on') return true;
  if (s === 'false' || s === '0' || s === 'no' || s === 'off') return false;
  return null;
}

function resolveCentralTierPayload_(payload, projectKey) {
  if (!payload || typeof payload !== 'object') return null;
  const globalCfg = (payload.global && typeof payload.global === 'object') ? payload.global : {};
  const projects = (payload.projects && typeof payload.projects === 'object') ? payload.projects : {};
  const projCfg = (projects[projectKey] && typeof projects[projectKey] === 'object') ? projects[projectKey] : {};

  let resolvedMode = '';
  const projModeRaw = String(projCfg.tier_mode || '').trim().toUpperCase();
  if (projModeRaw && projModeRaw !== 'INHERIT') {
    resolvedMode = parseCentralTierValue_(projModeRaw) || 'FREE';
  } else {
    const globalModeRaw = String(globalCfg.tier_mode || '').trim().toUpperCase();
    resolvedMode = parseCentralTierValue_(globalModeRaw) || 'FREE';
  }

  let resolvedFallback = false;
  const projFbRaw = projCfg.use_paid_fallback;
  const projFbUpper = String(projFbRaw === null || projFbRaw === undefined ? '' : projFbRaw).trim().toUpperCase();
  if (projFbUpper && projFbUpper !== 'INHERIT') {
    const parsedProjFb = parseCentralBoolValue_(projFbRaw);
    resolvedFallback = (parsedProjFb === true);
  } else {
    const parsedGlobalFb = parseCentralBoolValue_(globalCfg.use_paid_fallback);
    resolvedFallback = (parsedGlobalFb === true);
  }

  return {
    tierMode: resolvedMode,
    usePaidFallback: resolvedFallback
  };
}

function fetchCentralTierConfig_(projectKey) {
  let props = null;
  try {
    props = PropertiesService.getScriptProperties();
  } catch (e) {
    return null;
  }
  const url = String(props.getProperty('TIER_CONFIG_URL') || '').trim();
  if (!url) return null;
  if (url.toLowerCase().indexOf('https://') !== 0) {
    Logger.log('[CentralConfig] TIER_CONFIG_URL 非 https://，為安全起見忽略並退回本地設定。');
    return null;
  }

  const cacheKey = 'CENTRAL_TIER_CONFIG_CACHE_V1';
  try {
    const cached = CacheService.getScriptCache().get(cacheKey);
    if (cached) {
      const parsedCache = JSON.parse(cached);
      if (parsedCache && parsedCache.tierMode) {
        return parsedCache;
      }
    }
  } catch (e) {
    // 忽略快取異常
  }

  const token = String(props.getProperty('TIER_CONFIG_TOKEN') || '').trim();
  const headers = {
    'User-Agent': 'personal-tools-tier-config'
  };
  if (url.toLowerCase().indexOf('https://api.github.com/') === 0) {
    headers['Accept'] = 'application/vnd.github.raw+json';
    headers['X-GitHub-Api-Version'] = '2022-11-28';
  }
  if (token) {
    headers['Authorization'] = 'Bearer ' + token;
  }

  try {
    const res = UrlFetchApp.fetch(url, {
      method: 'get',
      headers: headers,
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    if (code !== 200) {
      Logger.log('[CentralConfig] 讀取中央設定失敗（HTTP ' + code + '），退回本地設定。');
      return null;
    }
    let payload = JSON.parse(res.getContentText());
    if (payload && payload.encoding === 'base64' && typeof payload.content === 'string') {
      const decoded = Utilities.newBlob(
        Utilities.base64Decode(payload.content.replace(/\s+/g, ''))
      ).getDataAsString('UTF-8');
      payload = JSON.parse(decoded);
    }
    const resolved = resolveCentralTierPayload_(payload, projectKey);
    if (!resolved) {
      Logger.log('[CentralConfig] 中央設定格式無效，退回本地設定。');
      return null;
    }
    try {
      CacheService.getScriptCache().put(cacheKey, JSON.stringify(resolved), 300);
    } catch (cacheErr) {
      // 忽略快取寫入異常
    }
    return resolved;
  } catch (err) {
    Logger.log('[CentralConfig] 讀取中央設定異常，退回本地設定：' + maskApiKeyUrl_(err.message || err, [token]));
    return null;
  }
}

function getTierMode_(profileMap) {
  const centralCfg = fetchCentralTierConfig_('daily-en-jp-study');
  if (centralCfg && centralCfg.tierMode) {
    return centralCfg.tierMode;
  }
  let raw = '';
  try {
    if (profileMap && profileMap['TIER_MODE'] && profileMap['TIER_MODE'].value) {
      raw = String(profileMap['TIER_MODE'].value);
    } else {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      if (ss) {
        const profileSheet = ss.getSheetByName('User_Profile');
        if (profileSheet) {
          const pMap = getProfileMap_(profileSheet);
          if (pMap['TIER_MODE'] && pMap['TIER_MODE'].value) {
            raw = String(pMap['TIER_MODE'].value);
          }
        }
      }
    }
  } catch (e) {
    raw = '';
  }
  if (!raw) {
    raw = String(PropertiesService.getScriptProperties().getProperty('TIER_MODE') || '');
  }
  const mode = raw.trim().toUpperCase();
  if (mode === 'PRO' || mode === 'FREE' || mode === 'AUTO') {
    return mode;
  }
  return 'AUTO';
}

function escapeHtml_(text) {
  return String(text || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function escapeHtmlWithBr_(text) {
  return escapeHtml_(text).replace(/\r?\n/g, '<br>');
}

function validateQuizItem_(item, label) {
  if (!item || typeof item !== 'object') return label + ' 缺少題目物件';
  if (!String(item.question || '').trim()) return label + ' 缺少題幹 question';
  if (!Array.isArray(item.options) || item.options.length < 2) return label + ' 選項不足 2 個';
  const ans = String(item.answer || '').trim().charAt(0).toUpperCase();
  if (ans !== 'A' && ans !== 'B' && ans !== 'C' && ans !== 'D') return label + ' 答案格式不合法';
  return '';
}

function validateLessonSchema_(lesson) {
  if (!lesson || typeof lesson !== 'object') return '回傳非 JSON 物件';
  if (!String(lesson.jp_sentence || '').trim()) return '缺少 jp_sentence';
  if (!String(lesson.en_sentence || '').trim()) return '缺少 en_sentence';
  const q1Err = validateQuizItem_(lesson.quiz_1_jp, 'quiz_1_jp');
  if (q1Err) return q1Err;
  const q2Err = validateQuizItem_(lesson.quiz_2_en, 'quiz_2_en');
  if (q2Err) return q2Err;
  return '';
}

function sortModelsByTier_(modelNames, tierMode) {
  const mode = tierMode || 'AUTO';
  const list = [];
  for (let i = 0; i < modelNames.length; i++) {
    const mName = String(modelNames[i] || '');
    if (mName.toLowerCase().indexOf('customtools') === -1) {
      list.push(mName);
    }
  }
  const score = function(name) {
    const lower = String(name || '').toLowerCase();
    let s = 0;
    if (mode === 'FREE') {
      if (lower.indexOf('flash') !== -1) s += 100;
      if (lower.indexOf('pro') !== -1) s -= 100;
    } else {
      if (lower.indexOf('pro') !== -1) s += 100;
      if (lower.indexOf('flash') !== -1) s += 50;
    }
    if (lower.indexOf('lite') !== -1) s -= 10;
    if (lower.indexOf('preview') !== -1 || lower.indexOf('exp') !== -1) s -= 20;
    const verMatch = lower.match(/gemini-(\d+(?:\.\d+)?)/);
    if (verMatch) s += parseFloat(verMatch[1]) * 5;
    return s;
  };
  list.sort(function(a, b) { return score(b) - score(a); });
  return list;
}

function maskApiKeyUrl_(text, secretKeys) {
  let out = String(text || '');
  out = out.replace(/([?&]key=)[^&\s'"\x60]+/gi, '$1***');
  if (Array.isArray(secretKeys)) {
    for (let i = 0; i < secretKeys.length; i++) {
      const k = String(secretKeys[i] || '').trim();
      if (k && k.length >= 8) {
        out = out.split(k).join('***');
      }
    }
  }
  return out;
}

function getGeminiConfig_() {
  const props = PropertiesService.getScriptProperties();
  const explicitFree = String(props.getProperty('GEMINI_API_KEY_FREE') || '').trim();
  const legacyKey = String(props.getProperty('GEMINI_API_KEY') || '').trim();
  const freeKey = explicitFree || legacyKey;
  const paidKey = String(props.getProperty('GEMINI_API_KEY_PAID') || '').trim();
  const rawFallback = String(props.getProperty('USE_PAID_FALLBACK') || '').trim().toLowerCase();
  const localUsePaidFallback = (rawFallback === 'true' || rawFallback === '1' || rawFallback === 'yes' || rawFallback === 'on');
  const centralCfg = fetchCentralTierConfig_('daily-en-jp-study');
  const usePaidFallback = (centralCfg && typeof centralCfg.usePaidFallback === 'boolean')
    ? centralCfg.usePaidFallback
    : localUsePaidFallback;
  const hasDistinctPaidKey = Boolean(paidKey && paidKey !== freeKey);
  return {
    freeKey: freeKey,
    paidKey: paidKey,
    usePaidFallback: usePaidFallback,
    hasDistinctPaidKey: hasDistinctPaidKey,
    secrets: [freeKey, paidKey]
  };
}

function shouldPreferPaidForTask_(tierMode, taskOptions) {
  if (tierMode === 'FREE') return false;
  if (tierMode === 'PRO') return true;
  return Boolean(taskOptions && (taskOptions.requirePro === true || taskOptions.requireSearch === true));
}

function getModelCacheKey_(keyScope) {
  return (String(keyScope || 'FREE').toUpperCase() === 'PAID')
    ? 'ACTIVE_GEMINI_MODELS_PAID_V3'
    : 'ACTIVE_GEMINI_MODELS_FREE_V3';
}

function getAvailableModels_(apiKey, forceRefresh = false, tierMode = null, keyScope = 'FREE') {
  const scopeTag = (String(keyScope || 'FREE').toUpperCase() === 'PAID') ? 'PAID' : 'FREE';
  const mode = tierMode || ((scopeTag === 'PAID') ? 'PRO' : 'FREE');
  const cacheKey = getModelCacheKey_(scopeTag);
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const cached = cache.get(cacheKey);
    if (cached) {
      return sortModelsByTier_(JSON.parse(cached), mode);
    }
  }

  const listUrl = 'https://generativelanguage.googleapis.com/v1beta/models?key=' + encodeURIComponent(apiKey);
  let res;
  try {
    res = UrlFetchApp.fetch(listUrl, { muteHttpExceptions: true });
  } catch (fetchErr) {
    throw new Error('取得可用模型清單失敗：' + maskApiKeyUrl_(fetchErr && fetchErr.message ? fetchErr.message : fetchErr, [apiKey]));
  }
  const code = res.getResponseCode();
  const rawText = res.getContentText();
  let data = {};
  try {
    data = JSON.parse(rawText);
  } catch (parseErr) {
    data = {};
  }
  if (code !== 200 || !data.models) {
    const errText = data.error && data.error.message ? data.error.message : rawText.slice(0, 250);
    throw new Error('無法取得可用模型清單（HTTP ' + code + '）：' + maskApiKeyUrl_(errText, [apiKey]));
  }

  const modelList = [];
  for (let i = 0; i < data.models.length; i++) {
    const m = data.models[i];
    const name = String(m.name || '').toLowerCase();
    const methods = m.supportedGenerationMethods || [];
    const verMatch = name.match(/gemini-(\d+(?:\.\d+)?)/);
    const version = verMatch ? parseFloat(verMatch[1]) : 0;
    const isEligible = version >= 3 &&
      name.indexOf('embedding') === -1 && name.indexOf('image') === -1 &&
      name.indexOf('audio') === -1 && name.indexOf('tts') === -1 &&
      name.indexOf('live') === -1 && name.indexOf('vision') === -1 &&
      name.indexOf('customtools') === -1 &&
      methods.indexOf('generateContent') !== -1;
    if (isEligible) {
      modelList.push(String(m.name).replace('models/', ''));
    }
  }

  if (modelList.length === 0) throw new Error('找不到可用的 Gemini 3+ 文字生成模型（' + scopeTag + '）');

  cache.put(cacheKey, JSON.stringify(modelList), 21600);
  return sortModelsByTier_(modelList, mode);
}

function callGeminiWithKey_(apiKey, keyScope, sortMode, prompt, expectJson, maxModelsLimit, allowBackoff, secretKeys, validator) {
  const scopeTag = (String(keyScope || 'FREE').toUpperCase() === 'PAID') ? 'PAID' : 'FREE';
  const cacheKey = getModelCacheKey_(scopeTag);
  const errors = [];
  let saw429Or503 = false;

  let models = [];
  try {
    models = getAvailableModels_(apiKey, false, sortMode, scopeTag);
  } catch (listErr) {
    const safeListMsg = maskApiKeyUrl_(listErr && listErr.message ? listErr.message : listErr, secretKeys);
    if (/HTTP\s*(429|503)|\b429\b|\b503\b/.test(safeListMsg)) {
      saw429Or503 = true;
    }
    Logger.log('[Gemini][' + scopeTag + '] ' + safeListMsg);
    errors.push('[' + scopeTag + ':list] ' + safeListMsg);
    return { ok: false, data: null, errors: errors, saw429Or503: saw429Or503 };
  }

  const backoffMs = allowBackoff ? [5000, 12000] : [];
  const maxModels = Math.min(models.length, maxModelsLimit);

  const previewModels = [];
  for (let p = 0; p < maxModels; p++) {
    previewModels.push(models[p]);
  }
  Logger.log('[Gemini][' + scopeTag + '] 候選模型順序（排序=' + sortMode + '）：' + previewModels.join(' -> '));

  for (let i = 0; i < maxModels; i++) {
    const model = models[i];
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent?key=' + encodeURIComponent(apiKey);
    const payload = {
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: expectJson ? { responseMimeType: 'application/json' } : {}
    };

    for (let attempt = 0; attempt <= backoffMs.length; attempt++) {
      Logger.log('[Gemini][' + scopeTag + '] 嘗試模型 (' + (i + 1) + '/' + maxModels + ')：' + model + '（第 ' + (attempt + 1) + ' 次）');
      let res;
      try {
        res = UrlFetchApp.fetch(url, {
          method: 'post',
          contentType: 'application/json',
          payload: JSON.stringify(payload),
          muteHttpExceptions: true
        });
      } catch (fetchErr) {
        const safeFetchErr = maskApiKeyUrl_(fetchErr && fetchErr.message ? fetchErr.message : fetchErr, secretKeys);
        Logger.log('[Gemini][' + scopeTag + '] 模型 ' + model + ' 連線例外：' + safeFetchErr);
        errors.push('[' + scopeTag + ':' + model + '] ' + safeFetchErr);
        break;
      }

      const code = res.getResponseCode();
      Logger.log('[Gemini][' + scopeTag + '] 模型 ' + model + ' 回應 HTTP ' + code);
      if (code === 429 || code === 503) {
        saw429Or503 = true;
      }

      const rawText = res.getContentText();
      let json = {};
      try {
        json = JSON.parse(rawText);
      } catch (e) {
        json = {};
      }

      if (code === 200 && json.candidates && json.candidates[0]) {
        const text = json.candidates[0].content.parts[0].text;
        if (!expectJson) return { ok: true, data: text, errors: errors, saw429Or503: saw429Or503 };
        let parsedJson;
        try {
          parsedJson = JSON.parse(text);
        } catch (parseErr) {
          Logger.log('[Gemini][' + scopeTag + '] 模型 ' + model + ' JSON 解析失敗，切換備援模型：' + parseErr.message);
          errors.push('[' + scopeTag + ':' + model + '] JSON 解析失敗：' + parseErr.message);
          break;
        }
        if (typeof validator === 'function') {
          const schemaErr = validator(parsedJson);
          if (schemaErr) {
            Logger.log('[Gemini][' + scopeTag + '] 模型 ' + model + ' 回傳欄位不完整，切換備援模型：' + schemaErr);
            errors.push('[' + scopeTag + ':' + model + '] 欄位驗證失敗：' + schemaErr);
            break;
          }
        }
        return { ok: true, data: parsedJson, errors: errors, saw429Or503: saw429Or503 };
      }

      const rawErrMsg = json.error ? json.error.message : ('HTTP ' + code);
      const errMsg = maskApiKeyUrl_(rawErrMsg, secretKeys);
      if (code === 400 && errMsg.toLowerCase().indexOf('api key') !== -1) {
        Logger.log('[Gemini][' + scopeTag + '] 金鑰無效（HTTP 400）：' + errMsg);
        errors.push('[' + scopeTag + ':' + model + '] ' + errMsg);
        return { ok: false, data: null, errors: errors, saw429Or503: saw429Or503, invalidKey: true };
      }

      const isTierLimit = (code === 402 || code === 403 ||
        (code === 429 && /billing|limit:\s*0|not enabled/i.test(errMsg)));
      if (isTierLimit) {
        const cleanErr = String(errMsg || '').replace(/\s+/g, ' ').slice(0, 250);
        Logger.log('[Gemini][' + scopeTag + '] 模型 ' + model + ' 權限或帳單額度受限（HTTP ' + code + '），立即切換備援模型。原因：' + cleanErr);
        errors.push('[' + scopeTag + ':' + model + '] ' + errMsg);
        break;
      }

      const isTransientCode = (code === 429 || code === 500 || code === 502 || code === 503 || code === 504);
      if (isTransientCode && attempt < backoffMs.length) {
        Logger.log('[Gemini][' + scopeTag + '] 模型 ' + model + ' 遇暫時性錯誤（HTTP ' + code + '），等待 ' + (backoffMs[attempt] / 1000) + ' 秒後重試...');
        Utilities.sleep(backoffMs[attempt]);
        continue;
      }

      Logger.log('[Gemini][' + scopeTag + '] 模型 ' + model + ' 失敗，順延切換下一個備援模型：' + errMsg);
      errors.push('[' + scopeTag + ':' + model + '] ' + errMsg);
      break;
    }
    if (i < maxModels - 1) {
      Utilities.sleep(1500);
    }
  }

  CacheService.getScriptCache().remove(cacheKey);
  return { ok: false, data: null, errors: errors, saw429Or503: saw429Or503 };
}

function callGemini_(prompt, expectJson = true, profileMap = null, taskOptions = null) {
  const cfg = getGeminiConfig_();
  if (!cfg.freeKey && !cfg.paidKey) {
    throw new Error('請先在「專案設定 > 指令碼屬性」新增 GEMINI_API_KEY_FREE（亦向下相容舊鍵 GEMINI_API_KEY）');
  }

  const tierMode = getTierMode_(profileMap);
  const preferPaid = shouldPreferPaidForTask_(tierMode, taskOptions);
  const validator = (taskOptions && typeof taskOptions.validator === 'function') ? taskOptions.validator : null;
  const allErrors = [];
  let paidAlreadyTried = false;

  if (preferPaid && cfg.paidKey) {
    Logger.log('[Gemini] 任務判定優先使用付費金鑰（TIER_MODE=' + tierMode + '）');
    paidAlreadyTried = true;
    const paidRes = callGeminiWithKey_(cfg.paidKey, 'PAID', 'PRO', prompt, expectJson, 2, false, cfg.secrets, validator);
    if (paidRes.ok) return paidRes.data;
    for (let pe = 0; pe < paidRes.errors.length; pe++) {
      allErrors.push(paidRes.errors[pe]);
    }
    if (cfg.freeKey) {
      Logger.log('[Gemini] 付費金鑰無法完成任務，無縫退回免費金鑰流程。');
    }
  }

  if (cfg.freeKey) {
    Logger.log('[Gemini] 啟動免費金鑰動態輪巡（TIER_MODE=' + tierMode + '）');
    const freeRes = callGeminiWithKey_(cfg.freeKey, 'FREE', 'FREE', prompt, expectJson, 5, true, cfg.secrets, validator);
    if (freeRes.ok) return freeRes.data;
    for (let fe = 0; fe < freeRes.errors.length; fe++) {
      allErrors.push(freeRes.errors[fe]);
    }

    if (tierMode !== 'FREE' && !paidAlreadyTried && freeRes.saw429Or503 && cfg.usePaidFallback && cfg.hasDistinctPaidKey) {
      Logger.log('[Gemini] 免費金鑰遇 HTTP 429/503 且 USE_PAID_FALLBACK=true，改用付費金鑰動態挑模型重試最多 1 次。');
      const fbRes = callGeminiWithKey_(cfg.paidKey, 'PAID', 'PRO', prompt, expectJson, 1, false, cfg.secrets, validator);
      if (fbRes.ok) return fbRes.data;
      for (let fbe = 0; fbe < fbRes.errors.length; fbe++) {
        allErrors.push(fbRes.errors[fbe]);
      }
    }
  } else {
    allErrors.push('尚未設定免費金鑰 GEMINI_API_KEY_FREE，無法退回免費備援流程');
  }

  throw new Error(maskApiKeyUrl_('所有可用 Gemini 模型皆暫時無法使用：\n' + allErrors.join('\n'), cfg.secrets));
}

function md5Hex_(text) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(text || ''), Utilities.Charset.UTF_8);
  let hex = '';
  for (let i = 0; i < bytes.length; i++) {
    const val = (bytes[i] < 0) ? (bytes[i] + 256) : bytes[i];
    const part = val.toString(16);
    hex += (part.length === 1 ? '0' : '') + part;
  }
  return hex;
}

function isCloudTtsEnabled_(profileMap) {
  if (getTierMode_(profileMap) === 'FREE') return false;
  const ttsKey = PropertiesService.getScriptProperties().getProperty('CLOUD_TTS_API_KEY');
  return Boolean(ttsKey && String(ttsKey).trim());
}

function synthesizeSpeech_(text, lang, speedMode, profileMap) {
  const tierMode = getTierMode_(profileMap);
  if (tierMode === 'FREE') {
    return { fallback: true, reason: 'FREE_MODE' };
  }
  const ttsKey = String(PropertiesService.getScriptProperties().getProperty('CLOUD_TTS_API_KEY') || '').trim();
  if (!ttsKey) {
    return { fallback: true, reason: 'NO_TTS_KEY' };
  }

  const safeLang = (lang === 'ja-JP' || lang === 'en-US') ? lang : '';
  if (!safeLang) {
    return { fallback: true, reason: 'UNSUPPORTED_LANG' };
  }

  const cleanText = safeLang === 'ja-JP' ? stripFurigana_(text) : String(text || '').trim();
  if (!cleanText || cleanText.length > 300) {
    return { fallback: true, reason: 'INVALID_TEXT_LENGTH' };
  }

  const isSlow = (speedMode === 'slow');
  let voiceName = 'en-US-Neural2-F';
  let speakingRate = isSlow ? 0.7 : 0.95;
  if (safeLang === 'ja-JP') {
    voiceName = 'ja-JP-Neural2-B';
    speakingRate = isSlow ? 0.6 : 1.0;
  }

  const cache = CacheService.getScriptCache();
  const cacheKey = 'TTS_V1_' + md5Hex_(safeLang + '|' + speakingRate + '|' + cleanText);
  const cachedAudio = cache.get(cacheKey);
  if (cachedAudio) {
    return { fallback: false, audioContent: cachedAudio, mimeType: 'audio/mpeg', source: 'cloud-tts-cache' };
  }

  const ttsUrl = 'https://texttospeech.googleapis.com/v1/text:synthesize?key=' + encodeURIComponent(ttsKey);
  const payload = {
    input: { text: cleanText },
    voice: { languageCode: safeLang, name: voiceName },
    audioConfig: {
      audioEncoding: 'MP3',
      speakingRate: speakingRate
    }
  };

  try {
    const res = UrlFetchApp.fetch(ttsUrl, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    const rawText = res.getContentText();
    if (code === 200) {
      const json = JSON.parse(rawText);
      if (json && json.audioContent) {
        if (json.audioContent.length < 95000) {
          cache.put(cacheKey, json.audioContent, 21600);
        }
        return { fallback: false, audioContent: json.audioContent, mimeType: 'audio/mpeg', source: 'cloud-tts' };
      }
    }
    Logger.log('[TTS] Cloud TTS 呼叫失敗（HTTP ' + code + '），自動降級瀏覽器語音：' + maskApiKeyUrl_(rawText.slice(0, 200), [ttsKey]));
    return { fallback: true, reason: 'HTTP_' + code };
  } catch (err) {
    Logger.log('[TTS] Cloud TTS 發生例外，自動降級瀏覽器語音：' + maskApiKeyUrl_(err && err.message ? err.message : err, [ttsKey]));
    return { fallback: true, reason: 'EXCEPTION' };
  }
}

function synthesizeSpeech(token, text, lang, speedMode) {
  if (!token || token !== getWebAppToken_()) {
    throw new Error('驗證失敗');
  }
  return synthesizeSpeech_(text, lang, speedMode, null);
}

// 測試用：檢查 TIER_MODE 與 Cloud TTS 連線／降級狀態（不寫入任何工作表）
function testTtsConnection() {
  const mode = getTierMode_(null);
  const enabled = isCloudTtsEnabled_(null);
  Logger.log('[TTS Test] TIER_MODE=' + mode + '，Cloud TTS 啟用狀態=' + enabled);
  const resNormal = synthesizeSpeech_('駅(えき)まで歩(ある)きます', 'ja-JP', 'normal', null);
  const resSlow = synthesizeSpeech_('駅(えき)まで歩(ある)きます', 'ja-JP', 'slow', null);
  Logger.log('[TTS Test] 日語正常結果：fallback=' + resNormal.fallback + '，source/reason=' + (resNormal.source || resNormal.reason));
  Logger.log('[TTS Test] 日語慢速結果：fallback=' + resSlow.fallback + '，source/reason=' + (resSlow.source || resSlow.reason));
}


function isTransientError_(err) {
  const msg = String(err && err.message ? err.message : err).toLowerCase();
  return /429|500|502|503|504|overloaded|high demand|temporarily|server error|timeout|timed out|service invoked too many times|rate limit/.test(msg);
}

function clearOneTimeRetryTriggers_(handlerName) {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === handlerName) {
      ScriptApp.deleteTrigger(t);
    }
  });
}

function scheduleTransientRetry_(handlerName, delayMinutes = 15) {
  const props = PropertiesService.getScriptProperties();
  const key = `RETRY_DATE_${handlerName}`;
  const todayStr = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');

  if (props.getProperty(key) === todayStr) {
    Logger.log(`[AutoRetry] 今日已排程或補跑過 ${handlerName}，不再重複排程。`);
    return false;
  }

  clearOneTimeRetryTriggers_(handlerName);
  ScriptApp.newTrigger(handlerName)
    .timeBased()
    .after(delayMinutes * 60 * 1000)
    .create();
  props.setProperty(key, todayStr);
  Logger.log(`[AutoRetry] 已排程 ${delayMinutes} 分鐘後自動補跑 ${handlerName}。`);
  return true;
}

function runWithAutoRetry_(retryHandlerName, fn) {
  try {
    fn();
    clearOneTimeRetryTriggers_(retryHandlerName);
  } catch (err) {
    if (isTransientError_(err)) {
      const scheduled = scheduleTransientRetry_(retryHandlerName, 15);
      if (scheduled) return;
    }
    throw err;
  }
}

function retryDailyLesson() {
  clearOneTimeRetryTriggers_('retryDailyLesson');
  sendDailyLesson();
}

// 一鍵重建單一主觸發器（先清除舊的 sendDailyLesson 防重複，依 User_Profile Send_Hour 或預設 20:00-21:00）
function setupDailyTrigger() {
  let sendHour = 20;
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) {
      const profileSheet = ss.getSheetByName('User_Profile');
      if (profileSheet) {
        const profile = getProfileMap_(profileSheet);
        if (profile['Send_Hour'] && profile['Send_Hour'].value !== '') {
          const parsedHour = Number(profile['Send_Hour'].value);
          if (!isNaN(parsedHour) && parsedHour >= 0 && parsedHour <= 23) {
            sendHour = Math.floor(parsedHour);
          }
        }
      }
    }
  } catch (e) {
    sendHour = 20;
  }

  clearOneTimeRetryTriggers_('sendDailyLesson');
  ScriptApp.newTrigger('sendDailyLesson')
    .timeBased()
    .everyDays(1)
    .atHour(sendHour)
    .inTimezone('Asia/Taipei')
    .create();
  Logger.log('[Trigger] 已重建單一主觸發器：每天 ' + sendHour + ':00-' + ((sendHour + 1) % 24) + ':00 (Asia/Taipei) 執行 sendDailyLesson。');
}

function selectDueReview_(logs, todayStr) {
  let best = null;
  for (let i = 1; i < logs.length; i++) {
    const jpText = logs[i][4];
    if (!jpText) continue;
    const status = String(logs[i][13] || '').trim();
    if (status === 'Mastered') continue;
    const nextReview = logs[i][11]
      ? (logs[i][11] instanceof Date
        ? Utilities.formatDate(logs[i][11], 'Asia/Taipei', 'yyyy-MM-dd')
        : String(logs[i][11]).trim().slice(0, 10))
      : '';
    if (!nextReview || nextReview > todayStr) continue;

    const isWeak = (String(logs[i][10] || '').trim() === '需複習') || (Number(logs[i][12] || 0) === 0);
    const candidate = {
      row: i + 1,
      jp: stripFurigana_(jpText),
      en: String(logs[i][6] || ''),
      isWeak: isWeak,
      nextReview: nextReview
    };
    if (!best) {
      best = candidate;
    } else if (candidate.isWeak !== best.isWeak) {
      if (candidate.isWeak) best = candidate;
    } else if (candidate.nextReview < best.nextReview) {
      best = candidate;
    }
  }
  return best ? { row: best.row, jp: best.jp, en: best.en } : null;
}

// 一鍵系統健檢（唯讀：不寫入工作表、不寄信、絕不印出金鑰與個人 Email 原文）
function runHealthCheck() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const profileSheet = ss ? ss.getSheetByName('User_Profile') : null;
  const logSheet = ss ? ss.getSheetByName('Daily_Log') : null;
  const topicsSheet = ss ? ss.getSheetByName('Topics') : null;
  const profile = profileSheet ? getProfileMap_(profileSheet) : {};
  const props = PropertiesService.getScriptProperties();

  const geminiCfg = getGeminiConfig_();
  const hasExplicitFree = Boolean(String(props.getProperty('GEMINI_API_KEY_FREE') || '').trim());
  const hasLegacyKey = Boolean(String(props.getProperty('GEMINI_API_KEY') || '').trim());
  const hasTtsKey = Boolean(String(props.getProperty('CLOUD_TTS_API_KEY') || '').trim());
  const hasWebAppUrl = Boolean(String(props.getProperty('WEB_APP_URL') || '').trim());
  const hasWebAppToken = Boolean(String(props.getProperty('WEB_APP_TOKEN') || '').trim());
  const hasEmail = Boolean(profile['Recipient_Email'] && String(profile['Recipient_Email'].value || '').trim());

  const tierMode = getTierMode_(profile);
  const pauseLimit = getPausePendingLimit_(profile);
  const levelCfg = getLevelConfig_(profile);

  const logs = logSheet ? logSheet.getDataRange().getValues() : [];
  const stats = logSheet ? getLearningStats_(logSheet, profile, logs) : null;
  let pendingTail = 0;
  for (let i = logs.length - 1; i >= 1; i--) {
    if (!logs[i][0] && !logs[i][4]) continue;
    if (String(logs[i][13] || '').trim() === 'Pending') {
      pendingTail++;
    } else {
      break;
    }
  }
  const isPaused = (pauseLimit > 0 && pendingTail >= pauseLimit);

  let mainTriggerCount = 0;
  let retryTriggerCount = 0;
  const triggers = ScriptApp.getProjectTriggers();
  for (let t = 0; t < triggers.length; t++) {
    const fnName = triggers[t].getHandlerFunction();
    if (fnName === 'sendDailyLesson') mainTriggerCount++;
    if (fnName === 'retryDailyLesson') retryTriggerCount++;
  }

  const warnings = [];
  if (!hasEmail) warnings.push('User_Profile 尚未設定 Recipient_Email');
  if (!geminiCfg.freeKey) warnings.push('尚未設定 GEMINI_API_KEY_FREE');
  if (hasExplicitFree && hasLegacyKey) warnings.push('舊鍵 GEMINI_API_KEY 仍存在，確認新鍵運作正常後可刪除');
  if (geminiCfg.paidKey && !geminiCfg.hasDistinctPaidKey) warnings.push('GEMINI_API_KEY_PAID 與免費金鑰相同，備援將不生效');
  if (!hasWebAppUrl) warnings.push('尚未設定 WEB_APP_URL');
  if (mainTriggerCount === 0) warnings.push('缺少 sendDailyLesson 主觸發器，請執行 setupDailyTrigger() 重建');
  if (mainTriggerCount > 1) warnings.push('偵測到 ' + mainTriggerCount + ' 個重複的 sendDailyLesson 觸發器，請執行 setupDailyTrigger() 清理');
  if (!topicsSheet) warnings.push('找不到 Topics 分頁');

  const lines = [
    '=== 英日文每日一句系統健檢報告 ===',
    '[工作表] User_Profile=' + (profileSheet ? 'OK' : '缺少') + ' | Daily_Log=' + (logSheet ? 'OK' : '缺少') + ' | Topics=' + (topicsSheet ? 'OK' : '缺少'),
    '[設定] Recipient_Email=' + (hasEmail ? '已設定' : '未設定') + ' | TIER_MODE=' + tierMode + ' | Pause_If_Pending=' + pauseLimit + ' | Auto_Level=' + levelCfg.autoLevelEnabled,
    '[金鑰] FREE=' + (hasExplicitFree ? '已設定' : (hasLegacyKey ? '沿用舊鍵' : '未設定')) +
      ' | PAID=' + (geminiCfg.paidKey ? (geminiCfg.hasDistinctPaidKey ? '已設定(獨立)' : '與免費重複') : '未設定') +
      ' | USE_PAID_FALLBACK=' + geminiCfg.usePaidFallback +
      ' | CLOUD_TTS=' + (hasTtsKey ? '已設定' : '未設定'),
    '[WebApp] WEB_APP_URL=' + (hasWebAppUrl ? '已設定' : '未設定') + ' | WEB_APP_TOKEN=' + (hasWebAppToken ? '已設定' : '未設定'),
    '[學習進度] ' + (stats ? ('已學 ' + stats.totalLearned + ' 句 | 已畢業 ' + stats.masteredCount + ' 句 | JP ' + stats.jpLevel + ' (' + stats.jpProgress + '/' + stats.levelTarget + ') | EN ' + stats.enLevel + ' (' + stats.enProgress + '/' + stats.levelTarget + ') | 領域 ' + stats.topicProgress + '/' + stats.topicTarget) : '無資料'),
    '[暫停狀態] 尾部未作答數=' + pendingTail + ' | 自動暫停中=' + (isPaused ? '是（完成作答後自動恢復）' : '否'),
    '[觸發器] sendDailyLesson=' + mainTriggerCount + ' 個 | retryDailyLesson=' + retryTriggerCount + ' 個',
    '[提醒] ' + (warnings.length > 0 ? warnings.join('；') : '一切正常，無異常項目！')
  ];
  for (let li = 0; li < lines.length; li++) {
    Logger.log(lines[li]);
  }
  return {
    ok: warnings.length === 0,
    tierMode: tierMode,
    isPaused: isPaused,
    mainTriggerCount: mainTriggerCount,
    retryTriggerCount: retryTriggerCount,
    warnings: warnings
  };
}

// 1. 每日晚上定時寄信（僅使用 MailApp，支援預覽模式、防重複與自動補跑）
function sendDailyLesson(options) {
  const isPreview = Boolean(options && options.isPreview === true);
  const execute = () => sendDailyLessonCore_(options);

  if (isPreview) {
    execute();
    return;
  }
  runWithAutoRetry_('retryDailyLesson', execute);
}

function stripFurigana_(text) {
  return String(text || '')
    .replace(/[（(][\u3040-\u309F\u30A0-\u30FFー・\s]+[）)]/g, '')
    .trim();
}

function getPausePendingLimit_(profile) {
  if (!profile || !profile['Pause_If_Pending']) return 1;
  const raw = profile['Pause_If_Pending'].value;
  if (raw === '' || raw === null || raw === undefined) return 1;
  if (raw === false) return 0;
  if (raw === true) return 1;
  const upper = String(raw).trim().toUpperCase();
  if (upper === 'FALSE' || upper === 'NO' || upper === 'OFF' || upper === '0') return 0;
  if (upper === 'TRUE' || upper === 'YES' || upper === 'ON') return 1;
  const num = Number(upper);
  if (!isNaN(num) && num >= 0) return Math.floor(num);
  return 1;
}

function sendDailyLessonCore_(options) {
  const isPreview = Boolean(options && options.isPreview === true);
  const forceWeekly = Boolean(options && (options.forceSaturday === true || options.forceSunday === true));

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const profileSheet = ss.getSheetByName('User_Profile');
  const logSheet = ss.getSheetByName('Daily_Log');
  const profile = getProfileMap_(profileSheet);

  const email = profile['Recipient_Email'].value;
  const topic = profile['Current_Topic'].value;
  const jpLevel = profile['JP_Level'].value;
  const enLevel = profile['EN_Level'].value;

  const logs = logSheet.getDataRange().getValues();
  const now = new Date();
  const todayStr = Utilities.formatDate(now, 'Asia/Taipei', 'yyyy-MM-dd');

  if (!isPreview) {
    for (let i = 1; i < logs.length; i++) {
      const rowDateStr = logs[i][0] instanceof Date
        ? Utilities.formatDate(logs[i][0], 'Asia/Taipei', 'yyyy-MM-dd')
        : String(logs[i][0] || '').trim().slice(0, 10);
      if (rowDateStr === todayStr) {
        Logger.log(`[Skip] Daily_Log 已存在 ${todayStr} 的紀錄，略過重複寄送。`);
        return;
      }
    }

    const pauseLimit = getPausePendingLimit_(profile);
    if (pauseLimit > 0) {
      let consecutivePending = 0;
      let latestPendingDate = '';
      for (let i = logs.length - 1; i >= 1; i--) {
        if (!logs[i][0] && !logs[i][4]) continue;
        const rowStatus = String(logs[i][13] || '').trim();
        if (rowStatus === 'Pending') {
          consecutivePending++;
          if (!latestPendingDate) {
            latestPendingDate = logs[i][0] instanceof Date
              ? Utilities.formatDate(logs[i][0], 'Asia/Taipei', 'yyyy-MM-dd')
              : String(logs[i][0] || '').trim().slice(0, 10);
          }
          if (consecutivePending >= pauseLimit) {
            Logger.log('[AutoPause] 最近連續 ' + consecutivePending + ' 筆課程尚未作答（最新日期：' + latestPendingDate + '，Status=Pending），自動暫停寄信直到完成作答。');
            return;
          }
        } else {
          break;
        }
      }
    }
  }

  const dayOfWeek = Number(Utilities.formatDate(now, 'Asia/Taipei', 'u'));
  const isSaturday = forceWeekly || (dayOfWeek === 6);
  const monStr = Utilities.formatDate(new Date(now.getTime() - 5 * 86400000), 'Asia/Taipei', 'yyyy-MM-dd');
  const friStr = Utilities.formatDate(new Date(now.getTime() - 1 * 86400000), 'Asia/Taipei', 'yyyy-MM-dd');

  const recentPairs = [];
  const weakPool = [];
  const weekdayPool = [];
  const seenWeeklyJp = {};
  const dueReview = selectDueReview_(logs, todayStr);

  for (let i = 1; i < logs.length; i++) {
    const jpText = logs[i][4];
    const jpRead = logs[i][5] || '';
    const enText = logs[i][6] || '';

    if (i >= logs.length - 10 && jpText) {
      recentPairs.push(`${jpText}（${enText}）`);
    }

    if (isSaturday && jpText && !seenWeeklyJp[jpText]) {
      const rowDateStr = logs[i][0] instanceof Date
        ? Utilities.formatDate(logs[i][0], 'Asia/Taipei', 'yyyy-MM-dd')
        : String(logs[i][0] || '').trim().slice(0, 10);
      const rowResult = logs[i][10];
      const rowStatus = logs[i][13];
      const itemText = `${stripFurigana_(jpText)}（${jpRead} / ${enText}）`;

      if (rowStatus !== 'Mastered' && (rowResult === '需複習' || rowStatus === 'Pending')) {
        weakPool.push(itemText);
        seenWeeklyJp[jpText] = true;
      } else if (rowDateStr >= monStr && rowDateStr <= friStr) {
        weekdayPool.push(itemText);
        seenWeeklyJp[jpText] = true;
      }
    }
  }

  let weeklyReviewPool = [];
  if (isSaturday) {
    weeklyReviewPool = weakPool.slice(-6).concat(weekdayPool).slice(0, 12);
    if (weeklyReviewPool.length < 4 && recentPairs.length > 0) {
      weeklyReviewPool = weeklyReviewPool.concat(recentPairs.slice(-6)).slice(0, 12);
    }
  }
  const hasWeeklyReview = isSaturday && weeklyReviewPool.length > 0;

  const levelCfg = getLevelConfig_(profile);
  const jpProg = (profile['JP_Progress'] && profile['JP_Progress'].value !== '') ? Number(profile['JP_Progress'].value) : 0;
  const enProg = (profile['EN_Progress'] && profile['EN_Progress'].value !== '') ? Number(profile['EN_Progress'].value) : 0;
  const jpStageHint = getDifficultyStageHint_('JP', jpLevel, jpProg, levelCfg);
  const enStageHint = getDifficultyStageHint_('EN', enLevel, enProg, levelCfg);

  const prompt = `
你是一位專業且親切的英日雙語家教，請為台灣學習者設計今日的「每日一句」。
【學習設定】
- 主題：${topic}
- 日文程度：${jpLevel} / 英文程度：${enLevel}
- 同級漸進微調指引：
  1. ${jpStageHint}
  2. ${enStageHint}
- 最近學過（請勿重複出題，並可從中挑選有關聯的句子做差異比較）：
${recentPairs.length > 0 ? recentPairs.join('\n') : '無'}
${dueReview ? `- 今日需順便出 1 題舊句複習題，舊句為：日文「${dueReview.jp}」/ 英文「${dueReview.en}」` : ''}
${hasWeeklyReview ? `- 今日為週六總複習日，請額外從以下「最不熟＋本週一至五」教學內容中，出 6 題總複習選擇題（3 題文法、3 題單字），放入 sunday_review 陣列：\n${weeklyReviewPool.join('\n')}` : ''}

請嚴格回傳 JSON 格式（answer 只能填 A、B、C 或 D 單一英文字母），欄位如下：
{
  "jp_sentence": "日文原句（含漢字，嚴禁加上括號假名標音）",
  "jp_reading": "完整假名標音，漢字請用括號標出讀音，例如：駅(えき)まで歩(ある)きます",
  "en_sentence": "對應的道地英文句子",
  "en_ipa": "英文整句或關鍵字 IPA 音標",
  "zh_meaning": "自然中文翻譯",
  "aa_bb_note": "語感對照說明，明確寫出【日文 AA = 英文 BB】的對應邏輯",
  "jp_grammar": "日文文法重點拆解（繁體中文）",
  "en_grammar": "英文文法重點拆解（繁體中文）",
  "grammar_diff": "若今日新句與上述『最近學過』的某句有相似詞彙、助詞或句型（例如『京都行き』vs『東京駅に行きます』），請比較兩者在詞性結構、語氣與使用情境的差異（英日皆可補充）；若無明顯關聯則填 null",
  "vocab": [
    {"jp": "單字", "jp_reading": "假名", "en": "English word", "en_ipa": "/IPA/", "zh": "中文解釋"}
  ],
  "quiz_1_jp": {
    "question": "題目1（給中文句子，挖空日文關鍵字）",
    "options": ["A. 選項一", "B. 選項二", "C. 選項三", "D. 選項四"],
    "answer": "A",
    "explanation": "簡短解析"
  },
  "quiz_2_en": {
    "question": "題目2（給日文句子，選出正確英文翻譯）",
    "options": ["A. 選項一", "B. 選項二", "C. 選項三", "D. 選項四"],
    "answer": "B",
    "explanation": "簡短解析"
  },
  "quiz_vocab": {
    "question": "單字題（從上方 vocab 挑 1 個核心單字，交替採用『看中文選英日配對』或『看日文選中英配對』）",
    "options": ["A. 選項一", "B. 選項二", "C. 選項三", "D. 選項四"],
    "answer": "D",
    "explanation": "簡短解析"
  },
  "quiz_3_review": ${dueReview ? '{"question": "題目3（舊句複習選擇題）", "options": ["A. 選項一", "B. 選項二", "C. 選項三", "D. 選項四"], "answer": "C", "explanation": "解析"}' : 'null'},
  "sunday_review": ${hasWeeklyReview ? '[{"type": "文法或單字", "question": "週六總複習題目（共6題：3題文法、3題單字）", "options": ["A. 選項一", "B. 選項二", "C. 選項三", "D. 選項四"], "answer": "A", "explanation": "簡短解析"}]' : 'null'}
}`;

  const lesson = callGemini_(prompt, true, profile, { validator: validateLessonSchema_ });
  const cleanJpSentence = stripFurigana_(lesson.jp_sentence);
  const weeklyReviewList = Array.isArray(lesson.sunday_review) ? lesson.sunday_review : null;

  let quizLink = '';
  if (!isPreview) {
    const nextReviewDate = new Date();
    nextReviewDate.setDate(nextReviewDate.getDate() + 3);
    const quizPayload = {
      q1: lesson.quiz_1_jp,
      q2: lesson.quiz_2_en,
      q_vocab: lesson.quiz_vocab,
      q3: lesson.quiz_3_review,
      q3_source_row: (dueReview && lesson.quiz_3_review) ? dueReview.row : null,
      sunday_review: weeklyReviewList,
      study_notes: {
        zh_meaning: lesson.zh_meaning || '',
        aa_bb_note: lesson.aa_bb_note || '',
        vocab: Array.isArray(lesson.vocab) ? lesson.vocab : []
      }
    };
    logSheet.appendRow([
      todayStr, topic, jpLevel, enLevel,
      cleanJpSentence, lesson.jp_reading, lesson.en_sentence, lesson.en_ipa,
      JSON.stringify(quizPayload),
      '', '', Utilities.formatDate(nextReviewDate, 'Asia/Taipei', 'yyyy-MM-dd'), 0, 'Pending'
    ]);
    const newRowIndex = logSheet.getLastRow();

    const webAppUrl = getWebAppBaseUrl_();
    const token = getWebAppToken_();
    quizLink = webAppUrl ? (webAppUrl + '?row=' + newRowIndex + '&token=' + encodeURIComponent(token)) : '';
  }

  let vocabHtml = '';
  const vocabList = Array.isArray(lesson.vocab) ? lesson.vocab : [];
  for (let vIdx = 0; vIdx < vocabList.length; vIdx++) {
    const v = vocabList[vIdx];
    vocabHtml += '<li><b>' + escapeHtml_(v.jp) + '</b>（' + escapeHtml_(v.jp_reading) + '） / <b>' +
      escapeHtml_(v.en) + '</b> ' + escapeHtml_(v.en_ipa) + ' — ' + escapeHtml_(v.zh) + '</li>';
  }

  const diffBlock = lesson.grammar_diff
    ? `<div style="background: #fff8e1; padding: 14px; border-radius: 8px; border-left: 4px solid #f9ab00; margin-top: 16px;">
         <h3 style="margin: 0 0 6px 0; color: #b06000; font-size: 16px;">溫故知新：相似句型差異比較</h3>
         <p style="margin: 0;">${escapeHtmlWithBr_(lesson.grammar_diff)}</p>
       </div>`
    : '';

  const weeklyBlock = weeklyReviewList && weeklyReviewList.length > 0
    ? `<div style="background: #e8f0fe; padding: 14px; border-radius: 8px; border-left: 4px solid #1967d2; margin-top: 16px;">
         <h3 style="margin: 0 0 6px 0; color: #1967d2; font-size: 16px;">
           <span style="background:#1967d2;color:#fff;padding:2px 6px;border-radius:4px;font-size:12px;margin-right:6px;">WEEKLY</span>週六總複習加碼
         </h3>
         <p style="margin: 0;">今晚測驗額外包含 <b>${weeklyReviewList.length} 題</b>總複習（涵蓋近期需複習句型與本週一至五的文法及單字），點擊下方按鈕即可一併作答。</p>
       </div>`
    : '';

  const ctaBlock = isPreview
    ? '<p style="color:#5f6368;background:#f1f3f4;padding:12px;border-radius:8px;font-size:14px;">[測試預覽模式] 此信件未寫入 Daily_Log，故不產生手機測驗作答連結，不會影響任何學習紀錄。</p>'
    : (quizLink
        ? '<a href="' + escapeHtml_(quizLink) + '" style="display:inline-block;background:#1a73e8;color:#ffffff;text-decoration:none;padding:14px 28px;border-radius:8px;font-size:16px;font-weight:bold;">進入手機版小測驗（一鍵作答）</a>'
        : '<p style="color:#d93025;">尚未取得測驗網頁連結，請檢查 WEB_APP_URL 屬性設定。</p>');

  const htmlBody = `<!DOCTYPE html>
<html>
<head><meta charset="UTF-8"></head>
<body style="font-family: 'Noto Sans TC', Arial, sans-serif; max-width: 600px; margin: auto; line-height: 1.6; color: #222;">
  <h2 style="color: #1a73e8; margin-bottom: 12px;">今晚的英日雙語一句（${escapeHtml_(topic)}）</h2>
  <div style="background: #f8f9fa; padding: 16px; border-radius: 8px; border-left: 4px solid #1a73e8;">
    <p style="font-size: 18px; margin: 0;">
      <span style="background:#e8f0fe;color:#1967d2;padding:2px 6px;border-radius:4px;font-size:12px;font-weight:bold;margin-right:6px;">JP</span>
      <b>${escapeHtml_(cleanJpSentence)}</b>
    </p>
    <p style="color: #555; margin: 4px 0 12px 0;">讀音：${escapeHtml_(lesson.jp_reading)}</p>
    <p style="font-size: 17px; margin: 0;">
      <span style="background:#e6f4ea;color:#137333;padding:2px 6px;border-radius:4px;font-size:12px;font-weight:bold;margin-right:6px;">EN</span>
      <b>${escapeHtml_(lesson.en_sentence)}</b>
    </p>
    <p style="color: #555; margin: 4px 0 12px 0;">音標：${escapeHtml_(lesson.en_ipa)}</p>
    <p style="margin: 0; color: #0d652d;"><b>中文：</b>${escapeHtml_(lesson.zh_meaning)}</p>
  </div>

  <h3 style="margin-top: 20px;">雙語對照（日文 AA ＝ 英文 BB）</h3>
  <p>${escapeHtmlWithBr_(lesson.aa_bb_note)}</p>

  <h3>文法拆解</h3>
  <ul>
    <li><b>日文文法：</b>${escapeHtmlWithBr_(lesson.jp_grammar)}</li>
    <li><b>英文文法：</b>${escapeHtmlWithBr_(lesson.en_grammar)}</li>
  </ul>

  ${diffBlock}

  <h3>核心單字</h3>
  <ul>${vocabHtml}</ul>

  ${weeklyBlock}

  <div style="margin: 28px 0; text-align: center;">
    ${ctaBlock}
  </div>
</body>
</html>`;

  const subjectPrefix = isPreview ? '[測試預覽] ' : '';
  MailApp.sendEmail({
    to: email,
    subject: `${subjectPrefix}[英日每日一句] ${todayStr} | ${topic}${weeklyReviewList ? '（含週六總複習）' : ''}`,
    htmlBody: htmlBody
  });
}


// 測試用：寄出一般每日預覽信（不寫入紀錄）
function testPreviewLesson() {
  sendDailyLesson({ isPreview: true });
}

// 測試用：寄出週六總複習預覽信（不寫入紀錄）
function testPreviewSaturdayLesson() {
  sendDailyLesson({ isPreview: true, forceSaturday: true });
}

function getLearningStats_(logSheet, profile, preloadedLogs) {
  const logs = Array.isArray(preloadedLogs) ? preloadedLogs : logSheet.getDataRange().getValues();
  let totalLearned = 0;
  let masteredCount = 0;
  for (let i = 1; i < logs.length; i++) {
    if (logs[i][4] || logs[i][0]) {
      totalLearned++;
      if (String(logs[i][13] || '').trim() === 'Mastered') {
        masteredCount++;
      }
    }
  }
  const consecutiveCorrect = (profile && profile['Consecutive_Correct'])
    ? (Number(profile['Consecutive_Correct'].value || 0) || 0)
    : 0;
  const levelCfg = getLevelConfig_(profile);
  return {
    totalLearned: totalLearned,
    masteredCount: masteredCount,
    consecutiveCorrect: consecutiveCorrect,
    jpLevel: (profile && profile['JP_Level']) ? String(profile['JP_Level'].value || '') : '',
    jpProgress: (profile && profile['JP_Progress']) ? (Number(profile['JP_Progress'].value || 0) || 0) : 0,
    enLevel: (profile && profile['EN_Level']) ? String(profile['EN_Level'].value || '') : '',
    enProgress: (profile && profile['EN_Progress']) ? (Number(profile['EN_Progress'].value || 0) || 0) : 0,
    levelTarget: levelCfg.target,
    topicProgress: (profile && profile['Topic_Progress']) ? (Number(profile['Topic_Progress'].value || 0) || 0) : 0,
    topicTarget: levelCfg.topicRotate
  };
}

function getHistoryRecords_(logSheet, maxCount, preloadedLogs) {
  const limit = maxCount || 120;
  const logs = Array.isArray(preloadedLogs) ? preloadedLogs : logSheet.getDataRange().getValues();
  const todayStr = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
  const records = [];
  for (let i = logs.length - 1; i >= 1 && records.length < limit; i--) {
    const jpRaw = logs[i][4];
    if (!jpRaw) continue;
    const dateStr = logs[i][0] instanceof Date
      ? Utilities.formatDate(logs[i][0], 'Asia/Taipei', 'yyyy-MM-dd')
      : String(logs[i][0] || '').trim().slice(0, 10);
    const nextReviewStr = logs[i][11]
      ? (logs[i][11] instanceof Date
        ? Utilities.formatDate(logs[i][11], 'Asia/Taipei', 'yyyy-MM-dd')
        : String(logs[i][11]).trim().slice(0, 10))
      : '';
    const isCorrectLabel = String(logs[i][10] || '').trim();
    const status = String(logs[i][13] || 'Pending').trim();
    const needsReview = (status !== 'Mastered') &&
      (isCorrectLabel === '需複習' || status === 'Pending' || (Boolean(nextReviewStr) && nextReviewStr <= todayStr));

    let zhMeaning = '';
    try {
      const parsed = logs[i][8] ? JSON.parse(logs[i][8]) : null;
      if (parsed && parsed.study_notes && parsed.study_notes.zh_meaning) {
        zhMeaning = String(parsed.study_notes.zh_meaning);
      }
    } catch (parseErr) {
      zhMeaning = '';
    }

    records.push({
      rowIndex: i + 1,
      date: dateStr,
      topic: String(logs[i][1] || ''),
      jpSentence: stripFurigana_(jpRaw),
      jpReading: String(logs[i][5] || ''),
      enSentence: String(logs[i][6] || ''),
      enIpa: String(logs[i][7] || ''),
      zhMeaning: zhMeaning,
      isCorrectLabel: isCorrectLabel,
      nextReviewDate: nextReviewStr,
      reviewCount: Number(logs[i][12] || 0),
      status: status,
      needsReview: needsReview
    });
  }
  return records;
}

function getClientTtsScript_() {
  return [
    'var currentAudio = null;',
    'var audioCache = {};',
    'var cachedVoices = [];',
    'function loadBrowserVoices() {',
    '  if (\'speechSynthesis\' in window && window.speechSynthesis.getVoices) {',
    '    cachedVoices = window.speechSynthesis.getVoices() || [];',
    '  }',
    '}',
    'if (\'speechSynthesis\' in window) {',
    '  loadBrowserVoices();',
    '  window.speechSynthesis.onvoiceschanged = loadBrowserVoices;',
    '}',
    'function stripFuriganaJs(text) {',
    '  return String(text || \'\').replace(/[（(][\\u3040-\\u309F\\u30A0-\\u30FFー・\\s]+[）)]/g, \'\').trim();',
    '}',
    'function pickBestVoice(lang) {',
    '  loadBrowserVoices();',
    '  var prefix = String(lang || \'\').toLowerCase().slice(0, 2);',
    '  var matched = [];',
    '  for (var i = 0; i < cachedVoices.length; i++) {',
    '    var v = cachedVoices[i];',
    '    if (v && v.lang && v.lang.toLowerCase().indexOf(prefix) === 0) {',
    '      matched.push(v);',
    '    }',
    '  }',
    '  if (matched.length === 0) return null;',
    '  var best = matched[0];',
    '  var bestScore = -999;',
    '  for (var j = 0; j < matched.length; j++) {',
    '    var mv = matched[j];',
    '    var nameLower = String(mv.name || \'\').toLowerCase();',
    '    var s = 0;',
    '    if (mv.lang.toLowerCase() === String(lang || \'\').toLowerCase()) s += 20;',
    '    if (mv.localService) s += 15;',
    '    if (nameLower.indexOf(\'enhanced\') !== -1 || nameLower.indexOf(\'premium\') !== -1 || nameLower.indexOf(\'natural\') !== -1) s += 30;',
    '    if (prefix === \'ja\' && (nameLower.indexOf(\'kyoko\') !== -1 || nameLower.indexOf(\'otoya\') !== -1 || nameLower.indexOf(\'google\') !== -1 || nameLower.indexOf(\'haruka\') !== -1)) s += 25;',
    '    if (prefix === \'en\' && (nameLower.indexOf(\'samantha\') !== -1 || nameLower.indexOf(\'daniel\') !== -1 || nameLower.indexOf(\'google us\') !== -1 || nameLower.indexOf(\'alex\') !== -1)) s += 25;',
    '    if (s > bestScore) { bestScore = s; best = mv; }',
    '  }',
    '  return best;',
    '}',
    'function stopAllSpeech() {',
    '  if (currentAudio) {',
    '    try { currentAudio.pause(); currentAudio.currentTime = 0; } catch (e) {}',
    '    currentAudio = null;',
    '  }',
    '  if (\'speechSynthesis\' in window) {',
    '    try { window.speechSynthesis.cancel(); } catch (e) {}',
    '  }',
    '}',
    'function speakBrowser(cleanText, lang, speedMode) {',
    '  if (!(\'speechSynthesis\' in window)) {',
    '    alert(\'此瀏覽器不支援語音朗讀，請改用 Safari 或 Chrome 開啟\');',
    '    return;',
    '  }',
    '  stopAllSpeech();',
    '  var utter = new SpeechSynthesisUtterance(cleanText);',
    '  utter.lang = lang;',
    '  if (String(lang || \'\').indexOf(\'ja\') === 0) {',
    '    utter.rate = (speedMode === \'slow\') ? 0.5 : 1.0;',
    '  } else {',
    '    utter.rate = (speedMode === \'slow\') ? 0.65 : 0.95;',
    '  }',
    '  var bestVoice = pickBestVoice(lang);',
    '  if (bestVoice) utter.voice = bestVoice;',
    '  window.speechSynthesis.speak(utter);',
    '}',
    'function playBase64Audio(dataUri, cleanText, lang, speedMode) {',
    '  stopAllSpeech();',
    '  var audio = new Audio(dataUri);',
    '  currentAudio = audio;',
    '  var p = audio.play();',
    '  if (p && typeof p.catch === \'function\') {',
    '    p.catch(function() { speakBrowser(cleanText, lang, speedMode); });',
    '  }',
    '}',
    'function speakText(text, lang, speedOrRate) {',
    '  var speedMode = (speedOrRate === \'slow\' || (typeof speedOrRate === \'number\' && speedOrRate < 0.85)) ? \'slow\' : \'normal\';',
    '  var cleanText = String(lang || \'\').indexOf(\'ja\') === 0 ? stripFuriganaJs(text) : String(text || \'\').trim();',
    '  if (!cleanText) return;',
    '  if (!DATA.ttsEnabled) {',
    '    speakBrowser(cleanText, lang, speedMode);',
    '    return;',
    '  }',
    '  var cacheKey = lang + \'|\' + speedMode + \'|\' + cleanText;',
    '  if (audioCache[cacheKey]) {',
    '    playBase64Audio(audioCache[cacheKey], cleanText, lang, speedMode);',
    '    return;',
    '  }',
    '  stopAllSpeech();',
    '  google.script.run',
    '    .withSuccessHandler(function(res) {',
    '      if (res && !res.fallback && res.audioContent) {',
    '        var uri = \'data:\' + (res.mimeType || \'audio/mpeg\') + \';base64,\' + res.audioContent;',
    '        audioCache[cacheKey] = uri;',
    '        playBase64Audio(uri, cleanText, lang, speedMode);',
    '      } else {',
    '        speakBrowser(cleanText, lang, speedMode);',
    '      }',
    '    })',
    '    .withFailureHandler(function() {',
    '      speakBrowser(cleanText, lang, speedMode);',
    '    })',
    '    .synthesizeSpeech(DATA.token, cleanText, lang, speedMode);',
    '}'
  ].join('\n');
}

function getCommonWebAppCss_() {
  return [
    '*, *::before, *::after { box-sizing: border-box; }',
    'body {',
    '  font-family: -apple-system, BlinkMacSystemFont, "Noto Sans TC", sans-serif;',
    '  background: #f4f6f8;',
    '  margin: 0;',
    '  padding: 12px 12px calc(28px + env(safe-area-inset-bottom));',
    '  color: #222;',
    '  -webkit-text-size-adjust: 100%;',
    '}',
    '.stats-bar {',
    '  max-width: 560px;',
    '  margin: 0 auto 12px;',
    '  background: #e8f0fe;',
    '  color: #1967d2;',
    '  border-radius: 12px;',
    '  padding: 10px 14px;',
    '  font-size: 13px;',
    '  font-weight: 600;',
    '  display: flex;',
    '  justify-content: space-between;',
    '  align-items: center;',
    '  gap: 8px;',
    '  flex-wrap: wrap;',
    '}',
    '.nav-link {',
    '  color: #1967d2;',
    '  text-decoration: none;',
    '  background: #fff;',
    '  border: 1px solid #c6dafc;',
    '  border-radius: 8px;',
    '  padding: 5px 10px;',
    '  font-size: 13px;',
    '  font-weight: 700;',
    '}',
    '.card {',
    '  max-width: 560px;',
    '  margin: 0 auto 14px;',
    '  background: #fff;',
    '  border-radius: 14px;',
    '  padding: 18px 16px;',
    '  box-shadow: 0 2px 8px rgba(0, 0, 0, 0.06);',
    '}'
  ].join('\n');
}

function buildHistoryHtml_(logSheet, profile, token, preloadedLogs) {
  const logs = Array.isArray(preloadedLogs) ? preloadedLogs : logSheet.getDataRange().getValues();
  const stats = getLearningStats_(logSheet, profile, logs);
  const records = getHistoryRecords_(logSheet, 120, logs);
  const baseUrl = getWebAppBaseUrl_();
  const latestQuizUrl = baseUrl ? (baseUrl + '?token=' + encodeURIComponent(token)) : '';
  const ttsEnabled = isCloudTtsEnabled_(profile);

  const payloadJson = JSON.stringify({
    token: token,
    baseUrl: baseUrl,
    latestQuizUrl: latestQuizUrl,
    stats: stats,
    ttsEnabled: ttsEnabled,
    records: records
  }).replace(/</g, '\\u003c');

  const commonCss = getCommonWebAppCss_();
  const ttsScript = getClientTtsScript_();

  const html = `<!DOCTYPE html>
<html>
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>歷史與錯題回顧</title>
  <style>
    ${commonCss}
    .card { padding: 16px; }
    .tab-row {
      display: flex;
      gap: 8px;
      max-width: 560px;
      margin: 0 auto 14px;
    }
    .tab-btn {
      flex: 1;
      min-height: 44px;
      border-radius: 10px;
      border: 2px solid #e0e0e0;
      background: #fff;
      color: #444;
      font-size: 15px;
      font-weight: 700;
      cursor: pointer;
    }
    .tab-btn.active {
      border-color: #1a73e8;
      background: #1a73e8;
      color: #fff;
    }
    .meta-row {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 8px;
      margin-bottom: 10px;
      font-size: 13px;
      color: #5f6368;
      flex-wrap: wrap;
    }
    .badge {
      display: inline-block;
      padding: 2px 8px;
      border-radius: 999px;
      font-size: 12px;
      font-weight: 700;
    }
    .badge-review { background: #fce8e6; color: #c5221f; }
    .badge-pending { background: #fef7e0; color: #b06000; }
    .badge-graded { background: #e8f0fe; color: #1967d2; }
    .badge-mastered { background: #e6f4ea; color: #137333; }
    .jp-line { font-size: 18px; font-weight: 700; line-height: 1.45; margin-bottom: 3px; }
    .sub-line { font-size: 13px; color: #666; margin-bottom: 8px; line-height: 1.45; }
    .en-line { font-size: 16px; font-weight: 700; line-height: 1.45; margin-bottom: 3px; }
    .zh-line { font-size: 14px; color: #0d652d; margin: 6px 0 10px; line-height: 1.5; }
    .tts-row { display: flex; gap: 8px; margin-top: 10px; flex-wrap: wrap; }
    .tts-mini {
      flex: 1;
      min-width: 90px;
      min-height: 40px;
      border: 1px solid #dadce0;
      border-radius: 10px;
      background: #f8f9fa;
      color: #222;
      font-size: 14px;
      font-weight: 600;
      cursor: pointer;
    }
    .tts-mini:active { transform: scale(0.98); }
    .card-footer {
      margin-top: 10px;
      display: flex;
      justify-content: space-between;
      align-items: center;
      font-size: 12px;
      color: #5f6368;
    }
    .quiz-link {
      color: #1a73e8;
      text-decoration: none;
      font-weight: 700;
      font-size: 13px;
    }
  </style>
</head>
<body>
  <div class="stats-bar">
    <div>
      <div id="stats-text"></div>
      <div id="level-stats-text" style="font-size:12px;font-weight:500;margin-top:3px;opacity:0.92;"></div>
    </div>
    <a id="back-link" class="nav-link" target="_top" style="display:none;">返回最新測驗</a>
  </div>
  <div class="tab-row">
    <button id="tab-review" class="tab-btn" onclick="setFilter('review')">需複習</button>
    <button id="tab-all" class="tab-btn" onclick="setFilter('all')">全部</button>
  </div>
  <div id="list-container"></div>

  <script>
    var DATA = ${payloadJson};
    ${ttsScript}

    function renderTopStats(stats) {
      if (!stats) return;
      document.getElementById('stats-text').innerText =
        '已學 ' + stats.totalLearned + ' 句 ｜ 已畢業 ' + stats.masteredCount + ' 句 ｜ 連續全對 ' + stats.consecutiveCorrect + ' 天';
      document.getElementById('level-stats-text').innerText =
        'JP ' + stats.jpLevel + ' (' + stats.jpProgress + '/' + stats.levelTarget + ') ｜ EN ' +
        stats.enLevel + ' (' + stats.enProgress + '/' + stats.levelTarget + ') ｜ 領域 ' +
        stats.topicProgress + '/' + stats.topicTarget;
    }
    renderTopStats(DATA.stats);

    if (DATA.latestQuizUrl) {
      var backEl = document.getElementById('back-link');
      backEl.href = DATA.latestQuizUrl;
      backEl.style.display = 'inline-block';
    }

    var reviewCount = 0;
    for (var rc = 0; rc < DATA.records.length; rc++) {
      if (DATA.records[rc].needsReview) reviewCount++;
    }
    document.getElementById('tab-review').innerText = '需複習（' + reviewCount + '）';
    document.getElementById('tab-all').innerText = '全部（' + DATA.records.length + '）';

    var currentFilter = reviewCount > 0 ? 'review' : 'all';

    function setFilter(mode) {
      currentFilter = mode;
      document.getElementById('tab-review').className = 'tab-btn' + (mode === 'review' ? ' active' : '');
      document.getElementById('tab-all').className = 'tab-btn' + (mode === 'all' ? ' active' : '');
      renderList();
    }

    function createStatusBadge(rec) {
      var span = document.createElement('span');
      if (rec.status === 'Mastered') {
        span.className = 'badge badge-mastered';
        span.innerText = '已畢業';
      } else if (rec.isCorrectLabel === '需複習') {
        span.className = 'badge badge-review';
        span.innerText = '需複習';
      } else if (rec.status === 'Pending') {
        span.className = 'badge badge-pending';
        span.innerText = '待測驗';
      } else if (rec.needsReview) {
        span.className = 'badge badge-review';
        span.innerText = '到期複習';
      } else {
        span.className = 'badge badge-graded';
        span.innerText = '複習中';
      }
      return span;
    }

    function renderList() {
      var container = document.getElementById('list-container');
      container.innerHTML = '';
      var shown = 0;

      for (var i = 0; i < DATA.records.length; i++) {
        var rec = DATA.records[i];
        if (currentFilter === 'review' && !rec.needsReview) continue;
        shown++;

        var card = document.createElement('div');
        card.className = 'card';

        var meta = document.createElement('div');
        meta.className = 'meta-row';
        var leftMeta = document.createElement('span');
        leftMeta.innerText = rec.date + (rec.topic ? ' ・ ' + rec.topic : '');
        meta.appendChild(leftMeta);
        meta.appendChild(createStatusBadge(rec));
        card.appendChild(meta);

        var jpEl = document.createElement('div');
        jpEl.className = 'jp-line';
        jpEl.innerText = stripFuriganaJs(rec.jpSentence);
        card.appendChild(jpEl);

        if (rec.jpReading) {
          var jpReadEl = document.createElement('div');
          jpReadEl.className = 'sub-line';
          jpReadEl.innerText = rec.jpReading;
          card.appendChild(jpReadEl);
        }

        var enEl = document.createElement('div');
        enEl.className = 'en-line';
        enEl.innerText = rec.enSentence;
        card.appendChild(enEl);

        if (rec.enIpa) {
          var enIpaEl = document.createElement('div');
          enIpaEl.className = 'sub-line';
          enIpaEl.innerText = rec.enIpa;
          card.appendChild(enIpaEl);
        }

        if (rec.zhMeaning) {
          var zhEl = document.createElement('div');
          zhEl.className = 'zh-line';
          zhEl.innerText = '中文：' + rec.zhMeaning;
          card.appendChild(zhEl);
        }

        var ttsRow = document.createElement('div');
        ttsRow.className = 'tts-row';

        (function(item) {
          var btnJp = document.createElement('button');
          btnJp.className = 'tts-mini';
          btnJp.innerText = '日語正常';
          btnJp.onclick = function() { speakText(item.jpSentence, 'ja-JP', 'normal'); };
          ttsRow.appendChild(btnJp);

          var btnJpSlow = document.createElement('button');
          btnJpSlow.className = 'tts-mini';
          btnJpSlow.innerText = '日語慢速';
          btnJpSlow.onclick = function() { speakText(item.jpSentence, 'ja-JP', 'slow'); };
          ttsRow.appendChild(btnJpSlow);

          var btnEn = document.createElement('button');
          btnEn.className = 'tts-mini';
          btnEn.innerText = '朗讀英語';
          btnEn.onclick = function() { speakText(item.enSentence, 'en-US', 'normal'); };
          ttsRow.appendChild(btnEn);
        })(rec);

        card.appendChild(ttsRow);

        var footer = document.createElement('div');
        footer.className = 'card-footer';
        var infoSpan = document.createElement('span');
        infoSpan.innerText = rec.status === 'Mastered'
          ? '已畢業（累計複習 ' + rec.reviewCount + ' 次）'
          : ('下次複習：' + (rec.nextReviewDate || '未排程') + '（累計 ' + rec.reviewCount + ' 次）');
        footer.appendChild(infoSpan);

        if (DATA.baseUrl) {
          var qLink = document.createElement('a');
          qLink.className = 'quiz-link';
          qLink.target = '_top';
          qLink.href = DATA.baseUrl + '?row=' + rec.rowIndex + '&token=' + encodeURIComponent(DATA.token);
          qLink.innerText = rec.status === 'Pending' ? '前往作答' : '檢視紀錄';
          footer.appendChild(qLink);
        }

        card.appendChild(footer);
        container.appendChild(card);
      }

      if (shown === 0) {
        var emptyCard = document.createElement('div');
        emptyCard.className = 'card';
        emptyCard.style.textAlign = 'center';
        emptyCard.style.color = '#5f6368';
        emptyCard.innerText = currentFilter === 'review' ? '太棒了！目前沒有待複習的句子。' : '尚無學習紀錄。';
        container.appendChild(emptyCard);
      }
    }

    setFilter(currentFilter);
  </script>
</body>
</html>`;

  return HtmlService.createHtmlOutput(html)
    .setTitle('歷史與錯題回顧')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

// 2. 手機專用大按鈕作答網頁（支援 ?view=history 歷史回顧頁）
function doGet(e) {
  const token = getWebAppToken_();
  if (!e || e.parameter.token !== token) {
    return HtmlService.createHtmlOutput('<h3>無效的存取連結</h3>');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName('Daily_Log');
  const profileSheet = ss.getSheetByName('User_Profile');
  const topicsSheet = ss.getSheetByName('Topics');
  const profile = getProfileMap_(profileSheet);

  const allLogs = logSheet.getDataRange().getValues();
  if (e.parameter.view === 'history') {
    return buildHistoryHtml_(logSheet, profile, token, allLogs);
  }

  const lastRow = allLogs.length;
  if (lastRow < 2) {
    return HtmlService.createHtmlOutput('<h3>目前尚無測驗紀錄，請先產生每日一句。</h3>')
      .setTitle('今晚小測驗')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
  }

  const requestedRow = Number(e.parameter.row) || lastRow;
  const rowIndex = (requestedRow >= 2 && requestedRow <= lastRow) ? requestedRow : lastRow;
  const rowData = allLogs[rowIndex - 1];
  const quizObj = JSON.parse(rowData[8]);
  const status = String(rowData[13] || '');
  const alreadyGraded = (status === 'Graded' || status === 'Mastered');

  const topicsData = topicsSheet.getDataRange().getValues();
  const topicList = [];
  for (let i = 1; i < topicsData.length; i++) {
    if (topicsData[i][1]) topicList.push(topicsData[i][1]);
  }

  const stats = getLearningStats_(logSheet, profile, allLogs);
  const baseUrl = getWebAppBaseUrl_();
  const historyUrl = baseUrl ? (baseUrl + '?view=history&token=' + encodeURIComponent(token)) : '';
  const ttsEnabled = isCloudTtsEnabled_(profile);

  const payloadJson = JSON.stringify({
    token: token,
    rowIndex: rowIndex,
    topic: rowData[1],
    jpSentence: rowData[4],
    jpReading: rowData[5],
    enSentence: rowData[6],
    enIpa: rowData[7],
    alreadyGraded: alreadyGraded,
    savedAnswer: rowData[9] || '',
    quizObj: quizObj,
    studyNotes: quizObj.study_notes || null,
    topics: topicList,
    currentTopic: profile['Current_Topic'].value,
    stats: stats,
    historyUrl: historyUrl,
    ttsEnabled: ttsEnabled
  }).replace(/</g, '\\u003c');

  const commonCss = getCommonWebAppCss_();
  const ttsScript = getClientTtsScript_();

  const html = `<!DOCTYPE html>
<html>
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>今晚小測驗</title>
  <style>
    ${commonCss}
    h2 {
      margin: 0 0 6px;
      color: #1a73e8;
      font-size: 21px;
    }
    .q-title {
      font-weight: 700;
      margin-bottom: 14px;
      font-size: 17px;
      line-height: 1.55;
    }
    .opt-btn {
      display: block;
      width: 100%;
      min-height: 52px;
      text-align: left;
      padding: 14px 16px;
      margin-bottom: 12px;
      border: 2px solid #e0e0e0;
      border-radius: 12px;
      background: #fff;
      color: #222;
      font-size: 16px;
      line-height: 1.45;
      cursor: pointer;
      transition: transform 0.08s ease, background 0.15s ease, border-color 0.15s ease;
      -webkit-tap-highlight-color: transparent;
      user-select: none;
    }
    .opt-btn:last-child {
      margin-bottom: 0;
    }
    .opt-btn:active {
      transform: scale(0.985);
    }
    .opt-btn.selected {
      border-color: #1a73e8;
      background: #e8f0fe;
      font-weight: 700;
      color: #1967d2;
    }
    .tts-row {
      display: flex;
      gap: 10px;
      margin-bottom: 16px;
    }
    .tts-btn {
      flex: 1;
      min-height: 48px;
      margin: 0;
      padding: 12px 10px;
      text-align: center;
      font-size: 15px;
      font-weight: 600;
    }
    select {
      width: 100%;
      min-height: 48px;
      padding: 12px;
      border-radius: 10px;
      border: 1px solid #ccc;
      font-size: 16px;
      background: #fff;
      color: #222;
    }
    .submit-btn {
      width: 100%;
      min-height: 56px;
      padding: 16px;
      background: #1a73e8;
      color: #fff;
      border: none;
      border-radius: 12px;
      font-size: 18px;
      font-weight: 700;
      cursor: pointer;
      -webkit-tap-highlight-color: transparent;
    }
    .submit-btn:active {
      transform: scale(0.99);
    }
    .submit-btn:disabled {
      background: #9aa0a6;
    }
    .res-box {
      padding: 14px;
      border-radius: 10px;
      margin-bottom: 12px;
      font-size: 15px;
      line-height: 1.6;
    }
    .ok {
      background: #e6f4ea;
      border-left: 4px solid #137333;
    }
    .bad {
      background: #fce8e6;
      border-left: 4px solid #c5221f;
    }
    .review-details summary {
      font-size: 16px;
      font-weight: 700;
      color: #1a73e8;
      cursor: pointer;
      padding: 4px 0;
    }
    .review-body {
      margin-top: 12px;
      padding-top: 12px;
      border-top: 1px solid #eee;
      font-size: 15px;
      line-height: 1.65;
    }
    .review-label {
      font-weight: 700;
      color: #1967d2;
      margin-top: 10px;
      margin-bottom: 4px;
    }
    .review-vocab-list {
      margin: 6px 0 0;
      padding-left: 20px;
    }
    .review-vocab-list li {
      margin-bottom: 6px;
    }
  </style>
</head>
<body>
  <div class="stats-bar">
    <div>
      <div id="stats-text"></div>
      <div id="level-stats-text" style="font-size:12px;font-weight:500;margin-top:3px;opacity:0.92;"></div>
    </div>
    <a id="history-link" class="nav-link" target="_top" style="display:none;">歷史回顧</a>
  </div>
  <div class="card">
    <h2 id="header">今晚小測驗</h2>
    <div id="sub" style="color:#666;font-size:15px;"></div>
  </div>
  <div class="card">
    <div id="jp-display" style="font-size:20px;font-weight:700;margin-bottom:4px;line-height:1.45;"></div>
    <div id="jp-read-display" style="font-size:14px;color:#666;margin-bottom:12px;"></div>
    <div class="tts-row">
      <button class="opt-btn tts-btn" onclick="speakText(DATA.jpSentence, 'ja-JP', 'normal')">&#128266; 日語正常</button>
      <button class="opt-btn tts-btn" onclick="speakText(DATA.jpSentence, 'ja-JP', 'slow')">&#128034; 日語慢速</button>
    </div>
    <div id="en-display" style="font-size:18px;font-weight:700;margin-bottom:4px;line-height:1.45;"></div>
    <div id="en-ipa-display" style="font-size:14px;color:#666;margin-bottom:12px;"></div>
    <button class="opt-btn tts-btn" style="width:100%;" onclick="speakText(DATA.enSentence, 'en-US', 'normal')">&#128266; 朗讀英語</button>
  </div>
  <div id="quiz-container"></div>
  <div class="card" id="topic-card">
    <div class="q-title">明天想切換其他主題嗎？（可選）</div>
    <select id="topic-select"><option value="">維持目前主題</option></select>
  </div>
  <div class="card" id="submit-card">
    <button class="submit-btn" id="submit-btn" onclick="submitAnswers()">送出批改</button>
  </div>
  <div id="result-container"></div>
  <div id="review-container"></div>

  <script>
    const DATA = ${payloadJson};
    const answers = {};
    const questions = [
      { key: 'q1', label: '題目 1（日文）', data: DATA.quizObj.q1 },
      { key: 'q2', label: '題目 2（英文）', data: DATA.quizObj.q2 }
    ];
    if (DATA.quizObj.q_vocab) questions.push({ key: 'q_vocab', label: '題目 3（雙語單字）', data: DATA.quizObj.q_vocab });
    if (DATA.quizObj.q3) questions.push({ key: 'q3', label: '複習題（舊句回顧）', data: DATA.quizObj.q3 });
    if (Array.isArray(DATA.quizObj.sunday_review)) {
      DATA.quizObj.sunday_review.forEach((sq, idx) => {
        const typeTag = sq.type ? '（' + sq.type + '）' : '';
        questions.push({ key: 'sr_' + idx, label: '週六總複習 ' + (idx + 1) + typeTag, data: sq });
      });
    }

    ${ttsScript}

    function renderTopStats(stats) {
      if (!stats) return;
      document.getElementById('stats-text').innerText =
        '已學 ' + stats.totalLearned + ' 句 ｜ 已畢業 ' + stats.masteredCount + ' 句 ｜ 連續全對 ' + stats.consecutiveCorrect + ' 天';
      document.getElementById('level-stats-text').innerText =
        'JP ' + stats.jpLevel + ' (' + stats.jpProgress + '/' + stats.levelTarget + ') ｜ EN ' +
        stats.enLevel + ' (' + stats.enProgress + '/' + stats.levelTarget + ') ｜ 領域 ' +
        stats.topicProgress + '/' + stats.topicTarget;
    }
    renderTopStats(DATA.stats);
    if (DATA.historyUrl) {
      const hLink = document.getElementById('history-link');
      hLink.href = DATA.historyUrl;
      hLink.style.display = 'inline-block';
    }

    document.getElementById('sub').innerText = '主題：' + DATA.topic;
    document.getElementById('jp-display').innerText = stripFuriganaJs(DATA.jpSentence);
    document.getElementById('jp-read-display').innerText = DATA.jpReading;
    document.getElementById('en-display').innerText = DATA.enSentence;
    document.getElementById('en-ipa-display').innerText = DATA.enIpa;

    function renderReviewDetails(studyNotes) {
      const wrap = document.getElementById('review-container');
      wrap.innerHTML = '';
      const card = document.createElement('div');
      card.className = 'card';

      const details = document.createElement('details');
      details.className = 'review-details';

      const summary = document.createElement('summary');
      summary.innerText = '展開今日重點回顧（中文翻譯・語感對照・核心單字）';
      details.appendChild(summary);

      const body = document.createElement('div');
      body.className = 'review-body';

      const hasNotes = studyNotes && (studyNotes.zh_meaning || studyNotes.aa_bb_note || (Array.isArray(studyNotes.vocab) && studyNotes.vocab.length > 0));
      if (hasNotes) {
        if (studyNotes.zh_meaning) {
          const zhLabel = document.createElement('div');
          zhLabel.className = 'review-label';
          zhLabel.innerText = '中文翻譯';
          body.appendChild(zhLabel);
          const zhText = document.createElement('div');
          zhText.innerText = studyNotes.zh_meaning;
          body.appendChild(zhText);
        }
        if (studyNotes.aa_bb_note) {
          const aaLabel = document.createElement('div');
          aaLabel.className = 'review-label';
          aaLabel.innerText = '雙語語感對照（AA ＝ BB）';
          body.appendChild(aaLabel);
          const aaText = document.createElement('div');
          aaText.innerText = studyNotes.aa_bb_note;
          body.appendChild(aaText);
        }
        if (Array.isArray(studyNotes.vocab) && studyNotes.vocab.length > 0) {
          const vLabel = document.createElement('div');
          vLabel.className = 'review-label';
          vLabel.innerText = '核心單字';
          body.appendChild(vLabel);
          const ul = document.createElement('ul');
          ul.className = 'review-vocab-list';
          for (let vi = 0; vi < studyNotes.vocab.length; vi++) {
            const v = studyNotes.vocab[vi];
            const li = document.createElement('li');
            li.innerText = (v.jp || '') + (v.jp_reading ? '（' + v.jp_reading + '）' : '') +
              ' / ' + (v.en || '') + (v.en_ipa ? ' ' + v.en_ipa : '') + ' — ' + (v.zh || '');
            ul.appendChild(li);
          }
          body.appendChild(ul);
        }
      } else {
        const fallbackNote = document.createElement('div');
        fallbackNote.style.color = '#5f6368';
        fallbackNote.innerText = '此筆為舊版紀錄，僅保留上方英日文例句與讀音；新版每日一句將自動附帶中文翻譯、語感對照與核心單字。';
        body.appendChild(fallbackNote);
      }

      details.appendChild(body);
      card.appendChild(details);
      wrap.appendChild(card);
    }

    function updateProgress() {
      const done = Object.keys(answers).length;
      const btn = document.getElementById('submit-btn');
      if (!btn.disabled) {
        btn.innerText = '送出批改（已完成 ' + done + ' / ' + questions.length + ' 題）';
      }
    }

    const sel = document.getElementById('topic-select');
    DATA.topics.forEach(t => {
      if (t !== DATA.currentTopic) {
        const opt = document.createElement('option');
        opt.value = t; opt.text = '切換為：' + t;
        sel.appendChild(opt);
      }
    });

    if (DATA.alreadyGraded) {
      document.getElementById('quiz-container').style.display = 'none';
      document.getElementById('topic-card').style.display = 'none';
      document.getElementById('submit-card').style.display = 'none';
      const doneCard = document.createElement('div');
      doneCard.className = 'card';
      const doneBox = document.createElement('div');
      doneBox.className = 'res-box ok';
      const title = document.createElement('b');
      title.innerText = '此份測驗已完成批改';
      doneBox.appendChild(title);
      doneBox.appendChild(document.createElement('br'));
      const desc = document.createElement('span');
      desc.innerText = '上方句子與語音朗讀仍可隨時點選複習。' + (DATA.savedAnswer ? '（作答紀錄：' + DATA.savedAnswer + '）' : '');
      doneBox.appendChild(desc);
      doneCard.appendChild(doneBox);
      document.getElementById('result-container').appendChild(doneCard);
      renderReviewDetails(DATA.studyNotes);
    } else {
      const container = document.getElementById('quiz-container');
      questions.forEach(q => {
        const card = document.createElement('div');
        card.className = 'card';
        const titleEl = document.createElement('div');
        titleEl.className = 'q-title';
        titleEl.appendChild(document.createTextNode(q.label));
        titleEl.appendChild(document.createElement('br'));
        titleEl.appendChild(document.createTextNode(q.data.question));
        card.appendChild(titleEl);
        q.data.options.forEach(optText => {
          const letter = optText.trim().charAt(0).toUpperCase();
          const btn = document.createElement('button');
          btn.className = 'opt-btn';
          btn.innerText = optText;
          btn.onclick = () => {
            answers[q.key] = letter;
            card.querySelectorAll('.opt-btn').forEach(b => b.classList.remove('selected'));
            btn.classList.add('selected');
            updateProgress();
          };
          card.appendChild(btn);
        });
        container.appendChild(card);
      });
      updateProgress();
    }

    function submitAnswers() {
      for (const q of questions) {
        if (!answers[q.key]) { alert('請先完成「' + q.label + '」喔！'); return; }
      }
      const btn = document.getElementById('submit-btn');
      btn.disabled = true;
      btn.innerText = '批改儲存中...';

      google.script.run
        .withSuccessHandler(res => {
          document.getElementById('quiz-container').style.display = 'none';
          document.getElementById('topic-card').style.display = 'none';
          document.getElementById('submit-card').style.display = 'none';
          document.getElementById('result-container').innerHTML = res.html;
          if (res && res.updatedStats) {
            renderTopStats(res.updatedStats);
          }
          renderReviewDetails((res && res.studyNotes) ? res.studyNotes : DATA.studyNotes);
        })
        .withFailureHandler(err => {
          alert('發生錯誤：' + err.message);
          btn.disabled = false;
          updateProgress();
        })
        .submitQuiz({
          token: DATA.token,
          rowIndex: DATA.rowIndex,
          answers: answers,
          newTopic: sel.value
        });
    }
  </script>
</body>
</html>`;
  return HtmlService.createHtmlOutput(html)
    .setTitle('今晚小測驗')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}



// 間隔重複梯度：新句 3 天 -> 7 -> 14 -> 30 -> Mastered（答錯重設 1 天）
function getNextReviewPlan_(currentCount, isCorrect) {
  if (!isCorrect) {
    return { nextCount: 0, days: 1, status: 'Graded', label: '1 天後重測' };
  }
  const c = Number(currentCount || 0);
  if (c <= 0) return { nextCount: 1, days: 7, status: 'Graded', label: '7 天後複習' };
  if (c === 1) return { nextCount: 2, days: 14, status: 'Graded', label: '14 天後複習' };
  if (c === 2) return { nextCount: 3, days: 30, status: 'Graded', label: '30 天後複習' };
  return { nextCount: c + 1, days: 0, status: 'Mastered', label: '已畢業（Mastered）' };
}

// 3. 接收手機網頁作答、即時批改並更新試算表
function submitQuiz(payload) {
  if (!payload || payload.token !== getWebAppToken_()) throw new Error('驗證失敗');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('系統忙碌中，請稍候幾秒再試一次。');
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSheet = ss.getSheetByName('Daily_Log');
    const profileSheet = ss.getSheetByName('User_Profile');
    const profile = getProfileMap_(profileSheet);

    const rowIndex = Number(payload.rowIndex);
    const lastRow = logSheet.getLastRow();
    if (!Number.isInteger(rowIndex) || rowIndex < 2 || rowIndex > lastRow) {
      throw new Error('無效的題目列號');
    }

    const rowSlice = logSheet.getRange(rowIndex, 9, 1, 6).getValues()[0];
    const quizObj = JSON.parse(rowSlice[0]);
    const currentReviewCount = Number(rowSlice[4] || 0);
    const currentStatus = String(rowSlice[5] || '');
    const studyNotes = quizObj.study_notes || null;
    if (currentStatus === 'Graded' || currentStatus === 'Mastered') {
      return {
        html: '<div class="card"><div class="res-box ok"><b>此份測驗已完成批改</b><br>系統已略過重複送出，不會影響連續答對天數與複習紀錄。</div></div>',
        studyNotes: studyNotes
      };
    }

    const checks = [
      { key: 'q1', label: '題目 1（日文）', q: quizObj.q1 },
      { key: 'q2', label: '題目 2（英文）', q: quizObj.q2 }
    ];
    if (quizObj.q_vocab) checks.push({ key: 'q_vocab', label: '題目 3（雙語單字）', q: quizObj.q_vocab });
    if (quizObj.q3) checks.push({ key: 'q3', label: '複習題（舊句回顧）', q: quizObj.q3 });
    if (Array.isArray(quizObj.sunday_review)) {
      quizObj.sunday_review.forEach((sq, idx) => {
        const typeTag = sq.type ? '（' + sq.type + '）' : '';
        checks.push({ key: 'sr_' + idx, label: '週六總複習 ' + (idx + 1) + typeTag, q: sq });
      });
    }

    let allCorrect = true;
    let todayAllCorrect = true;
    let q1Result = null;
    let q2Result = null;
    let q3Result = null;
    let html = '<div class="card"><h2>批改結果</h2>';
    const ansSummary = [];

    checks.forEach(item => {
      const userAns = (payload.answers[item.key] || '').toUpperCase();
      const correctAns = (item.q.answer || '').trim().charAt(0).toUpperCase();
      const isOk = userAns === correctAns;
      if (!isOk) allCorrect = false;
      if (item.key === 'q1') q1Result = isOk;
      if (item.key === 'q2') q2Result = isOk;
      if (item.key === 'q3') {
        q3Result = isOk;
      } else if (!isOk) {
        todayAllCorrect = false;
      }
      ansSummary.push(item.key + ':' + userAns + '(' + (isOk ? 'O' : 'X') + ')');

      html += '<div class="res-box ' + (isOk ? 'ok' : 'bad') + '">' +
        '<b>' + escapeHtml_(item.label) + '：' + (isOk ? '答對了！' : ('答錯囉（正確答案：' + escapeHtml_(correctAns) + '）')) + '</b><br>' +
        '你的選擇：' + escapeHtml_(userAns) + '<br>' +
        '解析：' + escapeHtml_(item.q.explanation) +
        '</div>';
    });

    const todayPlan = getNextReviewPlan_(currentReviewCount, todayAllCorrect);
    let todayNextStr = '';
    if (todayPlan.status !== 'Mastered') {
      const nextDate = new Date();
      nextDate.setDate(nextDate.getDate() + todayPlan.days);
      todayNextStr = Utilities.formatDate(nextDate, 'Asia/Taipei', 'yyyy-MM-dd');
    }
    logSheet.getRange(rowIndex, 10, 1, 5).setValues([[
      ansSummary.join(', '),
      allCorrect ? '正確' : '需複習',
      todayNextStr,
      todayPlan.nextCount,
      todayPlan.status
    ]]);
    html += '<div class="res-box ' + (todayAllCorrect ? 'ok' : 'bad') + '">今日句子下次排程：<b>' + escapeHtml_(todayPlan.label) + '</b></div>';

    const q3Row = Number(quizObj.q3_source_row || 0);
    if (Number.isInteger(q3Row) && q3Row >= 2 && q3Row <= lastRow && q3Row !== rowIndex && q3Result !== null) {
      const oldSlice = logSheet.getRange(q3Row, 13, 1, 2).getValues()[0];
      const oldCount = Number(oldSlice[0] || 0);
      const oldStatus = String(oldSlice[1] || '');
      if (oldStatus !== 'Mastered') {
        const oldPlan = getNextReviewPlan_(oldCount, q3Result);
        let oldNextStr = '';
        if (oldPlan.status !== 'Mastered') {
          const oldNextDate = new Date();
          oldNextDate.setDate(oldNextDate.getDate() + oldPlan.days);
          oldNextStr = Utilities.formatDate(oldNextDate, 'Asia/Taipei', 'yyyy-MM-dd');
        }
        logSheet.getRange(q3Row, 12, 1, 3).setValues([[
          oldNextStr,
          oldPlan.nextCount,
          oldPlan.status
        ]]);
        html += '<div class="res-box ' + (q3Result ? 'ok' : 'bad') + '">舊句複習進度已更新：<b>' + escapeHtml_(oldPlan.label) + '</b></div>';
      }
    }

    let streak = Number(profile['Consecutive_Correct'].value || 0);
    streak = allCorrect ? streak + 1 : 0;
    if (streak >= 5) {
      streak = 0;
      html += '<div class="res-box ok"><b>恭喜你連續 5 天全對！</b>學習節奏很穩，系統正持續累積你的英日升級進度！</div>';
    }
    setProfileValue_(profileSheet, profile, 'Consecutive_Correct', streak);

    const levelCfg = getLevelConfig_(profile);
    if (q1Result !== null) {
      const jpNotice = updateLanguageProgression_(profileSheet, profile, 'JP', q1Result, levelCfg);
      if (jpNotice) {
        html += '<div class="res-box ' + jpNotice.type + '"><b>' + escapeHtml_(jpNotice.message) + '</b></div>';
      }
    }
    if (q2Result !== null) {
      const enNotice = updateLanguageProgression_(profileSheet, profile, 'EN', q2Result, levelCfg);
      if (enNotice) {
        html += '<div class="res-box ' + enNotice.type + '"><b>' + escapeHtml_(enNotice.message) + '</b></div>';
      }
    }

    const topicNotice = updateTopicRotation_(ss, profileSheet, profile, payload.newTopic, levelCfg);
    if (topicNotice) {
      html += '<div class="res-box ' + topicNotice.type + '"><b>' + escapeHtml_(topicNotice.message) + '</b></div>';
    }

    const jpNowProg = (profile['JP_Progress'] && profile['JP_Progress'].value !== '') ? Number(profile['JP_Progress'].value) : 0;
    const enNowProg = (profile['EN_Progress'] && profile['EN_Progress'].value !== '') ? Number(profile['EN_Progress'].value) : 0;
    const topicNowProg = (profile['Topic_Progress'] && profile['Topic_Progress'].value !== '') ? Number(profile['Topic_Progress'].value) : 0;
    const jpNowLvl = (profile['JP_Level'] && profile['JP_Level'].value) ? String(profile['JP_Level'].value) : '';
    const enNowLvl = (profile['EN_Level'] && profile['EN_Level'].value) ? String(profile['EN_Level'].value) : '';
    html += '<div class="res-box ok">目前等級與領域進度：<b>JP ' + escapeHtml_(jpNowLvl) + ' (' + jpNowProg + '/' + levelCfg.target + ')</b> ｜ <b>EN ' + escapeHtml_(enNowLvl) + ' (' + enNowProg + '/' + levelCfg.target + ')</b> ｜ 領域 <b>' + topicNowProg + '/' + levelCfg.topicRotate + '</b></div>';

    html += '</div>';
    const updatedStats = getLearningStats_(logSheet, profile);
    return { html: html, studyNotes: studyNotes, updatedStats: updatedStats };
  } finally {
    lock.releaseLock();
  }
}


