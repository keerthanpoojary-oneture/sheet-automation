/**
 * Config.gs
 * Configuration initialization, parsing, and validation backed by the Config tab.
 * Compatible with Google Apps Script V8 runtime.
 */

var EMAIL_REGEX = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

/**
 * Ensures all default configuration keys exist in the Config tab without
 * overwriting any values already customized by an administrator.
 * @return {{ addedKeys: string[] }}
 */
function initConfigDefaults() {
  var rows = readRowsAsObjects(SHEET_NAMES.CONFIG);
  var existingKeys = {};
  for (var i = 0; i < rows.length; i++) {
    var key = String(rows[i].data.key || '').trim();
    if (key) {
      existingKeys[key] = true;
    }
  }

  var toAppend = [];
  var addedKeys = [];
  for (var d = 0; d < CONFIG_DEFAULTS.length; d++) {
    var def = CONFIG_DEFAULTS[d];
    if (!existingKeys[def.key]) {
      toAppend.push({
        key: def.key,
        value: def.value,
        description: def.description,
      });
      addedKeys.push(def.key);
    }
  }

  if (toAppend.length > 0) {
    appendObjects(SHEET_NAMES.CONFIG, toAppend);
  }

  return { addedKeys: addedKeys };
}

/**
 * Parses a sheet cell value as a strict boolean.
 * @param {*} raw
 * @param {string} key
 * @return {{ valid: boolean, value?: boolean, error?: string }}
 */
function parseConfigBoolean(raw, key) {
  if (typeof raw === 'boolean') {
    return { valid: true, value: raw };
  }
  var normalized = String(raw === null || raw === undefined ? '' : raw).trim().toUpperCase();
  if (normalized === 'TRUE') {
    return { valid: true, value: true };
  }
  if (normalized === 'FALSE') {
    return { valid: true, value: false };
  }
  return {
    valid: false,
    error: 'Config "' + key + '" must be TRUE or FALSE, got "' + raw + '".',
  };
}

/**
 * Parses a sheet cell value as a bounded integer.
 * @param {*} raw
 * @param {string} key
 * @param {number} min
 * @param {number} max
 * @return {{ valid: boolean, value?: number, error?: string }}
 */
function parseConfigInteger(raw, key, min, max) {
  var str = String(raw === null || raw === undefined ? '' : raw).trim();
  if (!/^-?\d+$/.test(str)) {
    return {
      valid: false,
      error: 'Config "' + key + '" must be an integer, got "' + raw + '".',
    };
  }
  var num = parseInt(str, 10);
  if (num < min || num > max) {
    return {
      valid: false,
      error: 'Config "' + key + '" must be between ' + min + ' and ' + max + ', got ' + num + '.',
    };
  }
  return { valid: true, value: num };
}

/**
 * Validates an optional email string.
 * @param {*} raw
 * @param {string} key
 * @return {{ valid: boolean, value?: string, error?: string }}
 */
function parseConfigOptionalEmail(raw, key) {
  var email = String(raw === null || raw === undefined ? '' : raw).trim();
  if (!email) {
    return { valid: true, value: '' };
  }
  if (!EMAIL_REGEX.test(email)) {
    return {
      valid: false,
      error: 'Config "' + key + '" is not a valid email address: "' + email + '".',
    };
  }
  return { valid: true, value: email };
}

/**
 * Reads and validates all entries from the Config tab.
 * Falls back to safe defaults on missing or invalid entries while reporting errors.
 * @return {{ config: Object<string, *>, valid: boolean, errors: string[] }}
 */
function validateConfig() {
  var rows = readRowsAsObjects(SHEET_NAMES.CONFIG);
  var rawMap = {};
  var errors = [];

  for (var i = 0; i < rows.length; i++) {
    var key = String(rows[i].data.key || '').trim();
    if (!key) {
      continue;
    }
    if (Object.prototype.hasOwnProperty.call(rawMap, key)) {
      errors.push('Duplicate Config key "' + key + '" on row ' + rows[i].rowNumber + '.');
    } else {
      rawMap[key] = rows[i].data.value;
    }
  }

  var parsedConfig = {};
  for (var d = 0; d < CONFIG_DEFAULTS.length; d++) {
    var def = CONFIG_DEFAULTS[d];
    var hasKey = Object.prototype.hasOwnProperty.call(rawMap, def.key);
    var rawVal = hasKey ? rawMap[def.key] : def.value;
    if (!hasKey) {
      errors.push('Missing Config key "' + def.key + '"; using default "' + def.value + '".');
    }

    var parsed;
    if (def.type === 'boolean') {
      parsed = parseConfigBoolean(rawVal, def.key);
      parsedConfig[def.key] = parsed.valid
        ? parsed.value
        : parseConfigBoolean(def.value, def.key).value;
    } else if (def.type === 'int') {
      parsed = parseConfigInteger(rawVal, def.key, def.min, def.max);
      parsedConfig[def.key] = parsed.valid ? parsed.value : parseInt(def.value, 10);
    } else {
      parsed = parseConfigOptionalEmail(rawVal, def.key);
      parsedConfig[def.key] = parsed.valid ? parsed.value : def.value;
    }

    if (!parsed.valid) {
      errors.push(parsed.error);
    }
  }

  return {
    config: parsedConfig,
    valid: errors.length === 0,
    errors: errors,
  };
}

/**
 * Returns the validated configuration object (with safe defaults if any cell is invalid).
 * @return {Object<string, *>}
 */
function getConfig() {
  return validateConfig().config;
}

/**
 * Updates or inserts a configuration key in the Config tab after validation.
 * @param {string} key
 * @param {*} value
 * @return {Object<string, *>} Updated validated config object
 */
function setConfigValue(key, value) {
  var def = null;
  for (var i = 0; i < CONFIG_DEFAULTS.length; i++) {
    if (CONFIG_DEFAULTS[i].key === key) {
      def = CONFIG_DEFAULTS[i];
      break;
    }
  }
  if (!def) {
    throw new Error('Unknown Config key: ' + key);
  }

  var check;
  var serialized;
  if (def.type === 'boolean') {
    check = parseConfigBoolean(value, key);
    serialized = check.valid && check.value ? 'TRUE' : 'FALSE';
  } else if (def.type === 'int') {
    check = parseConfigInteger(value, key, def.min, def.max);
    serialized = String(check.value);
  } else {
    check = parseConfigOptionalEmail(value, key);
    serialized = check.value;
  }

  if (!check.valid) {
    throw new Error(check.error);
  }

  var rows = readRowsAsObjects(SHEET_NAMES.CONFIG);
  for (var r = 0; r < rows.length; r++) {
    if (String(rows[r].data.key || '').trim() === key) {
      updateRowFields(SHEET_NAMES.CONFIG, rows[r].rowNumber, { value: serialized });
      return getConfig();
    }
  }

  appendObjects(SHEET_NAMES.CONFIG, [
    { key: key, value: serialized, description: def.description },
  ]);
  return getConfig();
}
