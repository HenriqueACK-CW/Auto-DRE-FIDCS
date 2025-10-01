/**
 * Utility functions for the Apps Script project
 */

/**
 * Logger utility with Context7 integration
 */
class Logger {
  constructor(context = 'General') {
    this.context = context;
  }
  
  log(message, data = null) {
    const timestamp = new Date().toISOString();
    const logEntry = {
      timestamp,
      context: this.context,
      message,
      data
    };
    
    console.log(logEntry);
    
    // Optional: Save to spreadsheet log
    if (MAIN_CONFIG.SAVE_LOGS) {
      this.saveToSheet(logEntry);
    }
  }
  
  error(message, error = null) {
    const timestamp = new Date().toISOString();
    const logEntry = {
      timestamp,
      context: this.context,
      level: 'ERROR',
      message,
      error: error ? error.toString() : null,
      stack: error && error.stack ? error.stack : null
    };
    
    console.error(logEntry);
    
    // Optional: Send error notification
    if (MAIN_CONFIG.SEND_ERROR_EMAILS) {
      this.sendErrorEmail(logEntry);
    }
  }
  
  saveToSheet(logEntry) {
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      let sheet = ss.getSheetByName('Logs');
      
      if (!sheet) {
        sheet = ss.insertSheet('Logs');
        sheet.appendRow(['Timestamp', 'Context', 'Level', 'Message', 'Data']);
      }
      
      sheet.appendRow([
        logEntry.timestamp,
        logEntry.context,
        logEntry.level || 'INFO',
        logEntry.message,
        JSON.stringify(logEntry.data)
      ]);
    } catch (e) {
      console.error('Failed to save log to sheet:', e);
    }
  }
  
  sendErrorEmail(logEntry) {
    try {
      const recipient = Session.getActiveUser().getEmail();
      const subject = `Apps Script Error: ${logEntry.context}`;
      const body = `
Error occurred at: ${logEntry.timestamp}
Context: ${logEntry.context}
Message: ${logEntry.message}
Error: ${logEntry.error}
Stack: ${logEntry.stack}
      `;
      
      MailApp.sendEmail(recipient, subject, body);
    } catch (e) {
      console.error('Failed to send error email:', e);
    }
  }
}

/**
 * Cache manager for API responses
 */
class CacheManager {
  constructor(cacheTime = 3600) { // Default 1 hour
    this.cache = CacheService.getScriptCache();
    this.cacheTime = cacheTime;
  }
  
  get(key) {
    const cached = this.cache.get(key);
    if (cached) {
      try {
        return JSON.parse(cached);
      } catch (e) {
        return cached;
      }
    }
    return null;
  }
  
  set(key, value) {
    const toCache = typeof value === 'object' ? JSON.stringify(value) : value;
    this.cache.put(key, toCache, this.cacheTime);
  }
  
  remove(key) {
    this.cache.remove(key);
  }
  
  clear() {
    // Note: This clears all cache, use with caution
    this.cache.removeAll([]);
  }
}

/**
 * API client for external requests
 */
class ApiClient {
  constructor(baseUrl, headers = {}) {
    this.baseUrl = baseUrl;
    this.headers = headers;
    this.cache = new CacheManager();
    this.logger = new Logger('ApiClient');
  }
  
  async get(endpoint, params = {}, useCache = true) {
    const url = this.buildUrl(endpoint, params);
    const cacheKey = `GET_${url}`;
    
    // Check cache first
    if (useCache) {
      const cached = this.cache.get(cacheKey);
      if (cached) {
        this.logger.log('Returning cached response', { url });
        return cached;
      }
    }
    
    try {
      const options = {
        method: 'GET',
        headers: this.headers,
        muteHttpExceptions: true
      };
      
      const response = UrlFetchApp.fetch(url, options);
      const responseCode = response.getResponseCode();
      
      if (responseCode === 200) {
        const data = JSON.parse(response.getContentText());
        
        // Cache successful response
        if (useCache) {
          this.cache.set(cacheKey, data);
        }
        
        return data;
      } else {
        throw new Error(`API request failed with status ${responseCode}`);
      }
    } catch (error) {
      this.logger.error('API GET request failed', error);
      throw error;
    }
  }
  
  async post(endpoint, data) {
    const url = this.baseUrl + endpoint;
    
    try {
      const options = {
        method: 'POST',
        headers: {
          ...this.headers,
          'Content-Type': 'application/json'
        },
        payload: JSON.stringify(data),
        muteHttpExceptions: true
      };
      
      const response = UrlFetchApp.fetch(url, options);
      const responseCode = response.getResponseCode();
      
      if (responseCode === 200 || responseCode === 201) {
        return JSON.parse(response.getContentText());
      } else {
        throw new Error(`API request failed with status ${responseCode}`);
      }
    } catch (error) {
      this.logger.error('API POST request failed', error);
      throw error;
    }
  }
  
  buildUrl(endpoint, params) {
    let url = this.baseUrl + endpoint;
    
    if (Object.keys(params).length > 0) {
      const queryString = Object.entries(params)
        .map(([key, value]) => `${encodeURIComponent(key)}=${encodeURIComponent(value)}`)
        .join('&');
      url += '?' + queryString;
    }
    
    return url;
  }
}

/**
 * Data validator
 */
class Validator {
  static email(email) {
    const re = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    return re.test(email);
  }
  
  static url(url) {
    try {
      new URL(url);
      return true;
    } catch (e) {
      return false;
    }
  }
  
  static required(value) {
    return value !== null && value !== undefined && value !== '';
  }
  
  static minLength(value, min) {
    return value && value.length >= min;
  }
  
  static maxLength(value, max) {
    return !value || value.length <= max;
  }
  
  static number(value) {
    return !isNaN(value) && isFinite(value);
  }
  
  static integer(value) {
    return this.number(value) && Number.isInteger(Number(value));
  }
  
  static positive(value) {
    return this.number(value) && Number(value) > 0;
  }
  
  static date(value) {
    const date = new Date(value);
    return date instanceof Date && !isNaN(date);
  }
}

/**
 * Batch processor for handling large datasets
 */
class BatchProcessor {
  constructor(batchSize = 100) {
    this.batchSize = batchSize;
    this.logger = new Logger('BatchProcessor');
  }
  
  async processBatches(items, processFunction, onProgress = null) {
    const results = [];
    const totalBatches = Math.ceil(items.length / this.batchSize);
    
    for (let i = 0; i < totalBatches; i++) {
      const start = i * this.batchSize;
      const end = Math.min(start + this.batchSize, items.length);
      const batch = items.slice(start, end);
      
      try {
        const batchResults = await processFunction(batch, i);
        results.push(...batchResults);
        
        if (onProgress) {
          onProgress({
            currentBatch: i + 1,
            totalBatches,
            processedItems: end,
            totalItems: items.length,
            percentage: Math.round((end / items.length) * 100)
          });
        }
        
        // Add a small delay to prevent quota issues
        Utilities.sleep(100);
        
      } catch (error) {
        this.logger.error(`Batch ${i + 1} failed`, error);
        throw error;
      }
    }
    
    return results;
  }
}

/**
 * Rate limiter for API calls
 */
class RateLimiter {
  constructor(maxRequests = 10, perSeconds = 60) {
    this.maxRequests = maxRequests;
    this.perSeconds = perSeconds;
    this.requests = [];
  }
  
  async throttle() {
    const now = Date.now();
    const cutoff = now - (this.perSeconds * 1000);
    
    // Remove old requests
    this.requests = this.requests.filter(time => time > cutoff);
    
    // Check if we need to wait
    if (this.requests.length >= this.maxRequests) {
      const oldestRequest = this.requests[0];
      const waitTime = (oldestRequest + (this.perSeconds * 1000)) - now;
      
      if (waitTime > 0) {
        Utilities.sleep(waitTime);
      }
      
      // Remove the oldest request after waiting
      this.requests.shift();
    }
    
    // Add current request
    this.requests.push(Date.now());
  }
}

/**
 * Normalize string for comparison (remove accents, uppercase)
 */
function normalizeString(str) {
  return String(str || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase()
    .trim();
}

/**
 * Parse loose number formats
 */
function parseLooseNumber(s) {
  const t = String(s || '').replace(/\s+/g, '').replace(/[^\d.,\-()]/g, '');
  if (!t) return null;
  
  const hasComma = t.includes(',');
  const hasDot = t.includes('.');
  let num;
  
  if (hasComma && hasDot) {
    num = Number(t.replace(/\./g, '').replace(',', '.'));
  } else if (hasComma) {
    num = Number(t.replace(/\./g, '').replace(',', '.'));
  } else {
    num = Number(t);
  }
  
  if (isNaN(num)) return null;
  
  // Handle parentheses as negative
  if (/^\(.*\)$/.test(t) || /^-/.test(t)) {
    num = Math.abs(num);
  }
  
  return num;
}

/**
 * Convert number to string with 2 decimal places
 */
function formatNumber(v) {
  return (v || 0).toFixed(2);
}

/**
 * Export utilities for use in other scripts
 * In Google Apps Script, all .gs files share global scope
 */
const Utils = {
  Logger,
  CacheManager,
  ApiClient,
  Validator,
  BatchProcessor,
  RateLimiter,
  normalizeString,
  parseLooseNumber,
  formatNumber
};

// Also make classes available globally for Google Apps Script
// This ensures compatibility whether accessed via Utils.ClassName or ClassName
if (typeof global !== 'undefined') {
  global.Utils = Utils;
  global.Logger = Logger;
  global.CacheManager = CacheManager;
  global.ApiClient = ApiClient;
  global.Validator = Validator;
  global.BatchProcessor = BatchProcessor;
  global.RateLimiter = RateLimiter;
}
