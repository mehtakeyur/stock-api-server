// server.js
const express = require('express');
const cors = require('cors');
const XLSX = require('xlsx');
const axios = require('axios');
const path = require('path');

const app = express();
const PORT = process.env.PORT || 5000;

app.use(cors({
  origin: '*',
  methods: ['GET', 'POST', 'PUT', 'DELETE'],
  allowedHeaders: ['Content-Type', 'Authorization']
}));

app.use(express.json());

// Load EQUITY_L.xlsx
const workbookPath = path.join(__dirname, 'EQUITY_L.xlsx');
const workbook = XLSX.readFile(workbookPath);
const sheet = workbook.Sheets[workbook.SheetNames[0]];
const equities = XLSX.utils.sheet_to_json(sheet);

console.log(`Loaded ${equities.length} equities from ${workbookPath}`);

// Cache with longer TTL
const cache = new Map();
const CACHE_TTL_MS = 30 * 1000; // 30 seconds

function getCached(key) {
  const item = cache.get(key);
  if (!item) return null;
  if (Date.now() - item.ts > CACHE_TTL_MS) {
    cache.delete(key);
    return null;
  }
  return item.data;
}

function setCached(key, data) {
  cache.set(key, { data, ts: Date.now() });
}

function normalizeSymbol(raw) {
  if (!raw) return '';
  let s = String(raw).trim().toUpperCase();
  s = s.replace(/\.NS$|\.BO$|\.BSE$|\.NSE$/i, '');
  return s;
}

// IMPROVED: Better Yahoo Finance data fetching with fallback
async function fetchYahooData(yahooSymbol, useBackup = false) {
  try {
    // Try both .NS and .BO suffixes if original fails
    const symbolsToTry = useBackup 
      ? [yahooSymbol.replace('.NS', '.BO')] 
      : [yahooSymbol];
    
    for (const sym of symbolsToTry) {
      try {
        // Use 1-day range with 1-minute interval for most recent data
        const url = `https://query1.finance.yahoo.com/v8/finance/chart/${encodeURIComponent(sym)}?interval=1m&range=1d`;
        const response = await axios.get(url, { 
          timeout: 8000,
          headers: {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
          }
        });
        
        const result = response.data?.chart?.result?.[0];
        
        if (!result || !result.meta) {
          console.log(`No valid result for ${sym}`);
          continue;
        }
        
        const meta = result.meta;
        
        // Get the most accurate current price
        let price = meta.regularMarketPrice;
        
        // If regularMarketPrice not available, get last close price
        if (!price || price === 0) {
          const quotes = result.indicators?.quote?.[0];
          const closes = quotes?.close || [];
          
          // Get last non-null close price
          for (let i = closes.length - 1; i >= 0; i--) {
            if (closes[i] != null && closes[i] > 0) {
              price = closes[i];
              break;
            }
          }
        }
        
        // Get previous close
        let previousClose = meta.chartPreviousClose || meta.previousClose;
        
        // Fallback if previousClose not available
        if (!previousClose || previousClose === 0) {
          previousClose = price;
        }
        
        // Validate data makes sense
        if (!price || price <= 0) {
          console.log(`Invalid price for ${sym}: ${price}`);
          continue;
        }
        
        console.log(`✓ Fetched ${sym}: ₹${price.toFixed(2)} (prev: ₹${previousClose.toFixed(2)})`);
        
        return { 
          price, 
          previousClose,
          symbol: sym,
          meta: meta // Include meta for additional info
        };
      } catch (err) {
        console.log(`Failed to fetch ${sym}: ${err.message}`);
        continue;
      }
    }
    
    return null;
  } catch (error) {
    console.error('fetchYahooData error:', error.message);
    return null;
  }
}

// Health check
app.get('/', (req, res) => {
  res.json({ 
    status: 'ok', 
    message: 'Stock API Server is running',
    equitiesCount: equities.length,
    cacheSize: cache.size
  });
});

// Full equity list
app.get('/api/equities', (req, res) => {
  console.log('Fetching equities list');
  res.json(equities);
});

// Market Indices
app.get('/api/indices', async (req, res) => {
  try {
    console.log('Fetching market indices...');
    
    const indicesConfig = [
      { symbol: '^NSEI', name: 'Nifty 50', displaySymbol: 'NIFTY' },
      { symbol: '^BSESN', name: 'Sensex', displaySymbol: 'SENSEX' },
      { symbol: '^NSEBANK', name: 'Bank Nifty', displaySymbol: 'BANKNIFTY' }
    ];
    
    const cacheKey = 'market_indices';
    const cached = getCached(cacheKey);
    if (cached) {
      console.log('Returning cached indices');
      return res.json(cached);
    }
    
    const indicesPromises = indicesConfig.map(async (index) => {
      try {
        const data = await fetchYahooData(index.symbol);
        
        if (!data || data.price === null) {
          console.log(`Failed to fetch ${index.name}`);
          return null;
        }
        
        const price = Number(data.price);
        const previousClose = data.previousClose || price;
        const change = price - previousClose;
        const changePercent = (change / previousClose) * 100;
        
        return {
          symbol: index.displaySymbol,
          name: index.name,
          price: Number(price.toFixed(2)),
          change: Number(change.toFixed(2)),
          changePercent: Number(changePercent.toFixed(2))
        };
      } catch (error) {
        console.error(`Error fetching ${index.name}:`, error.message);
        return null;
      }
    });
    
    const indicesResults = await Promise.all(indicesPromises);
    const validIndices = indicesResults.filter(index => index !== null);
    
    if (validIndices.length === 0) {
      return res.status(502).json({ error: 'Failed to fetch indices data' });
    }
    
    setCached(cacheKey, validIndices);
    console.log(`✓ Fetched ${validIndices.length} indices`);
    return res.json(validIndices);
    
  } catch (error) {
    console.error('Error in /api/indices:', error.message);
    return res.status(500).json({ error: 'Internal server error', details: error.message });
  }
});

// Price endpoint - FIXED
app.get('/api/price/:symbol', async (req, res) => {
  try {
    const raw = req.params.symbol;
    const symbol = normalizeSymbol(raw);
    
    console.log(`Fetching price for: ${symbol}`);

    const eq = equities.find(e => String(e.SYMBOL).toUpperCase() === symbol);

    if (!eq) {
      console.log(`Symbol not found: ${symbol}`);
      return res.status(404).json({ error: 'Symbol not found in equity list' });
    }

    const yahooSymbol = `${symbol}.NS`;
    const cacheKey = `price_${yahooSymbol}`;

    // Check cache
    const cached = getCached(cacheKey);
    if (cached) {
      console.log(`Cache hit for ${symbol}`);
      return res.json(cached);
    }

    // Fetch from Yahoo - try .NS first, then .BO
    let data = await fetchYahooData(yahooSymbol);
    
    if (!data || !data.price) {
      // Try BSE (.BO) as fallback
      data = await fetchYahooData(yahooSymbol, true);
    }

    if (!data || data.price === null || data.price <= 0) {
      console.log(`No valid price data for ${symbol}`);
      return res.status(502).json({ 
        error: 'Failed to fetch live price',
        symbol: symbol,
        suggestion: 'This stock may not be actively traded or symbol may be incorrect'
      });
    }

    const price = Number(data.price);
    const previousClose = data.previousClose || price;
    const change = Number((price - previousClose).toFixed(2));
    const changePercent = Number(((change / previousClose) * 100).toFixed(2));

    const responseData = {
      symbol,
      price: Number(price.toFixed(2)),
      change,
      changePercent,
      previousClose: Number(previousClose.toFixed(2)),
      company: eq['NAME OF COMPANY'] || '',
      series: eq['SERIES'] || ''
    };

    // Cache the result
    setCached(cacheKey, responseData);
    
    console.log(`✓ ${symbol}: ₹${price.toFixed(2)} (${change >= 0 ? '+' : ''}${change})`);

    return res.json(responseData);
  } catch (err) {
    console.error('Error in /api/price/:symbol', err.message);
    return res.status(500).json({ error: 'Internal server error', details: err.message });
  }
});

// Detailed quote - FIXED
app.get('/api/quote/:symbol', async (req, res) => {
  try {
    const raw = req.params.symbol;
    const symbol = normalizeSymbol(raw);
    
    console.log(`Fetching detailed quote for: ${symbol}`);

    const eq = equities.find(e => String(e.SYMBOL).toUpperCase() === symbol);
    if (!eq) {
      return res.status(404).json({ error: 'Symbol not found' });
    }

    const yahooSymbol = `${symbol}.NS`;
    const cacheKey = `quote_${yahooSymbol}`;
    
    const cached = getCached(cacheKey);
    if (cached) {
      console.log(`Cache hit for quote ${symbol}`);
      return res.json(cached);
    }

    // Fetch 1 year data for better metrics
    const url = `https://query1.finance.yahoo.com/v8/finance/chart/${encodeURIComponent(yahooSymbol)}?interval=1d&range=1y`;
    const response = await axios.get(url, { 
      timeout: 10000,
      headers: {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
      }
    });
    
    const result = response.data?.chart?.result?.[0];
    
    if (!result || !result.meta) {
      return res.status(502).json({ error: 'Failed to fetch quote data' });
    }

    const meta = result.meta;
    const quote = result.indicators?.quote?.[0] || {};
    
    // Current price
    const price = meta.regularMarketPrice || meta.previousClose;
    const previousClose = meta.chartPreviousClose || meta.previousClose || price;
    const change = price - previousClose;
    const changePercent = (change / previousClose) * 100;
    
    // Today's data
    const opens = quote.open || [];
    const highs = quote.high || [];
    const lows = quote.low || [];
    
    // Get most recent valid values
    let todayOpen = opens[opens.length - 1] || price;
    let todayHigh = price;
    let todayLow = price;
    
    // Get today's high/low from most recent data
    const recentCount = Math.min(10, highs.length); // Last 10 data points
    if (highs.length > 0) {
      const recentHighs = highs.slice(-recentCount).filter(v => v != null && v > 0);
      if (recentHighs.length > 0) todayHigh = Math.max(...recentHighs);
    }
    if (lows.length > 0) {
      const recentLows = lows.slice(-recentCount).filter(v => v != null && v > 0);
      if (recentLows.length > 0) todayLow = Math.min(...recentLows);
    }
    
    // 52-week high/low from all data
    const validHighs = highs.filter(v => v != null && v > 0);
    const validLows = lows.filter(v => v != null && v > 0);
    
    const high52Week = validHighs.length > 0 ? Math.max(...validHighs) : price * 1.2;
    const low52Week = validLows.length > 0 ? Math.min(...validLows) : price * 0.8;

    const detailedQuote = {
      symbol,
      company: eq['NAME OF COMPANY'] || '',
      price: Number(price.toFixed(2)),
      change: Number(change.toFixed(2)),
      changePercent: Number(changePercent.toFixed(2)),
      previousClose: Number(previousClose.toFixed(2)),
      open: Number(todayOpen.toFixed(2)),
      high: Number(todayHigh.toFixed(2)),
      low: Number(todayLow.toFixed(2)),
      high52Week: Number(high52Week.toFixed(2)),
      low52Week: Number(low52Week.toFixed(2)),
      marketCap: eq.marketCap || 'N/A',
      pe: 'N/A',
      dividendYield: 'N/A',
      series: eq['SERIES'] || 'EQ'
    };

    setCached(cacheKey, detailedQuote);
    console.log(`✓ Quote for ${symbol}: ₹${price.toFixed(2)}`);
    
    return res.json(detailedQuote);
  } catch (err) {
    console.error('Error in /api/quote/:symbol', err.message);
    return res.status(500).json({ error: 'Internal server error', details: err.message });
  }
});

// Historical data
app.get('/api/history/:symbol', async (req, res) => {
  try {
    const raw = req.params.symbol;
    const symbol = normalizeSymbol(raw);
    const days = parseInt(req.query.days) || 1;
    
    console.log(`Fetching ${days} days history for: ${symbol}`);

    const yahooSymbol = `${symbol}.NS`;
    
    let range = '1d';
    let interval = '5m';
    if (days <= 1) { range = '1d'; interval = '5m'; }
    else if (days <= 5) { range = '5d'; interval = '15m'; }
    else if (days <= 30) { range = '1mo'; interval = '1d'; }
    else if (days <= 180) { range = '6mo'; interval = '1d'; }
    else if (days <= 365) { range = '1y'; interval = '1wk'; }
    else { range = 'max'; interval = '1mo'; }
    
    const url = `https://query1.finance.yahoo.com/v8/finance/chart/${encodeURIComponent(yahooSymbol)}?interval=${interval}&range=${range}`;
    const response = await axios.get(url, { 
      timeout: 10000,
      headers: {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
      }
    });
    
    const result = response.data?.chart?.result?.[0];
    
    if (!result) {
      return res.status(502).json({ error: 'Failed to fetch historical data' });
    }

    const timestamps = result.timestamp || [];
    const closes = result.indicators?.quote?.[0]?.close || [];
    
    const history = timestamps.map((ts, i) => {
      if (closes[i] == null || closes[i] <= 0) return null;
      
      return {
        time: new Date(ts * 1000).toLocaleString('en-IN', { 
          month: 'short', 
          day: 'numeric', 
          hour: interval.includes('m') ? '2-digit' : undefined,
          minute: interval.includes('m') ? '2-digit' : undefined
        }),
        date: new Date(ts * 1000).toISOString().split('T')[0],
        price: Number(closes[i].toFixed(2))
      };
    }).filter(h => h !== null);
    
    console.log(`✓ Fetched ${history.length} data points for ${symbol}`);
    return res.json(history);
  } catch (err) {
    console.error('Error in /api/history/:symbol', err.message);
    return res.status(500).json({ error: 'Internal server error', details: err.message });
  }
});

// Start server
app.listen(PORT, () => {
  console.log(`\n${'='.repeat(60)}`);
  console.log(`  Stock Market API Server - Running on Port ${PORT}`);
  console.log(`${'='.repeat(60)}`);
  console.log('\n✓ Available Endpoints:');
  console.log(`  GET  http://localhost:${PORT}/`);
  console.log(`  GET  http://localhost:${PORT}/api/equities`);
  console.log(`  GET  http://localhost:${PORT}/api/indices`);
  console.log(`  GET  http://localhost:${PORT}/api/price/:symbol`);
  console.log(`  GET  http://localhost:${PORT}/api/quote/:symbol`);
  console.log(`  GET  http://localhost:${PORT}/api/history/:symbol?days=30`);
  console.log('\n📊 Examples:');
  console.log(`  http://localhost:${PORT}/api/price/TCS`);
  console.log(`  http://localhost:${PORT}/api/quote/RELIANCE`);
  console.log(`  http://localhost:${PORT}/api/history/INFY?days=10`);
  console.log(`${'='.repeat(60)}\n`);
});