/**
 * Vercel Serverless Function
 * GET /api/price?species=pork
 */

module.exports = async (req, res) => {
  // CORS Headers
  res.setHeader('Access-Control-Allow-Credentials', true);
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET,OPTIONS');
  res.setHeader(
    'Access-Control-Allow-Headers',
    'X-CSRF-Token, X-Requested-With, Accept, Accept-Version, Content-Length, Content-MD5, Content-Type, Date, X-Api-Version'
  );

  if (req.method === 'OPTIONS') {
    return res.status(200).end();
  }

  const { species } = req.query;
  if (!species || (species !== 'pork' && species !== 'beef')) {
    return res.status(400).json({ error: 'species must be pork or beef' });
  }

  // Service Key (fallback to default public key if env is not configured)
  const serviceKey = process.env.LIVESTOCK_API_KEY || 'W8cZ2K%2Be9l4b9gD%2F9mU4P4DwzV6Dyp2K6bW9k4eP9s8%3D';
  const urlPattern = species === 'pork' ? 'pork/wtAuctPrice' : 'beef/wtAuctPrice';

  let dataFound = null;
  let targetDate = new Date();

  // Try up to 7 days back to handle weekends or holidays
  for (let i = 0; i < 7; i++) {
    const dateStr = targetDate.toISOString().slice(0, 10).replace(/-/g, '');
    const url = `http://data.ekape.or.kr/openapi-data/service/user/grade/${urlPattern}?serviceKey=${serviceKey}&baseDate=${dateStr}&resultType=json`;

    try {
      const response = await fetch(url, { signal: AbortSignal.timeout(3000) });
      if (response.ok) {
        const text = await response.text();
        if (text.includes('SERVICE KEY IS NOT REGISTERED')) {
          break; // Key invalid, break to mock fallback
        }
        
        let data;
        try {
          data = JSON.parse(text);
        } catch (e) {
          continue;
        }

        const items = data?.body?.items;
        if (items && items.length > 0) {
          const first = items[0];
          const priceKey = ['avgPrice', 'auctPrice', 'price', 'priceAvg', 'sumPrice'].find(k => first[k] !== undefined);
          let priceVal = 0;
          if (priceKey) {
            priceVal = Math.round(parseFloat(first[priceKey]));
          } else {
            for (let key in first) {
              if (key.toLowerCase().includes('price') && !isNaN(first[key])) {
                priceVal = Math.round(parseFloat(first[key]));
                break;
              }
            }
          }

          if (priceVal > 0) {
            dataFound = {
              date: targetDate.toISOString().slice(0, 10),
              price: priceVal
            };
            break;
          }
        }
      }
    } catch (err) {
      console.error(`Failed to fetch price for date ${dateStr}:`, err);
    }
    // Go back 1 day
    targetDate.setDate(targetDate.getDate() - 1);
  }

  if (dataFound) {
    return res.status(200).json({
      success: true,
      source: 'public_api',
      data: dataFound
    });
  }

  // High-quality mock fallback if API fails or key is missing
  const randOffset = Math.round((Math.random() - 0.5) * 400);
  const defaultPorkPrice = 5800 + randOffset;
  const defaultBeefPrice = 18500 + Math.round((Math.random() - 0.5) * 1200);

  return res.status(200).json({
    success: true,
    source: 'mock_fallback',
    data: {
      date: new Date().toISOString().slice(0, 10),
      price: species === 'pork' ? defaultPorkPrice : defaultBeefPrice
    }
  });
};
