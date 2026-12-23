const { handler } = require('../netlify/functions/api');

module.exports = async (req, res) => {
  try {
    let rawBody = '';
    if (req.body !== undefined && req.body !== null) {
      rawBody = typeof req.body === 'string' ? req.body : JSON.stringify(req.body);
    } else {
      rawBody = await new Promise((resolve) => {
        let data = '';
        req.on('data', (chunk) => (data += chunk));
        req.on('end', () => resolve(data));
      });
    }

    const result = await handler({
      path: req.url || '/api',
      httpMethod: req.method || 'POST',
      body: rawBody || null,
    });

    const headers = result.headers || {};
    Object.entries(headers).forEach(([k, v]) => res.setHeader(k, v));
    res.statusCode = result.statusCode || 200;
    res.end(result.body || '');
  } catch (err) {
    res.statusCode = 500;
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.end(JSON.stringify({ ok: false, error: err.message }));
  }
};
