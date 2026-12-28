
import 'dotenv/config';
import express from 'express';
import session from 'express-session';
import helmet from 'helmet';
import compression from 'compression';
import rateLimit from 'express-rate-limit';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const app = express();
const port = Number(process.env.PORT || 3001);
const production = process.env.NODE_ENV === 'production';

const scriptUrl = process.env.APPS_SCRIPT_URL || '';
const apiSecret = process.env.PF_API_SECRET || '';
const dashboardPassword = process.env.DASHBOARD_PASSWORD || '';
const sessionSecret = process.env.SESSION_SECRET || '';

if (
  production &&
  (
    !scriptUrl ||
    !apiSecret ||
    !dashboardPassword ||
    sessionSecret.length < 32
  )
) {
  throw new Error(
    'Missing required production environment variables: APPS_SCRIPT_URL, PF_API_SECRET, DASHBOARD_PASSWORD, SESSION_SECRET (32+ chars).'
  );
}

app.set('trust proxy', 1);

app.use(helmet({ contentSecurityPolicy: false }));
app.use(compression());
app.use(express.json({ limit: '100kb' }));

app.use(
  session({
    name: 'financeos.sid',
    secret: sessionSecret || 'local-development-only-change-me',
    resave: false,
    saveUninitialized: false,
    cookie: {
      httpOnly: true,
      secure: production,
      sameSite: 'lax',
      maxAge: 8 * 60 * 60 * 1000
    }
  })
);

const loginLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  limit: 10,
  standardHeaders: true,
  legacyHeaders: false
});

const authenticated = (
  req: express.Request,
  res: express.Response,
  next: express.NextFunction
) => {
  if ((req.session as any).authenticated) {
    return next();
  }

  return res.status(401).json({
    ok: false,
    error: 'Authentication required.'
  });
};

// API health check
app.get('/api/health', (_req, res) => {
  res.json({
    ok: true,
    service: 'financeos'
  });
});

// Authentication status
app.get('/api/auth/status', (req, res) => {
  res.json({
    authenticated: Boolean((req.session as any).authenticated)
  });
});

// Login
app.post('/api/auth/login', loginLimiter, (req, res) => {
  if (!dashboardPassword) {
    return res.status(503).json({
      ok: false,
      error: 'Dashboard password is not configured.'
    });
  }

  const supplied = String(req.body?.password || '');

  if (supplied.length > 256 || supplied !== dashboardPassword) {
    return res.status(401).json({
      ok: false,
      error: 'Incorrect password.'
    });
  }

  req.session.regenerate((err) => {
    if (err) {
      return res.status(500).json({
        ok: false,
        error: 'Could not create session.'
      });
    }

    (req.session as any).authenticated = true;

    return res.json({ ok: true });
  });
});

// Logout
app.post('/api/auth/logout', (req, res) => {
  req.session.destroy(() => {
    res.clearCookie('financeos.sid');
    res.json({ ok: true });
  });
});

// Google Apps Script data API
app.post('/api/data/:action', authenticated, async (req, res) => {
  try {
    if (!scriptUrl || !apiSecret) {
      return res.status(503).json({
        ok: false,
        error: 'Apps Script API is not configured on the server.'
      });
    }

    const allowed = [
      'dashboard',
      'cashFlow',
      'expenses',
      'investments',
      'netWorthHistory',
      'loans',
      'goals'
    ];

    const action = String(req.params.action);

    if (!allowed.includes(action)) {
      return res.status(404).json({
        ok: false,
        error: 'Unknown data action.'
      });
    }

    const response = await fetch(scriptUrl, {
      method: 'POST',
      redirect: 'follow',
      headers: {
        'Content-Type': 'text/plain;charset=utf-8'
      },
      body: JSON.stringify({
        token: apiSecret,
        action,
        params: req.body?.params || {}
      }),
      signal: AbortSignal.timeout(30000)
    });

    if (!response.ok) {
      throw new Error(`Apps Script returned HTTP ${response.status}`);
    }

    const payload = await response.json() as any;

    if (!payload?.ok) {
      return res.status(
        payload?.error === 'Unauthorized.' ? 502 : 400
      ).json({
        ok: false,
        error: payload?.error || 'Apps Script request failed.'
      });
    }

    return res.json(payload);

  } catch (e) {
    console.error('Data API failure:', e);

    return res.status(502).json({
      ok: false,
      error: e instanceof Error
        ? e.message
        : 'Data service unavailable.'
    });
  }
});

// Serve React frontend in both local and production environments
const here = path.dirname(fileURLToPath(import.meta.url));
const dist = path.resolve(here, '../dist');

app.use(
  express.static(dist, {
    index: false,
    maxAge: production ? '1h' : 0
  })
);

// React application fallback
app.use((req, res, next) => {
  if (req.method !== 'GET') {
    return next();
  }

  if (req.path.startsWith('/api/')) {
    return res.status(404).json({
      ok: false,
      error: 'Not found.'
    });
  }

  res.sendFile(path.join(dist, 'index.html'), (err) => {
    if (err) {
      next(err);
    }
  });
});

app.listen(port, () => {
  console.log(`FinanceOS server listening on ${port}`);
});
