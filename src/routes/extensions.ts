// extensions.ts — vendor extension, loaded by app.ts at runtime if present.
// app.ts does: `const extModule = await import('./routes/extensions.js')`
// and mounts `extRoutes` at /api/outlook. Upstream .gitignore lists this file
// as an optional vendor extension, so adding it never conflicts on upgrade.
//
// Only read-only endpoints live here. No writes, no schema changes.

import { Hono } from 'hono';
import { allRows, getDb } from '../db.js';
import { requireAdmin, type AdminEnv } from './admin.js';

export const extRoutes = new Hono<AdminEnv>();

extRoutes.use('/ext/*', requireAdmin);

/**
 * GET /api/outlook/ext/credentials
 *
 * The accounts table keeps the password side of an imported credential line
 * (`email----password----clientId----refreshToken`), but no shipped route will
 * hand it back once the account has a refresh token: /outlook/oauth/password
 * answers 409 "not completable via OAuth" for exactly the accounts an operator
 * actually uses. This endpoint answers the plain question — "what is the
 * password I imported" — for an admin, without touching OAuth state.
 */
extRoutes.get('/ext/credentials', (c) => {
  const rows = allRows<{ email: string; password: string }>(
    getDb(),
    `SELECT email, COALESCE(password, '') AS password FROM outlook_accounts ORDER BY email`,
  );
  return c.json({ credentials: rows });
});
