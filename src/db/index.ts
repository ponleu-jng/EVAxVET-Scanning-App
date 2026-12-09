import { drizzle } from 'drizzle-orm/node-postgres';
import { Pool } from 'pg';
import * as schema from './schema.ts';

declare global {
  var _postgresPool: Pool | undefined;
}

const TRANSIENT_SQL_CODES = new Set([
  '57P01',
  '57P02',
  '57P03',
  '08000',
  '08003',
  '08006',
  '53300',
  'ECONNRESET',
  'EPIPE',
  'ETIMEDOUT',
  'ECONNREFUSED',
]);

export function isTransientSqlError(err: unknown): boolean {
  let current: unknown = err;
  for (let depth = 0; depth < 5 && current; depth++) {
    if (typeof current === 'object') {
      const rec = current as { code?: unknown; message?: unknown; cause?: unknown };
      const code = rec.code ? String(rec.code) : '';
      const msg = rec.message ? String(rec.message) : '';
      if (TRANSIENT_SQL_CODES.has(code)) return true;
      if (
        msg.includes('Connection terminated unexpectedly') ||
        msg.includes('Connection terminated') ||
        msg.includes('terminating connection due to administrator command') ||
        msg.includes('server closed the connection unexpectedly') ||
        msg.includes('Client has encountered a connection error') ||
        msg.includes('ECONNRESET')
      ) {
        return true;
      }
      current = rec.cause;
    } else {
      break;
    }
  }
  return false;
}

export async function withSqlRetry<T>(
  operation: () => Promise<T>,
  maxRetries = 2
): Promise<T> {
  let attempt = 0;
  while (true) {
    try {
      return await operation();
    } catch (err) {
      if (attempt >= maxRetries || !isTransientSqlError(err)) {
        throw err;
      }
      attempt++;
      await new Promise((resolve) => setTimeout(resolve, 250 * attempt));
    }
  }
}

export const createPool = () => {
  if (!global._postgresPool) {
    global._postgresPool = new Pool({
      host: process.env.SQL_HOST,
      user: process.env.SQL_USER,
      password: process.env.SQL_PASSWORD,
      database: process.env.SQL_DB_NAME,
      max: 10,
      min: 0,
      idleTimeoutMillis: 3000,
      allowExitOnIdle: true,
      connectionTimeoutMillis: 15000,
      keepAlive: true,
      keepAliveInitialDelayMillis: 10000,
    });

    global._postgresPool.on('error', (err) => {
      if (isTransientSqlError(err)) {
        return;
      }
      const msg = err instanceof Error ? err.message : String(err ?? '');
      console.warn('Idle SQL pool client error:', msg);
    });
  }
  return global._postgresPool;
};

const pool = createPool();

export const db = drizzle(pool, { schema });
