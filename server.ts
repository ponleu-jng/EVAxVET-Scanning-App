import 'dotenv/config';
import path from 'path';
import express from 'express';
import type { Response } from 'express';
import {
  appendPulledOrders,
  deleteExcelSource,
  deleteOrderRowFromSource,
  deleteSavedScans,
  getWorkspaceMeta,
  getWorkspaceSnapshot,
  prependOrderRow,
  reorderExcelSources,
  resetAllWorkspaceData,
  resolveWorkspaceKey,
  saveExcelSource,
  saveWorkspaceState,
  updateSourceRowsCells,
  upsertSavedScans,
} from './src/db/ordersRepo.ts';
import { getOrCreateUser } from './src/db/users.ts';
import { optionalAuth, requireAuth } from './src/middleware/auth.ts';
import type { AuthRequest } from './src/middleware/auth.ts';

function getAuthIdentity(req: AuthRequest) {
  if (!req.user?.uid) return null;
  return {
    uid: req.user.uid,
    email: req.user.email || '',
  };
}

function sendError(res: Response, err: unknown, fallback: string) {
  const message = err instanceof Error ? err.message : fallback;
  res.status(500).json({ error: message || fallback });
}

async function startServer() {
  const app = express();
  const port = Number(process.env.PORT) || 3000;

  app.use(express.json({ limit: '50mb' }));

  app.get('/api/health', (_req, res) => {
    res.json({ ok: true });
  });

  app.get('/api/me', requireAuth, async (req: AuthRequest, res) => {
    try {
      const uid = req.user!.uid;
      const email = req.user!.email || '';
      const user = await getOrCreateUser(uid, email);
      res.json({ uid: user.uid, email: user.email });
    } catch (err) {
      sendError(res, err, 'Failed to verify user profile.');
    }
  });

  app.get('/api/workspace/meta', optionalAuth, async (req: AuthRequest, res) => {
    try {
      const workspaceKey = resolveWorkspaceKey(req.user?.uid);
      const meta = await getWorkspaceMeta(workspaceKey);
      res.json(meta);
    } catch (err) {
      sendError(res, err, 'Failed to read workspace status.');
    }
  });

  app.get('/api/workspace', optionalAuth, async (req: AuthRequest, res) => {
    try {
      const workspaceKey = resolveWorkspaceKey(req.user?.uid);
      const snapshot = await getWorkspaceSnapshot(
        workspaceKey,
        getAuthIdentity(req)
      );
      res.json(snapshot);
    } catch (err) {
      sendError(res, err, 'Failed to load workspace data.');
    }
  });

  app.put('/api/workspace/state', optionalAuth, async (req: AuthRequest, res) => {
    try {
      const workspaceKey = resolveWorkspaceKey(req.user?.uid);
      const body = req.body && typeof req.body === 'object' ? req.body : {};
      const meta = await saveWorkspaceState(
        workspaceKey,
        body,
        getAuthIdentity(req)
      );
      res.json(meta);
    } catch (err) {
      sendError(res, err, 'Failed to save workspace state.');
    }
  });

  app.post('/api/workspace/pull', optionalAuth, async (req: AuthRequest, res) => {
    try {
      const workspaceKey = resolveWorkspaceKey(req.user?.uid);
      const body = req.body && typeof req.body === 'object' ? req.body : {};
      const newOrderNos = Array.isArray(body.newOrderNos) ? body.newOrderNos : [];
      const fallbackState =
        body.fallbackState && typeof body.fallbackState === 'object'
          ? body.fallbackState
          : {};
      const newScanTimes =
        body.newScanTimes && typeof body.newScanTimes === 'object'
          ? body.newScanTimes
          : undefined;
      const scannedRecords = Array.isArray(body.scannedRecords)
        ? body.scannedRecords
        : undefined;
      const result = await appendPulledOrders(
        workspaceKey,
        newOrderNos,
        fallbackState,
        getAuthIdentity(req),
        newScanTimes,
        scannedRecords
      );
      res.json(result);
    } catch (err) {
      sendError(res, err, 'Failed to auto-sync scanned order code.');
    }
  });

  app.put('/api/workspace/saved-scans', optionalAuth, async (req: AuthRequest, res) => {
    try {
      const workspaceKey = resolveWorkspaceKey(req.user?.uid);
      const body = req.body && typeof req.body === 'object' ? req.body : {};
      const records = Array.isArray(body.records) ? body.records : [];
      const meta = await upsertSavedScans(
        workspaceKey,
        records,
        getAuthIdentity(req)
      );
      res.json(meta);
    } catch (err) {
      sendError(res, err, 'Failed to save scanned order archive.');
    }
  });

  app.delete('/api/workspace/saved-scans', optionalAuth, async (req: AuthRequest, res) => {
    try {
      const workspaceKey = resolveWorkspaceKey(req.user?.uid);
      const body = req.body && typeof req.body === 'object' ? req.body : {};
      const orderNos = Array.isArray(body.orderNos) ? body.orderNos : [];
      const meta = await deleteSavedScans(workspaceKey, orderNos);
      res.json(meta);
    } catch (err) {
      sendError(res, err, 'Failed to delete saved scan archive.');
    }
  });

  app.put(
    '/api/workspace/sources/reorder',
    optionalAuth,
    async (req: AuthRequest, res) => {
      try {
        const workspaceKey = resolveWorkspaceKey(req.user?.uid);
        const body = req.body && typeof req.body === 'object' ? req.body : {};
        const sourceOrder = Array.isArray(body.sourceOrder) ? body.sourceOrder : [];
        const meta = await reorderExcelSources(workspaceKey, sourceOrder);
        res.json(meta);
      } catch (err) {
        sendError(res, err, 'Failed to reorder spreadsheet files.');
      }
    }
  );

  app.put(
    '/api/workspace/sources/:sourceKey',
    optionalAuth,
    async (req: AuthRequest, res) => {
      try {
        const workspaceKey = resolveWorkspaceKey(req.user?.uid);
        const body = req.body && typeof req.body === 'object' ? req.body : {};
        const meta = await saveExcelSource(
          workspaceKey,
          {
            id: req.params.sourceKey,
            filename: String(body.filename || 'Untitled.xlsx'),
            isDefault: Boolean(body.isDefault),
            records: Array.isArray(body.records) ? body.records : [],
          },
          getAuthIdentity(req)
        );
        res.json(meta);
      } catch (err) {
        sendError(res, err, 'Failed to save spreadsheet file.');
      }
    }
  );

  app.patch(
    '/api/workspace/sources/:sourceKey/rows',
    optionalAuth,
    async (req: AuthRequest, res) => {
      try {
        const workspaceKey = resolveWorkspaceKey(req.user?.uid);
        const body = req.body && typeof req.body === 'object' ? req.body : {};
        const updates = Array.isArray(body.updates) ? body.updates : [];
        const meta = await updateSourceRowsCells(
          workspaceKey,
          req.params.sourceKey,
          updates
        );
        res.json(meta);
      } catch (err) {
        sendError(res, err, 'Failed to update order rows.');
      }
    }
  );

  app.post(
    '/api/workspace/sources/:sourceKey/rows',
    optionalAuth,
    async (req: AuthRequest, res) => {
      try {
        const workspaceKey = resolveWorkspaceKey(req.user?.uid);
        const body = req.body && typeof req.body === 'object' ? req.body : {};
        if (!body.record || typeof body.record !== 'object') {
          return res.status(400).json({ error: 'Missing order record payload.' });
        }
        const meta = await prependOrderRow(
          workspaceKey,
          req.params.sourceKey,
          body.record
        );
        if (!meta) {
          return res.status(404).json({ error: 'Source file not found.' });
        }
        res.json(meta);
      } catch (err) {
        sendError(res, err, 'Failed to create order row.');
      }
    }
  );

  app.delete(
    '/api/workspace/sources/:sourceKey/rows/:recordKey',
    optionalAuth,
    async (req: AuthRequest, res) => {
      try {
        const workspaceKey = resolveWorkspaceKey(req.user?.uid);
        const meta = await deleteOrderRowFromSource(
          workspaceKey,
          req.params.sourceKey,
          req.params.recordKey
        );
        res.json(meta);
      } catch (err) {
        sendError(res, err, 'Failed to delete order row.');
      }
    }
  );

  app.delete(
    '/api/workspace/sources/:sourceKey',
    optionalAuth,
    async (req: AuthRequest, res) => {
      try {
        const workspaceKey = resolveWorkspaceKey(req.user?.uid);
        const meta = await deleteExcelSource(workspaceKey, req.params.sourceKey);
        res.json(meta);
      } catch (err) {
        sendError(res, err, 'Failed to delete spreadsheet file.');
      }
    }
  );

  app.post('/api/workspace/reset', optionalAuth, async (req: AuthRequest, res) => {
    try {
      const workspaceKey = resolveWorkspaceKey(req.user?.uid);
      const body = req.body && typeof req.body === 'object' ? req.body : {};
      const columns = Array.isArray(body.columns) ? body.columns : [];
      const meta = await resetAllWorkspaceData(
        workspaceKey,
        columns,
        getAuthIdentity(req)
      );
      res.json(meta);
    } catch (err) {
      sendError(res, err, 'Failed to reset workspace data.');
    }
  });

  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  app.listen(port, '0.0.0.0', () => {
    console.log(`Server listening on http://0.0.0.0:${port}`);
  });
}

void startServer();
