import 'dotenv/config';
import http from 'http';
import path from 'path';
import express from 'express';
import type { Response } from 'express';
import { WebSocket, WebSocketServer } from 'ws';
import {
  appendPulledOrders,
  clearPulledOrders,
  deleteExcelSource,
  deleteOrderRowFromSource,
  getWorkspaceMeta,
  getWorkspaceSnapshot,
  prependOrderRow,
  removePulledOrders,
  reorderExcelSources,
  resetAllWorkspaceData,
  resolveWorkspaceKey,
  saveExcelSource,
  saveWorkspaceState,
  updateSourceRowsCells,
} from './src/db/ordersRepo.ts';
import { getOrCreateUser } from './src/db/users.ts';
import { adminAuth } from './src/lib/firebase-admin.ts';
import { optionalAuth, requireAuth } from './src/middleware/auth.ts';
import type { AuthRequest } from './src/middleware/auth.ts';

function getAuthIdentity(req: AuthRequest) {
  if (!req.user?.uid) return null;
  return {
    uid: req.user.uid,
    email: req.user.email || '',
  };
}

function getOriginClientId(req: AuthRequest): string | null {
  const raw = req.headers['x-client-id'];
  if (typeof raw === 'string' && raw.trim()) {
    return raw.trim().slice(0, 120);
  }
  return null;
}

function sendError(res: Response, err: unknown, fallback: string) {
  const message = err instanceof Error ? err.message : fallback;
  res.status(500).json({ error: message || fallback });
}

interface WsClient {
  socket: WebSocket;
  workspaceKey: string | null;
  clientId: string;
  isAlive: boolean;
}

async function startServer() {
  const app = express();
  const httpServer = http.createServer(app);
  const port = Number(process.env.PORT) || 3000;

  const wss = new WebSocketServer({ noServer: true });
  const rooms = new Map<string, Set<WsClient>>();

  function leaveRoom(client: WsClient) {
    const key = client.workspaceKey;
    if (!key) return;
    const room = rooms.get(key);
    if (!room) return;
    room.delete(client);
    if (room.size === 0) {
      rooms.delete(key);
    } else {
      broadcastToWorkspace(key, {
        type: 'presence',
        activeClients: room.size,
      });
    }
    client.workspaceKey = null;
  }

  function joinRoom(client: WsClient, workspaceKey: string) {
    if (client.workspaceKey === workspaceKey) return;
    leaveRoom(client);
    client.workspaceKey = workspaceKey;
    let room = rooms.get(workspaceKey);
    if (!room) {
      room = new Set<WsClient>();
      rooms.set(workspaceKey, room);
    }
    room.add(client);
    broadcastToWorkspace(workspaceKey, {
      type: 'presence',
      activeClients: room.size,
    });
  }

  function broadcastToWorkspace(
    workspaceKey: string,
    payload: Record<string, unknown>,
    excludeClientId?: string | null
  ) {
    const room = rooms.get(workspaceKey);
    if (!room || room.size === 0) return;
    const encoded = JSON.stringify(payload);
    for (const client of room) {
      if (excludeClientId && client.clientId === excludeClientId) continue;
      if (client.socket.readyState === WebSocket.OPEN) {
        client.socket.send(encoded);
      }
    }
  }

  httpServer.on('upgrade', (req, socket, head) => {
    try {
      const url = new URL(req.url || '/', 'http://localhost');
      if (url.pathname !== '/ws') {
        return;
      }
      wss.handleUpgrade(req, socket, head, (ws) => {
        wss.emit('connection', ws, req);
      });
    } catch {
      socket.destroy();
    }
  });

  wss.on('connection', (socket) => {
    const client: WsClient = {
      socket,
      workspaceKey: null,
      clientId: '',
      isAlive: true,
    };

    socket.on('pong', () => {
      client.isAlive = true;
    });

    socket.on('message', async (raw) => {
      try {
        const msg = JSON.parse(String(raw)) as {
          type?: string;
          idToken?: string;
          clientId?: string;
        };
        if (msg.type === 'auth') {
          client.clientId =
            typeof msg.clientId === 'string' ? msg.clientId.trim().slice(0, 120) : '';
          let uid: string | undefined;
          if (typeof msg.idToken === 'string' && msg.idToken.trim()) {
            try {
              const decoded = await adminAuth.verifyIdToken(msg.idToken.trim());
              uid = decoded.uid;
            } catch {
              socket.close(4001, 'Invalid auth token');
              return;
            }
          }
          const workspaceKey = resolveWorkspaceKey(uid);
          joinRoom(client, workspaceKey);
          const meta = await getWorkspaceMeta(workspaceKey).catch(() => null);
          if (socket.readyState === WebSocket.OPEN) {
            socket.send(
              JSON.stringify({
                type: 'joined',
                workspaceKey,
                activeClients: rooms.get(workspaceKey)?.size ?? 1,
                meta,
              })
            );
          }
        }
      } catch {
        // Ignore malformed client frames
      }
    });

    socket.on('close', () => {
      leaveRoom(client);
    });

    socket.on('error', () => {
      leaveRoom(client);
    });
  });

  const heartbeatInterval = setInterval(() => {
    for (const room of rooms.values()) {
      for (const client of room) {
        if (!client.isAlive) {
          client.socket.terminate();
          leaveRoom(client);
          continue;
        }
        client.isAlive = false;
        if (client.socket.readyState === WebSocket.OPEN) {
          client.socket.ping();
        }
      }
    }
  }, 25_000);

  wss.on('close', () => {
    clearInterval(heartbeatInterval);
  });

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
      const originClientId = getOriginClientId(req);
      const body = req.body && typeof req.body === 'object' ? req.body : {};
      const meta = await saveWorkspaceState(
        workspaceKey,
        body,
        getAuthIdentity(req)
      );
      broadcastToWorkspace(
        workspaceKey,
        {
          type: 'workspace:updated',
          originClientId,
          sourcesChanged: false,
          meta,
        },
        originClientId
      );
      res.json(meta);
    } catch (err) {
      sendError(res, err, 'Failed to save workspace state.');
    }
  });

  app.post('/api/workspace/pull', optionalAuth, async (req: AuthRequest, res) => {
    try {
      const workspaceKey = resolveWorkspaceKey(req.user?.uid);
      const originClientId = getOriginClientId(req);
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
      const result = await appendPulledOrders(
        workspaceKey,
        newOrderNos,
        fallbackState,
        getAuthIdentity(req),
        newScanTimes
      );
      if (result.addedTokens.length > 0) {
        broadcastToWorkspace(
          workspaceKey,
          {
            type: 'orders:pulled',
            originClientId,
            addedTokens: result.addedTokens,
            pulledOrderNos: result.pulledOrderNos,
            scanTimes: result.scanTimes,
            meta: result.meta,
          },
          originClientId
        );
      }
      res.json(result);
    } catch (err) {
      sendError(res, err, 'Failed to auto-sync scanned order code.');
    }
  });

  app.post('/api/workspace/unpull', optionalAuth, async (req: AuthRequest, res) => {
    try {
      const workspaceKey = resolveWorkspaceKey(req.user?.uid);
      const originClientId = getOriginClientId(req);
      const body = req.body && typeof req.body === 'object' ? req.body : {};
      const orderNos = Array.isArray(body.orderNos) ? body.orderNos : [];
      const result = await removePulledOrders(workspaceKey, orderNos);
      if (result.removedTokens.length > 0) {
        broadcastToWorkspace(
          workspaceKey,
          {
            type: 'orders:unpulled',
            originClientId,
            removedTokens: result.removedTokens,
            pulledOrderNos: result.pulledOrderNos,
            scanTimes: result.scanTimes,
            meta: result.meta,
          },
          originClientId
        );
      }
      res.json(result);
    } catch (err) {
      sendError(res, err, 'Failed to remove scanned order code.');
    }
  });

  app.post('/api/workspace/clear-table', optionalAuth, async (req: AuthRequest, res) => {
    try {
      const workspaceKey = resolveWorkspaceKey(req.user?.uid);
      const originClientId = getOriginClientId(req);
      const result = await clearPulledOrders(workspaceKey);
      broadcastToWorkspace(
        workspaceKey,
        {
          type: 'orders:cleared',
          originClientId,
          meta: result.meta,
        },
        originClientId
      );
      res.json(result);
    } catch (err) {
      sendError(res, err, 'Failed to clear table orders.');
    }
  });

  app.put(
    '/api/workspace/sources/reorder',
    optionalAuth,
    async (req: AuthRequest, res) => {
      try {
        const workspaceKey = resolveWorkspaceKey(req.user?.uid);
        const originClientId = getOriginClientId(req);
        const body = req.body && typeof req.body === 'object' ? req.body : {};
        const sourceOrder = Array.isArray(body.sourceOrder) ? body.sourceOrder : [];
        const meta = await reorderExcelSources(workspaceKey, sourceOrder);
        broadcastToWorkspace(
          workspaceKey,
          { type: 'workspace:updated', originClientId, sourcesChanged: true, meta },
          originClientId
        );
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
        const originClientId = getOriginClientId(req);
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
        broadcastToWorkspace(
          workspaceKey,
          { type: 'workspace:updated', originClientId, sourcesChanged: true, meta },
          originClientId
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
        const originClientId = getOriginClientId(req);
        const body = req.body && typeof req.body === 'object' ? req.body : {};
        const updates = Array.isArray(body.updates) ? body.updates : [];
        const meta = await updateSourceRowsCells(
          workspaceKey,
          req.params.sourceKey,
          updates
        );
        broadcastToWorkspace(
          workspaceKey,
          { type: 'workspace:updated', originClientId, sourcesChanged: true, meta },
          originClientId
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
        const originClientId = getOriginClientId(req);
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
        broadcastToWorkspace(
          workspaceKey,
          { type: 'workspace:updated', originClientId, sourcesChanged: true, meta },
          originClientId
        );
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
        const originClientId = getOriginClientId(req);
        const meta = await deleteOrderRowFromSource(
          workspaceKey,
          req.params.sourceKey,
          req.params.recordKey
        );
        broadcastToWorkspace(
          workspaceKey,
          { type: 'workspace:updated', originClientId, sourcesChanged: true, meta },
          originClientId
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
        const originClientId = getOriginClientId(req);
        const meta = await deleteExcelSource(workspaceKey, req.params.sourceKey);
        broadcastToWorkspace(
          workspaceKey,
          { type: 'workspace:updated', originClientId, sourcesChanged: true, meta },
          originClientId
        );
        res.json(meta);
      } catch (err) {
        sendError(res, err, 'Failed to delete spreadsheet file.');
      }
    }
  );

  app.post('/api/workspace/reset', optionalAuth, async (req: AuthRequest, res) => {
    try {
      const workspaceKey = resolveWorkspaceKey(req.user?.uid);
      const originClientId = getOriginClientId(req);
      const body = req.body && typeof req.body === 'object' ? req.body : {};
      const columns = Array.isArray(body.columns) ? body.columns : [];
      const meta = await resetAllWorkspaceData(
        workspaceKey,
        columns,
        getAuthIdentity(req)
      );
      broadcastToWorkspace(
        workspaceKey,
        { type: 'workspace:reset', originClientId, meta },
        originClientId
      );
      res.json(meta);
    } catch (err) {
      sendError(res, err, 'Failed to reset workspace data.');
    }
  });

  app.get('/api/export/telegram/status', optionalAuth, (_req: AuthRequest, res) => {
    const botConfigured = Boolean(process.env.TELEGRAM_BOT_TOKEN?.trim());
    const hasDefaultChatId = Boolean(process.env.TELEGRAM_CHAT_ID?.trim());
    res.json({ botConfigured, hasDefaultChatId });
  });

  app.get('/api/export/telegram/chats', optionalAuth, async (_req: AuthRequest, res) => {
    try {
      const botToken = process.env.TELEGRAM_BOT_TOKEN?.trim();
      if (!botToken) {
        return res.status(503).json({
          error:
            'Telegram Bot Token is not configured. Add TELEGRAM_BOT_TOKEN in Settings -> Secrets first.',
        });
      }

      const tgRes = await fetch(
        `https://api.telegram.org/bot${botToken}/getUpdates?limit=50`,
        { method: 'GET' }
      );
      const tgData = (await tgRes.json().catch(() => ({}))) as {
        ok?: boolean;
        description?: string;
        result?: Array<{
          message?: { chat?: { id?: number; title?: string; username?: string; first_name?: string; type?: string } };
          edited_message?: { chat?: { id?: number; title?: string; username?: string; first_name?: string; type?: string } };
          channel_post?: { chat?: { id?: number; title?: string; username?: string; first_name?: string; type?: string } };
          my_chat_member?: { chat?: { id?: number; title?: string; username?: string; first_name?: string; type?: string } };
        }>;
      };

      if (!tgRes.ok || !tgData.ok) {
        return res.status(502).json({
          error:
            tgData.description ||
            'Could not fetch updates from Telegram. Make sure your bot token is valid.',
        });
      }

      const chatMap = new Map<string, { id: string; title: string; type: string }>();
      for (const upd of Array.isArray(tgData.result) ? tgData.result : []) {
        const chat =
          upd.message?.chat ||
          upd.edited_message?.chat ||
          upd.channel_post?.chat ||
          upd.my_chat_member?.chat;
        if (!chat || chat.id === undefined || chat.id === null) continue;
        const idStr = String(chat.id);
        const title =
          chat.title ||
          (chat.username ? `@${chat.username}` : '') ||
          chat.first_name ||
          idStr;
        const type = chat.type || 'group';
        if (!chatMap.has(idStr)) {
          chatMap.set(idStr, { id: idStr, title, type });
        }
      }

      const chats = Array.from(chatMap.values()).sort((a, b) => {
        const aIsGroup = a.type === 'group' || a.type === 'supergroup' ? 0 : 1;
        const bIsGroup = b.type === 'group' || b.type === 'supergroup' ? 0 : 1;
        return aIsGroup - bIsGroup;
      });

      return res.json({ ok: true, chats });
    } catch {
      return res.status(500).json({ error: 'Failed to detect Telegram group chats.' });
    }
  });

  app.post('/api/export/telegram', optionalAuth, async (req: AuthRequest, res) => {
    try {
      const botToken = process.env.TELEGRAM_BOT_TOKEN?.trim();
      if (!botToken) {
        return res.status(503).json({
          error:
            'Telegram Bot Token is not configured. Add TELEGRAM_BOT_TOKEN in Settings -> Secrets and restart.',
        });
      }

      const body = req.body && typeof req.body === 'object' ? req.body : {};
      const rawChatId =
        typeof body.chatId === 'string' && body.chatId.trim()
          ? body.chatId.trim()
          : (process.env.TELEGRAM_CHAT_ID?.trim() ?? '');

      if (!rawChatId) {
        return res.status(400).json({
          error:
            'Please enter a Telegram Group Chat ID (e.g. -1001234567890) or set TELEGRAM_CHAT_ID in Settings -> Secrets.',
        });
      }

      const isNumericChatId = /^-?\d{4,20}$/.test(rawChatId);
      const isUsernameChatId = /^@[a-zA-Z0-9_]{5,32}$/.test(rawChatId);
      if (!isNumericChatId && !isUsernameChatId) {
        return res.status(400).json({
          error:
            'Invalid Telegram Chat ID. Use a numeric group ID (e.g. -1001234567890) or @groupusername.',
        });
      }

      const EXCEL_MIME =
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
      const baseFilename = path
        .basename(typeof body.filename === 'string' ? body.filename : 'orders-export.xlsx')
        .replace(/[\r\n\t\0<>:"/\\|?*]+/g, '_')
        .trim()
        .slice(0, 180);

      const safeFilename = /\.xlsx$/i.test(baseFilename)
        ? baseFilename
        : `${baseFilename.replace(/\.(csv|tsv|xls)$/i, '') || 'orders-export'}.xlsx`;

      const fileBase64 = typeof body.fileBase64 === 'string' ? body.fileBase64.trim() : '';
      if (!fileBase64) {
        return res.status(400).json({ error: 'Missing Excel file payload.' });
      }

      const fileBuffer = Buffer.from(fileBase64, 'base64');
      if (fileBuffer.length === 0) {
        return res.status(400).json({ error: 'Excel file payload is empty.' });
      }
      if (fileBuffer.length > 20 * 1024 * 1024) {
        return res.status(413).json({ error: 'Excel file exceeds 20 MB Telegram limit.' });
      }

      const caption =
        typeof body.caption === 'string' ? body.caption.trim().slice(0, 1024) : '';

      const form = new FormData();
      form.append('chat_id', rawChatId);
      form.append('document', new Blob([fileBuffer], { type: EXCEL_MIME }), safeFilename);
      if (caption) {
        form.append('caption', caption);
      }

      const tgRes = await fetch(`https://api.telegram.org/bot${botToken}/sendDocument`, {
        method: 'POST',
        body: form,
      });

      const tgData = (await tgRes.json().catch(() => ({}))) as {
        ok?: boolean;
        description?: string;
        result?: { message_id?: number; chat?: { title?: string; username?: string } };
      };

      if (!tgRes.ok || !tgData.ok) {
        return res.status(502).json({
          error: tgData.description || 'Telegram API rejected the Excel upload.',
        });
      }

      return res.json({
        ok: true,
        messageId: tgData.result?.message_id,
        chatTitle: tgData.result?.chat?.title || tgData.result?.chat?.username || null,
      });
    } catch {
      return res.status(500).json({ error: 'Failed to send Excel file to Telegram.' });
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

  httpServer.listen(port, '0.0.0.0', () => {
    console.log(`Server listening on http://0.0.0.0:${port}`);
  });
}

void startServer();
