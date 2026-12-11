import { auth } from '@/src/firebase';
import { OrderRow } from '@/src/types/orders';

export interface TelegramConfigStatus {
  botConfigured: boolean;
  hasDefaultChatId: boolean;
}

export interface TelegramDetectedChat {
  id: string;
  title: string;
  type: string;
}

export interface SendTelegramExcelPayload {
  chatId?: string;
  filename: string;
  mimeType: string;
  fileBase64: string;
  caption?: string;
}

export interface SendTelegramExcelResult {
  ok: boolean;
  messageId?: number;
  chatTitle?: string | null;
}

async function buildHeaders(): Promise<Record<string, string>> {
  const headers: Record<string, string> = {
    'Content-Type': 'application/json',
  };
  const currentUser = auth.currentUser;
  if (currentUser) {
    const token = await currentUser.getIdToken();
    headers.Authorization = `Bearer ${token}`;
  }
  return headers;
}

export async function fetchTelegramStatus(): Promise<TelegramConfigStatus> {
  const headers = await buildHeaders();
  const res = await fetch('/api/export/telegram/status', {
    method: 'GET',
    headers,
  });
  if (!res.ok) {
    throw new Error('Failed to check Telegram configuration.');
  }
  return (await res.json()) as TelegramConfigStatus;
}

export async function detectTelegramChats(): Promise<TelegramDetectedChat[]> {
  const headers = await buildHeaders();
  const res = await fetch('/api/export/telegram/chats', {
    method: 'GET',
    headers,
  });
  const data = (await res.json().catch(() => ({}))) as {
    ok?: boolean;
    chats?: TelegramDetectedChat[];
    error?: string;
  };
  if (!res.ok || !data.ok) {
    throw new Error(data.error || 'Failed to detect Telegram group chats.');
  }
  return Array.isArray(data.chats) ? data.chats : [];
}

export async function sendExcelToTelegram(
  payload: SendTelegramExcelPayload
): Promise<SendTelegramExcelResult> {
  const headers = await buildHeaders();
  const res = await fetch('/api/export/telegram', {
    method: 'POST',
    headers,
    body: JSON.stringify(payload),
  });

  const data = (await res.json().catch(() => ({}))) as SendTelegramExcelResult & {
    error?: string;
  };
  if (!res.ok || !data.ok) {
    throw new Error(data.error || `Failed to send Excel file to Telegram (${res.status}).`);
  }
  return data;
}

export async function blobToBase64(blob: Blob): Promise<string> {
  const buffer = await blob.arrayBuffer();
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...slice);
  }
  return btoa(binary);
}

export function toExcelFilename(rawFilename: string): string {
  const trimmed = rawFilename.trim() || 'orders-export.xlsx';
  if (/\.xlsx$/i.test(trimmed)) return trimmed;
  if (/\.(csv|tsv|xls)$/i.test(trimmed)) {
    return trimmed.replace(/\.(csv|tsv|xls)$/i, '.xlsx');
  }
  return `${trimmed}.xlsx`;
}

export function buildExcelCaption(rows: OrderRow[], filename: string): string {
  const now = new Date();
  const timestamp = `${String(now.getDate()).padStart(2, '0')}/${String(
    now.getMonth() + 1
  ).padStart(2, '0')}/${now.getFullYear()} ${String(now.getHours()).padStart(
    2,
    '0'
  )}:${String(now.getMinutes()).padStart(2, '0')}`;

  return [
    'EVAxVET Order Export',
    `File: ${filename}`,
    `Packages: ${rows.length.toLocaleString('en-US')}`,
    `Time: ${timestamp}`,
  ]
    .join('\n')
    .slice(0, 1024);
}
