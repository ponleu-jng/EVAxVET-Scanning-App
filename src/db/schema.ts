import { relations } from 'drizzle-orm';
import {
  boolean,
  index,
  integer,
  jsonb,
  pgTable,
  serial,
  text,
  timestamp,
  uniqueIndex,
} from 'drizzle-orm/pg-core';

export interface ColumnConfigRow {
  id: number;
  label: string;
  isMono: boolean;
  visible: boolean;
  pinned: boolean;
}

export interface SheetSyncConfigRow {
  enabled: boolean;
  spreadsheetId: string;
  spreadsheetTitle: string;
  spreadsheetUrl?: string;
  sheetName: string;
  includeMissing: boolean;
  saveAllColumns?: boolean;
}

export const users = pgTable('users', {
  id: serial('id').primaryKey(),
  uid: text('uid').notNull().unique(),
  email: text('email').notNull(),
  createdAt: timestamp('created_at').defaultNow().notNull(),
  updatedAt: timestamp('updated_at').defaultNow().notNull(),
});

export const workspaces = pgTable('workspaces', {
  id: serial('id').primaryKey(),
  workspaceKey: text('workspace_key').notNull().unique(),
  userId: integer('user_id').references(() => users.id, { onDelete: 'cascade' }),
  pulledOrderNos: jsonb('pulled_order_nos').$type<string[]>().notNull().default([]),
  scanTimes: jsonb('scan_times').$type<Record<string, string>>().notNull().default({}),
  columns: jsonb('columns').$type<ColumnConfigRow[]>().notNull().default([]),
  dateFilter: text('date_filter').notNull().default('all'),
  sourceOrder: jsonb('source_order').$type<string[]>().notNull().default([]),
  sheetSyncConfig: jsonb('sheet_sync_config').$type<SheetSyncConfigRow | null>(),
  hasInitialized: boolean('has_initialized').notNull().default(true),
  sourcesVersion: integer('sources_version').notNull().default(1),
  updatedAt: timestamp('updated_at').defaultNow().notNull(),
});

export const excelSources = pgTable(
  'excel_sources',
  {
    id: serial('id').primaryKey(),
    workspaceId: integer('workspace_id')
      .references(() => workspaces.id, { onDelete: 'cascade' })
      .notNull(),
    sourceKey: text('source_key').notNull(),
    filename: text('filename').notNull(),
    isDefault: boolean('is_default').notNull().default(false),
    rowCount: integer('row_count').notNull().default(0),
    sortOrder: integer('sort_order').notNull().default(0),
    updatedAt: timestamp('updated_at').defaultNow().notNull(),
  },
  (table) => [
    uniqueIndex('excel_sources_ws_key_idx').on(table.workspaceId, table.sourceKey),
  ]
);

export const orderRows = pgTable(
  'order_rows',
  {
    id: serial('id').primaryKey(),
    workspaceId: integer('workspace_id')
      .references(() => workspaces.id, { onDelete: 'cascade' })
      .notNull(),
    sourceId: integer('source_id')
      .references(() => excelSources.id, { onDelete: 'cascade' })
      .notNull(),
    recordKey: text('record_key').notNull(),
    rowIndex: integer('row_index').notNull(),
    orderNoLower: text('order_no_lower').notNull().default(''),
    cells: jsonb('cells').$type<string[]>().notNull(),
    updatedAt: timestamp('updated_at').defaultNow().notNull(),
  },
  (table) => [
    index('order_rows_source_idx').on(table.sourceId, table.rowIndex),
    index('order_rows_ws_order_idx').on(table.workspaceId, table.orderNoLower),
  ]
);

export const usersRelations = relations(users, ({ many }) => ({
  workspaces: many(workspaces),
}));

export const workspacesRelations = relations(workspaces, ({ one, many }) => ({
  owner: one(users, {
    fields: [workspaces.userId],
    references: [users.id],
  }),
  sources: many(excelSources),
  rows: many(orderRows),
}));

export const excelSourcesRelations = relations(excelSources, ({ one, many }) => ({
  workspace: one(workspaces, {
    fields: [excelSources.workspaceId],
    references: [workspaces.id],
  }),
  rows: many(orderRows),
}));

export const orderRowsRelations = relations(orderRows, ({ one }) => ({
  workspace: one(workspaces, {
    fields: [orderRows.workspaceId],
    references: [workspaces.id],
  }),
  source: one(excelSources, {
    fields: [orderRows.sourceId],
    references: [excelSources.id],
  }),
}));
