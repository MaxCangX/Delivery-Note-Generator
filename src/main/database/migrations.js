'use strict';

module.exports = [
  {
    version: 1,
    name: 'initial_business_schema',
    sql: `
      CREATE TABLE import_batches (
        id TEXT PRIMARY KEY,
        source_name TEXT NOT NULL,
        source_hash TEXT,
        status TEXT NOT NULL CHECK (status IN ('pending', 'validated', 'imported', 'failed')),
        total_rows INTEGER NOT NULL DEFAULT 0 CHECK (total_rows >= 0),
        valid_rows INTEGER NOT NULL DEFAULT 0 CHECK (valid_rows >= 0),
        invalid_rows INTEGER NOT NULL DEFAULT 0 CHECK (invalid_rows >= 0),
        metadata_json TEXT NOT NULL DEFAULT '{}',
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL
      ) STRICT;

      CREATE TABLE delivery_items (
        id TEXT PRIMARY KEY,
        batch_id TEXT REFERENCES import_batches(id) ON DELETE SET NULL,
        row_number INTEGER NOT NULL DEFAULT 0 CHECK (row_number >= 0),
        customer_code TEXT,
        customer_name TEXT NOT NULL,
        delivery_address TEXT,
        product_code TEXT,
        product_name TEXT NOT NULL,
        quantity REAL NOT NULL CHECK (quantity > 0),
        unit TEXT NOT NULL,
        lot_number TEXT,
        delivery_date TEXT,
        metadata_json TEXT NOT NULL DEFAULT '{}',
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL,
        UNIQUE (batch_id, row_number)
      ) STRICT;

      CREATE TABLE company_templates (
        id TEXT PRIMARY KEY,
        name TEXT NOT NULL UNIQUE,
        company_name TEXT NOT NULL,
        address TEXT,
        phone TEXT,
        email TEXT,
        tax_id TEXT,
        logo_path TEXT,
        is_default INTEGER NOT NULL DEFAULT 0 CHECK (is_default IN (0, 1)),
        config_json TEXT NOT NULL DEFAULT '{}',
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL
      ) STRICT;

      CREATE UNIQUE INDEX one_default_company_template
        ON company_templates(is_default) WHERE is_default = 1;

      CREATE TABLE delivery_notes (
        id TEXT PRIMARY KEY,
        batch_id TEXT REFERENCES import_batches(id) ON DELETE SET NULL,
        template_id TEXT REFERENCES company_templates(id) ON DELETE SET NULL,
        note_number TEXT NOT NULL UNIQUE,
        customer_name TEXT NOT NULL,
        customer_address TEXT,
        delivery_date TEXT NOT NULL,
        status TEXT NOT NULL CHECK (status IN ('draft', 'finalized', 'void')),
        totals_json TEXT NOT NULL DEFAULT '{}',
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL
      ) STRICT;

      CREATE TABLE delivery_note_items (
        note_id TEXT NOT NULL REFERENCES delivery_notes(id) ON DELETE CASCADE,
        item_id TEXT REFERENCES delivery_items(id) ON DELETE SET NULL,
        sequence INTEGER NOT NULL CHECK (sequence >= 0),
        snapshot_json TEXT NOT NULL,
        PRIMARY KEY (note_id, sequence)
      ) STRICT;

      CREATE TABLE labels (
        id TEXT PRIMARY KEY,
        delivery_item_id TEXT REFERENCES delivery_items(id) ON DELETE SET NULL,
        delivery_note_id TEXT REFERENCES delivery_notes(id) ON DELETE SET NULL,
        label_type TEXT NOT NULL,
        copies INTEGER NOT NULL DEFAULT 1 CHECK (copies > 0 AND copies <= 1000),
        payload_json TEXT NOT NULL,
        status TEXT NOT NULL DEFAULT 'draft' CHECK (status IN ('draft', 'generated', 'printed', 'void')),
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL
      ) STRICT;

      CREATE TABLE app_settings (
        key TEXT PRIMARY KEY,
        value_json TEXT NOT NULL,
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL
      ) STRICT;

      CREATE INDEX delivery_items_batch_idx ON delivery_items(batch_id);
      CREATE INDEX delivery_items_customer_idx ON delivery_items(customer_code, customer_name);
      CREATE INDEX delivery_notes_batch_idx ON delivery_notes(batch_id);
      CREATE INDEX labels_item_idx ON labels(delivery_item_id);
    `
  },
  {
    version: 2,
    name: 'excel_import_audit_and_mapping_rules',
    sql: `
      CREATE TABLE import_mapping_rules (
        id TEXT PRIMARY KEY,
        name TEXT NOT NULL UNIQUE,
        headers_signature TEXT NOT NULL,
        mapping_json TEXT NOT NULL,
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL
      ) STRICT;

      CREATE TABLE import_source_rows (
        id TEXT PRIMARY KEY,
        batch_id TEXT NOT NULL REFERENCES import_batches(id) ON DELETE CASCADE,
        sheet_name TEXT NOT NULL,
        row_number INTEGER NOT NULL CHECK (row_number > 0),
        raw_json TEXT NOT NULL,
        normalized_json TEXT,
        delivery_item_id TEXT REFERENCES delivery_items(id) ON DELETE SET NULL,
        validation_json TEXT NOT NULL DEFAULT '[]',
        fingerprint TEXT,
        created_at TEXT NOT NULL,
        UNIQUE (batch_id, sheet_name, row_number)
      ) STRICT;

      CREATE INDEX import_source_rows_batch_idx ON import_source_rows(batch_id);
      CREATE INDEX import_source_rows_fingerprint_idx ON import_source_rows(fingerprint);
      CREATE INDEX imported_source_hash_idx
        ON import_batches(source_hash)
        WHERE source_hash IS NOT NULL AND status = 'imported';
    `
  },
  {
    version: 3,
    name: 'delivery_data_management',
    sql: `
      ALTER TABLE delivery_items ADD COLUMN deleted_at TEXT;
      ALTER TABLE delivery_items ADD COLUMN deleted_by TEXT;

      CREATE TABLE delivery_item_audit (
        id TEXT PRIMARY KEY,
        delivery_item_id TEXT NOT NULL,
        action TEXT NOT NULL CHECK (action IN ('update', 'delete', 'restore')),
        before_json TEXT,
        after_json TEXT,
        actor TEXT NOT NULL DEFAULT 'local-user',
        created_at TEXT NOT NULL
      ) STRICT;

      CREATE INDEX delivery_items_active_created_idx ON delivery_items(deleted_at, created_at DESC);
      CREATE INDEX delivery_items_active_customer_idx ON delivery_items(deleted_at, customer_name);
      CREATE INDEX delivery_items_active_product_idx ON delivery_items(deleted_at, product_name);
      CREATE INDEX delivery_items_active_date_idx ON delivery_items(deleted_at, delivery_date);
      CREATE INDEX delivery_item_audit_item_idx ON delivery_item_audit(delivery_item_id, created_at DESC);
    `
  },
  {
    version: 4,
    name: 'intelligent_delivery_note_generator',
    sql: `
      ALTER TABLE delivery_notes ADD COLUMN recipient_contact TEXT;
      ALTER TABLE delivery_notes ADD COLUMN sender_name TEXT;
      ALTER TABLE delivery_notes ADD COLUMN sender_contact TEXT;
      ALTER TABLE delivery_notes ADD COLUMN output_path TEXT;
      ALTER TABLE delivery_notes ADD COLUMN generated_at TEXT;
      ALTER TABLE delivery_notes ADD COLUMN info_json TEXT NOT NULL DEFAULT '{}';

      CREATE TABLE delivery_note_number_sequences (
        date_key TEXT PRIMARY KEY,
        last_value INTEGER NOT NULL CHECK (last_value > 0)
      ) STRICT;

      CREATE TABLE delivery_parties (
        id TEXT PRIMARY KEY,
        kind TEXT NOT NULL CHECK (kind IN ('recipient', 'sender')),
        name TEXT NOT NULL,
        contact TEXT,
        address TEXT,
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL,
        UNIQUE(kind, name, contact, address)
      ) STRICT;

      CREATE INDEX delivery_notes_generated_idx ON delivery_notes(generated_at DESC);
      CREATE INDEX delivery_parties_kind_idx ON delivery_parties(kind, updated_at DESC);
    `
  },
  {
    version: 5,
    name: 'intelligent_label_qr_generator',
    sql: `
      CREATE TABLE label_batches (
        id TEXT PRIMARY KEY,
        template_id TEXT NOT NULL,
        label_width REAL NOT NULL,
        label_height REAL NOT NULL,
        qr_size INTEGER NOT NULL,
        item_count INTEGER NOT NULL CHECK (item_count > 0),
        output_path TEXT,
        created_at TEXT NOT NULL,
        generated_at TEXT NOT NULL,
        metadata_json TEXT NOT NULL DEFAULT '{}'
      ) STRICT;

      ALTER TABLE labels ADD COLUMN batch_id TEXT REFERENCES label_batches(id) ON DELETE CASCADE;
      ALTER TABLE labels ADD COLUMN sequence INTEGER;
      ALTER TABLE labels ADD COLUMN template_id TEXT;
      ALTER TABLE labels ADD COLUMN qr_content TEXT;
      ALTER TABLE labels ADD COLUMN snapshot_json TEXT;

      CREATE INDEX labels_batch_sequence_idx ON labels(batch_id, sequence);
      CREATE INDEX label_batches_generated_idx ON label_batches(generated_at DESC);
    `
  },
  {
    version: 6,
    name: 'multi_company_excel_templates',
    sql: `
      CREATE TABLE companies (
        id TEXT PRIMARY KEY,
        name TEXT NOT NULL UNIQUE,
        address TEXT,
        contact TEXT,
        is_active INTEGER NOT NULL DEFAULT 1 CHECK (is_active IN (0,1)),
        default_delivery_template_id TEXT,
        default_label_template_id TEXT,
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL
      ) STRICT;

      CREATE TABLE excel_templates (
        id TEXT PRIMARY KEY,
        company_id TEXT NOT NULL REFERENCES companies(id) ON DELETE CASCADE,
        kind TEXT NOT NULL CHECK (kind IN ('delivery_note','label')),
        name TEXT NOT NULL,
        is_active INTEGER NOT NULL DEFAULT 1 CHECK (is_active IN (0,1)),
        current_version_id TEXT,
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL,
        UNIQUE(company_id,kind,name)
      ) STRICT;

      CREATE TABLE excel_template_versions (
        id TEXT PRIMARY KEY,
        template_id TEXT NOT NULL REFERENCES excel_templates(id) ON DELETE CASCADE,
        version INTEGER NOT NULL CHECK (version > 0),
        source_name TEXT NOT NULL,
        workbook_blob BLOB NOT NULL,
        workbook_hash TEXT NOT NULL,
        mapping_json TEXT NOT NULL,
        analysis_json TEXT NOT NULL,
        is_supported INTEGER NOT NULL DEFAULT 1 CHECK (is_supported IN (0,1)),
        created_at TEXT NOT NULL,
        UNIQUE(template_id,version)
      ) STRICT;

      CREATE INDEX excel_templates_company_idx ON excel_templates(company_id,kind,is_active);
      CREATE INDEX template_versions_template_idx ON excel_template_versions(template_id,version DESC);
      ALTER TABLE delivery_notes ADD COLUMN template_version_id TEXT REFERENCES excel_template_versions(id) ON DELETE SET NULL;
      ALTER TABLE label_batches ADD COLUMN template_version_id TEXT REFERENCES excel_template_versions(id) ON DELETE SET NULL;
    `
  },
  {
    version: 7,
    name: 'database_management_and_recovery',
    sql: `
      CREATE TABLE database_backups (
        id TEXT PRIMARY KEY,
        file_name TEXT NOT NULL,
        file_size INTEGER NOT NULL CHECK (file_size >= 0),
        sha256 TEXT NOT NULL,
        schema_version INTEGER NOT NULL,
        integrity_result TEXT NOT NULL,
        created_at TEXT NOT NULL
      ) STRICT;
      CREATE INDEX database_backups_created_idx ON database_backups(created_at DESC);
    `
  },
  {
    version: 8,
    name: 'master_records',
    rebuild: true,
    sql: `
      CREATE TABLE delivery_items_v8 (
        id TEXT PRIMARY KEY,
        batch_id TEXT REFERENCES import_batches(id) ON DELETE SET NULL,
        row_number INTEGER NOT NULL DEFAULT 0 CHECK (row_number >= 0),
        customer_code TEXT, customer_name TEXT, delivery_address TEXT, product_code TEXT,
        product_name TEXT, quantity REAL CHECK (quantity >= 0), unit TEXT, lot_number TEXT, delivery_date TEXT,
        metadata_json TEXT NOT NULL DEFAULT '{}', created_at TEXT NOT NULL, updated_at TEXT NOT NULL,
        deleted_at TEXT, deleted_by TEXT,
        serial INTEGER UNIQUE,
        UNIQUE (batch_id, row_number)
      ) STRICT;
      INSERT INTO delivery_items_v8
        SELECT *, ROW_NUMBER() OVER (ORDER BY created_at, id) FROM delivery_items;
      DROP TABLE delivery_items;
      ALTER TABLE delivery_items_v8 RENAME TO delivery_items;
      CREATE INDEX delivery_items_batch_idx ON delivery_items(batch_id);
      CREATE INDEX delivery_items_customer_idx ON delivery_items(customer_code, customer_name);
      CREATE INDEX delivery_items_active_created_idx ON delivery_items(deleted_at, created_at DESC);
      CREATE INDEX delivery_items_active_customer_idx ON delivery_items(deleted_at, customer_name);
      CREATE INDEX delivery_items_active_product_idx ON delivery_items(deleted_at, product_name);
      CREATE INDEX delivery_items_active_date_idx ON delivery_items(deleted_at, delivery_date);
      CREATE TABLE generated_workbooks (
        kind TEXT NOT NULL CHECK (kind IN ('note', 'label')),
        history_id TEXT NOT NULL,
        workbook BLOB NOT NULL,
        PRIMARY KEY (kind, history_id)
      ) STRICT;
      CREATE TRIGGER delivery_items_serial AFTER INSERT ON delivery_items
      WHEN NEW.serial IS NULL BEGIN
        UPDATE delivery_items SET serial = (SELECT COALESCE(MAX(serial), 0) + 1 FROM delivery_items)
        WHERE id = NEW.id;
      END;
    `
  },
  {
    version: 9,
    name: 'active_company_and_template_names',
    rebuild: true,
    sql: `
      CREATE TABLE companies_v9 (
        id TEXT PRIMARY KEY,
        name TEXT NOT NULL,
        address TEXT,
        contact TEXT,
        is_active INTEGER NOT NULL DEFAULT 1 CHECK (is_active IN (0,1)),
        default_delivery_template_id TEXT,
        default_label_template_id TEXT,
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL
      ) STRICT;
      CREATE TABLE excel_templates_v9 (
        id TEXT PRIMARY KEY,
        company_id TEXT NOT NULL REFERENCES companies(id) ON DELETE CASCADE,
        kind TEXT NOT NULL CHECK (kind IN ('delivery_note','label')),
        name TEXT NOT NULL,
        is_active INTEGER NOT NULL DEFAULT 1 CHECK (is_active IN (0,1)),
        current_version_id TEXT,
        created_at TEXT NOT NULL,
        updated_at TEXT NOT NULL
      ) STRICT;
      INSERT INTO companies_v9 SELECT * FROM companies;
      INSERT INTO excel_templates_v9 SELECT * FROM excel_templates;
      DROP TABLE excel_templates;
      DROP TABLE companies;
      ALTER TABLE companies_v9 RENAME TO companies;
      ALTER TABLE excel_templates_v9 RENAME TO excel_templates;
      CREATE UNIQUE INDEX active_company_name ON companies(name) WHERE is_active = 1;
      CREATE UNIQUE INDEX active_template_name ON excel_templates(company_id,kind,name) WHERE is_active = 1;
      CREATE INDEX excel_templates_company_idx ON excel_templates(company_id,kind,is_active);
    `
  },
  require('./party-migration'),
  {
    version: 11,
    name: 'current_template_sources',
    backup: true,
    sql: `
      CREATE TABLE current_template_sources (
        version_id TEXT PRIMARY KEY REFERENCES excel_template_versions(id) ON DELETE CASCADE,
        batch_id TEXT NOT NULL REFERENCES import_batches(id),
        pinned_json TEXT NOT NULL, missing_json TEXT NOT NULL
      ) STRICT;
      CREATE INDEX note_source_item ON delivery_note_items(item_id);
      CREATE INDEX imported_item ON import_source_rows(delivery_item_id);
      CREATE INDEX note_template_version ON delivery_notes(template_version_id);
      CREATE INDEX label_template_version ON label_batches(template_version_id);
      INSERT OR REPLACE INTO app_settings(key,value_json,created_at,updated_at)
      SELECT 'internal.activeMaster',json_quote(id),datetime('now'),datetime('now') FROM import_batches
      WHERE status='imported' AND valid_rows>0 AND json_type(metadata_json,'$.businessSource') IS NULL
        AND EXISTS (SELECT 1 FROM json_each(import_batches.metadata_json,'$.worksheets') s WHERE json_array_length(s.value,'$.fields')>0)
        AND NOT EXISTS (SELECT 1 FROM app_settings a JOIN import_batches b ON b.id=json_extract(a.value_json,'$')
          WHERE a.key='internal.activeMaster' AND b.status='imported')
      ORDER BY created_at DESC, rowid DESC LIMIT 1;
    `,
    after: database => require('./current-master').refreshMappings(database)
  },
  require('./delivery-memory').migration,
  require('./delivery-memory').defaultsMigration
];
