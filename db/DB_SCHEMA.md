# Database Schema

## Overview

The application uses SQLite. The configured database file is `db/markbook.db`, resolved from `config/config.json`.

The schema has three logical areas:

1. **Schema metadata** — `schema_info`
2. **Current student markbook records** — `markbook_rows`
3. **Import and change tracking** — `import_batches` and `student_events`

The database is intentionally denormalized: `row_data_json` stores the dynamic spreadsheet fields for a student, while commonly queried identifiers and lifecycle metadata are also stored as columns.

## Tables

### `schema_info`

Stores the application database schema version.

| Column | Type | Constraints | Description |
|---|---|---|---|
| `schema_version` | INTEGER | NOT NULL | Schema version number. The application currently records version `1`. |

There is no primary key. `ensure_database()` uses `INSERT OR REPLACE`, so the intended data shape is a single version row, although the table itself does not enforce that invariant.

### `markbook_rows`

Stores the current record and lifecycle state for one student/teacher/class combination.

| Column | Type | Constraints | Description |
|---|---|---|---|
| `id` | INTEGER | PRIMARY KEY, AUTOINCREMENT | Internal row identifier. |
| `school_id` | TEXT | — | Student identifier. Internally uppercased for tracking keys. Also represented as `StudentPK` or `SchoolID` in imported data. |
| `classname` | TEXT | — | Class name. Internally uppercased for tracking keys. |
| `teachers_name` | TEXT | — | Teacher code/name. Internally uppercased for tracking keys. |
| `record_date` | TEXT | — | Optional record date, stored as text. |
| `status` | TEXT | NOT NULL, DEFAULT `CREATE` | Lifecycle status: `CREATE`, `UPDATE`, `RESTORE`, or `DELETE`. |
| `source_workbook` | TEXT | NOT NULL | Filename or workbook identifier for the import source. |
| `source_sheet` | TEXT | NOT NULL | Spreadsheet sheet name. |
| `source_row` | INTEGER | NOT NULL | Source spreadsheet row number. |
| `row_data_json` | TEXT | NOT NULL | JSON object containing the dynamic/imported spreadsheet fields. |
| `image_data` | BLOB | — | Optional student image bytes. |
| `image_mime_type` | TEXT | — | MIME type of `image_data`. |
| `image_filename` | TEXT | — | Original image filename. |
| `image_sha256` | TEXT | — | SHA-256 digest of the image contents. |
| `imported_at` | TEXT | NOT NULL | Last import timestamp. |
| `row_hash` | TEXT | — | SHA-256 hash of normalized `row_data_json` for change detection. |
| `deleted_at` | TEXT | — | Timestamp when marked deleted; `NULL` while active or restored. |
| `first_seen_at` | TEXT | — | Timestamp when first imported. |
| `last_updated_at` | TEXT | — | Timestamp of the latest lifecycle or data update. |

The original table definition has a uniqueness constraint:

```sql
UNIQUE(source_workbook, source_sheet, source_row, record_date)
```

Change tracking instead identifies a logical student record using the compound key:

```text
(school_id, teachers_name, classname)
```

The compound key is not declared as a database constraint.

#### `row_data_json`

This JSON object is normalized before hashing and comparison. Metadata fields are excluded from normalized data and hashing. Typical application fields include:

- `StudentPK` — student identifier
- `SchoolID` or `school_id` — student identifier fallback
- `TeacherCode`, `TeacherName`, or `teachers_name` — teacher identifier
- `ClassName` or `classname` — class identifier
- Student data fields imported from the workbook

The application normalizes strings by trimming and converting blank values to `NULL`. Dates and datetime values are serialized to ISO format.

### `import_batches`

One row represents one spreadsheet import attempt.

| Column | Type | Constraints | Description |
|---|---|---|---|
| `id` | INTEGER | PRIMARY KEY, AUTOINCREMENT | Batch identifier. |
| `filename` | TEXT | NOT NULL | Imported workbook filename. |
| `imported_at` | TEXT | NOT NULL | Import timestamp. |
| `imported_by` | TEXT | — | Reserved for future attribution; currently `NULL`. |
| `created` | INTEGER | NOT NULL, DEFAULT `0` | Number of created records. |
| `updated` | INTEGER | NOT NULL, DEFAULT `0` | Number of updated or restored records. |
| `deleted` | INTEGER | NOT NULL, DEFAULT `0` | Number of records marked deleted. |
| `unchanged` | INTEGER | NOT NULL, DEFAULT `0` | Number of records whose data did not change. |
| `errors` | INTEGER | NOT NULL, DEFAULT `0` | Number of import errors. |

### `student_events`

Append-only audit entries describing changes made during an import batch.

| Column | Type | Constraints | Description |
|---|---|---|---|
| `id` | INTEGER | PRIMARY KEY, AUTOINCREMENT | Event identifier. |
| `batch_id` | INTEGER | NOT NULL | Associated import batch. |
| `TeacherCode` | TEXT | NOT NULL | Affected teacher code. |
| `StudentPK` | TEXT | NOT NULL | Affected student identifier. |
| `ClassName` | TEXT | NOT NULL, DEFAULT `''` | Affected class name. |
| `action` | TEXT | NOT NULL, CHECK in (`create`, `update`, `delete`, `restore`) | Event lifecycle action. |
| `changes` | TEXT | NOT NULL | JSON object containing field-level differences or the deleted/created payload. |
| `created_at` | TEXT | NOT NULL | Event timestamp. |

Although `batch_id` is logically related to `import_batches.id`, there is no declared foreign-key constraint.

## Relationships

```text
import_batches 1 ─── 0..n student_events
```

A batch may produce multiple student events. The relationship is maintained by `student_events.batch_id`, but SQLite does not enforce it with a foreign key.

The relationship between events and current student records is logical, using:

```text
student_events.TeacherCode  ↔ markbook_rows.teachers_name
student_events.StudentPK    ↔ markbook_rows.school_id
student_events.ClassName    ↔ markbook_rows.classname
```

These relationships are also not enforced by database constraints.

## Indexes

| Table | Index | Columns |
|---|---|---|
| `markbook_rows` | `idx_markbook_school_id` | `school_id` |
| `markbook_rows` | `idx_markbook_classname` | `classname` |
| `markbook_rows` | `idx_markbook_record_date` | `record_date` |
| `markbook_rows` | `idx_markbook_teacher_school` | `teachers_name`, `school_id` |
| `student_events` | `idx_student_events_key` | `TeacherCode`, `StudentPK`, `ClassName`, `created_at` |
| `student_events` | `idx_student_events_batch` | `batch_id` |

SQLite may also maintain indexes for primary keys, AUTOINCREMENT tables, and the `UNIQUE` constraint.

## Lifecycle Behavior

### Create

A new `(school_id, teachers_name, classname)` record is inserted with:

- status `CREATE`
- `deleted_at = NULL`
- `first_seen_at`, `last_updated_at`, and `imported_at` set to the import timestamp
- a normalized SHA-256 `row_hash`

A `create` event is appended to `student_events`.

### Update

An active record is updated when its normalized data or image metadata changes. It receives:

- status `UPDATE`
- a revised `row_hash`
- a revised `last_updated_at` and `imported_at`
- a field-level `update` event

If the normalized data and image metadata are unchanged, the record is counted as unchanged and no event is appended.

### Delete

In scoped imports, incoming records absent from the applicable import scope receive:

- status `DELETE`
- a `deleted_at` timestamp
- a revised `last_updated_at`
- a `delete` event containing the previous payload

The row is normally retained for audit and restore behavior; purge operations can physically remove `DELETE` rows.

### Restore

If a previously deleted logical record appears in a later import, the existing row is restored with:

- status `RESTORE`
- `deleted_at = NULL`
- revised payload and hash
- revised timestamps
- a `restore` event

## Safety and Import Rules

- Incoming rows must have `StudentPK`/`SchoolID`, `TeacherCode`/`TeacherName`, and `ClassName` values.
- Duplicate `(StudentPK, TeacherCode, ClassName)` rows are merged before processing.
- Delete scope may be `teacher`, `all`, or `none`.
- Imports have a delete percentage threshold to prevent accidental broad removals. A `force` override is required when the deletion percentage exceeds the threshold.
- Import processing is transactional; batch and event changes are committed with the record changes.
- Purging deleted rows permanently deletes rows with `status = 'DELETE'`.

## Schema Evolution

The application creates and migrates the database at startup using `ensure_database()` and `ensure_tracking_schema()`.

Tracked migrations include adding:

- `image_data`, `image_mime_type`, `image_filename`, `image_sha256`, and `status` to `markbook_rows`
- `row_hash`, `deleted_at`, `first_seen_at`, and `last_updated_at` to `markbook_rows`
- `ClassName` to `student_events`

Existing missing columns are detected through `PRAGMA table_info()` and added with `ALTER TABLE`.

`Test.taken_on` (ISO date the test was sat) is filled in by imports and may be NULL; the student report orders tests by it.

## student_observations

Teacher observations, created on first use (`modules/observations.py`). One row per save; the latest row per student and teacher holds the current ratings. `comments` is only the text added at that save, so the history is all rows' comments with `recorded_at`. Not removed by clearing or re-importing markbook rows.

- `id`, `school_id` (the student), `teacher`, `recorded_at` (ISO 8601, UTC), `comments`
- Percentages 0-100, NULL when not rated: `listen_actively`, `participate`, `show_respect`, `take_responsibility`, `work_independently`, `persevere`, `stay_organised`, `respond_to_feedback`, `peer_interaction`

## Data Timestamp Format

Application timestamps are stored as ISO 8601 text strings, for example:

```text
2026-12-05T14:30:15
```

Dates may be stored in ISO format as text depending on the source field and normalization process.
