import { IInputs, IOutputs } from './generated/ManifestTypes';
import * as React from 'react';
import { ImageSlider } from './components/imageslider';
import { SliderRecord, ImageSliderProps } from './utils/interfaces';

// ─────────────────────────────────────────────────────────────────────────────
// Types
// ─────────────────────────────────────────────────────────────────────────────

type PCFRecord = ComponentFramework.PropertyHelper.DataSetApi.EntityRecord;
type PCFColumn = ComponentFramework.PropertyHelper.DataSetApi.Column;

/** Shape returned by Power Apps for a SharePoint Thumbnail column. */
interface ThumbnailObject {
    Large?: string;
    Medium?: string;
    Small?: string;
    [key: string]: unknown;
}

// ─────────────────────────────────────────────────────────────────────────────
// Value inspection helpers
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Returns true when the value looks like a SharePoint Thumbnail object,
 * i.e. a plain object that contains at least one of Large / Medium / Small.
 */
function isThumbnailObject(value: unknown): value is ThumbnailObject {
    if (!value || typeof value !== 'object' || Array.isArray(value)) return false;
    const obj = value as Record<string, unknown>;
    return typeof obj['Large'] === 'string' || typeof obj['Medium'] === 'string' || typeof obj['Small'] === 'string';
}

/**
 * Extracts the best available URL from a value that may be:
 *   • A ThumbnailObject  { Large, Medium, Small }
 *   • A PCF ImageObject  { thumbnailUrl, fileContent, mimeType }
 *   • A plain URL string
 *   • null / undefined / anything else  → returns ''
 */
function extractUrl(value: unknown): string {
    if (!value) return '';

    // Plain URL string (legacy text columns, or already-coerced values)
    if (typeof value === 'string') return value.trim();

    if (typeof value === 'object' && !Array.isArray(value)) {
        const obj = value as Record<string, unknown>;

        // SharePoint Thumbnail object — priority order: Large → Medium → Small
        for (const key of ['Large', 'Medium', 'Small']) {
            if (typeof obj[key] === 'string' && obj[key]) return (obj[key] as string).trim();
        }

        // PCF ImageObject with a ready-to-use thumbnail URL
        if (typeof obj['thumbnailUrl'] === 'string' && obj['thumbnailUrl']) {
            return (obj['thumbnailUrl'] as string).trim();
        }

        // PCF ImageObject with raw base64 content
        if (typeof obj['fileContent'] === 'string' && obj['fileContent']) {
            const mime = (obj['mimeType'] as string) || 'image/jpeg';
            return `data:${mime};base64,${obj['fileContent']}`;
        }
    }

    return '';
}

// ─────────────────────────────────────────────────────────────────────────────
// Column discovery
// ─────────────────────────────────────────────────────────────────────────────

/** Log the full column schema — visible in browser DevTools. */
function logColumns(columns: PCFColumn[]): void {
    console.group('[ImageSliderPCF] Dataset columns (' + columns.length + ' total)');
    columns.forEach((col) => {
        console.log(
            `  name="${col.name}"  displayName="${col.displayName}"  dataType="${col.dataType}"  alias="${col.alias}"`,
        );
    });
    console.groupEnd();
}

/**
 * Returns the internal column name (alias) for the thumbnail column.
 *
 * Detection order:
 *   1. Explicit override from the app maker (thumbnailColumnOverride property)
 *   2. Column whose dataType contains "image" or "thumbnail" (case-insensitive)
 *   3. Any column whose displayName contains "thumbnail" (case-insensitive)
 *   4. First column whose first-record value is a ThumbnailObject at runtime
 *
 * The caller passes the first record so strategy 4 can probe actual values.
 */
function detectThumbnailColumn(columns: PCFColumn[], firstRecord: PCFRecord | undefined, override: string): string {
    // Strategy 1 — explicit override
    if (override && override.trim()) {
        console.log('[ImageSliderPCF] Using thumbnail column override:', override.trim());
        return override.trim();
    }

    // Strategy 2 — dataType heuristic
    const byType = columns.find((c) => /image|thumbnail/i.test(c.dataType));
    if (byType) {
        console.log(
            '[ImageSliderPCF] Detected thumbnail column by dataType:',
            byType.name,
            '(dataType:',
            byType.dataType + ')',
        );
        return byType.name;
    }

    // Strategy 3 — displayName heuristic
    const byDisplayName = columns.find((c) => /thumbnail/i.test(c.displayName));
    if (byDisplayName) {
        console.log(
            '[ImageSliderPCF] Detected thumbnail column by displayName:',
            byDisplayName.name,
            '(displayName:',
            byDisplayName.displayName + ')',
        );
        return byDisplayName.name;
    }

    // Strategy 4 — probe first record values
    if (firstRecord) {
        for (const col of columns) {
            const val = firstRecord.getValue(col.name);
            if (isThumbnailObject(val)) {
                console.log('[ImageSliderPCF] Detected thumbnail column by value shape:', col.name);
                return col.name;
            }
        }
    }

    console.warn(
        '[ImageSliderPCF] Could not detect thumbnail column. Set thumbnailColumnOverride in the property panel.',
    );
    return '';
}

/**
 * Returns the internal column name for the display name / caption column.
 *
 * Detection order:
 *   1. Explicit override from the app maker
 *   2. Column marked isPrimary
 *   3. Any column whose displayName contains "name" or "title"
 */
function detectNameColumn(columns: PCFColumn[], override: string): string {
    if (override && override.trim()) return override.trim();

    const primary = columns.find((c) => c.isPrimary);
    if (primary) return primary.name;

    const byName = columns.find((c) => /\b(name|title|filename)\b/i.test(c.displayName));
    if (byName) return byName.name;

    return '';
}

// ─────────────────────────────────────────────────────────────────────────────
// Record resolution
// ─────────────────────────────────────────────────────────────────────────────

function resolveRecord(record: PCFRecord, thumbnailCol: string, nameCol: string): SliderRecord {
    const id = record.getRecordId();

    // ── Full diagnostic log for every record ─────────────────────────────────
    console.group(`[ImageSliderPCF] Record: ${id}`);

    if (thumbnailCol) {
        const rawThumb = record.getValue(thumbnailCol);
        console.log('Thumbnail column:', thumbnailCol);
        console.log('  getValue():', rawThumb);
        console.log('  typeof:', typeof rawThumb);
        if (rawThumb && typeof rawThumb === 'object') {
            console.log('  keys:', Object.keys(rawThumb as object));
            console.log('  JSON:', JSON.stringify(rawThumb));
        }
        console.log('  getFormattedValue():', record.getFormattedValue(thumbnailCol));
    } else {
        console.warn('  No thumbnail column detected — record will be skipped');
    }

    // ── Resolve URL ───────────────────────────────────────────────────────────
    let resolvedUrl = '';
    if (thumbnailCol) {
        resolvedUrl = extractUrl(record.getValue(thumbnailCol));
        // Fallback: try getFormattedValue (sometimes returns URL string when getValue returns object)
        if (!resolvedUrl) {
            resolvedUrl = (record.getFormattedValue(thumbnailCol) || '').trim();
        }
    }

    // ── Resolve display name ──────────────────────────────────────────────────
    let name = '';
    if (nameCol) {
        const rawName = record.getValue(nameCol);
        name = typeof rawName === 'string' ? rawName.trim() : (record.getFormattedValue(nameCol) || '').trim();
    }
    if (!name) name = String(id);

    const isFolder = !resolvedUrl;

    console.log('Resolved URL:', resolvedUrl || '(none — will be skipped)');
    console.log('Name:', name);
    console.log('isFolder:', isFolder);
    console.groupEnd();

    return { id, imageUrl: resolvedUrl, name, isFolder };
}

// ─────────────────────────────────────────────────────────────────────────────
// PCF control class
// ─────────────────────────────────────────────────────────────────────────────

export class ImageSliderPCF implements ComponentFramework.ReactControl<IInputs, IOutputs> {
    private notifyOutputChanged: () => void;
    private context: ComponentFramework.Context<IInputs>;
    private items: SliderRecord[] = [];
    private iconColour: string = 'rgb(25,255,255)';

    // Cached column names so detection runs once per dataset refresh, not per record
    private thumbnailColumnName: string = '';
    private nameColumnName: string = '';

    constructor() {}

    public init(
        context: ComponentFramework.Context<IInputs>,
        notifyOutputChanged: () => void,
        _state: ComponentFramework.Dictionary,
    ): void {
        this.notifyOutputChanged = notifyOutputChanged;
        this.context = context;
        this.context.mode.trackContainerResize(true);
    }

    public updateView(context: ComponentFramework.Context<IInputs>): React.ReactElement {
        const isTestHarness = context.userSettings.userId === '{00000000-0000-0000-0000-000000000000}';
        const dataset = context.parameters.items;
        const datasetChanged = context.updatedProperties.indexOf('dataset') > -1;

        if (datasetChanged || isTestHarness) {
            const columns = dataset.columns;
            const overrideThumb = context.parameters.thumbnailColumnOverride?.raw || '';
            const overrideName = context.parameters.nameColumnOverride?.raw || '';
            const firstId = dataset.sortedRecordIds[0];
            const firstRecord = firstId ? dataset.records[firstId] : undefined;

            // Log full schema once per refresh
            logColumns(columns);

            // Detect columns once for this dataset refresh
            this.thumbnailColumnName = detectThumbnailColumn(columns, firstRecord, overrideThumb);
            this.nameColumnName = detectNameColumn(columns, overrideName);

            console.group('[ImageSliderPCF] updateView — dataset refresh');
            console.log('Total records:', dataset.sortedRecordIds.length);
            console.log('Using thumbnail column:', this.thumbnailColumnName || '(none)');
            console.log('Using name column:', this.nameColumnName || '(none)');

            this.items = dataset.sortedRecordIds.map((id) =>
                resolveRecord(dataset.records[id], this.thumbnailColumnName, this.nameColumnName),
            );

            const visible = this.items.filter((r) => !r.isFolder);
            const skipped = this.items.filter((r) => r.isFolder);
            console.log('Visible (have URL):', visible.length);
            console.log(
                'Skipped (no URL / folders):',
                skipped.length,
                skipped.map((r) => r.name),
            );
            console.groupEnd();
        }

        this.iconColour = context.parameters.iconColour?.raw || 'rgb(25,255,255)';
        const allocatedWidth = parseInt(context.mode.allocatedWidth as unknown as string);

        const props: ImageSliderProps = {
            items: this.items,
            width: isNaN(allocatedWidth) ? undefined : allocatedWidth,
            iconColour: this.iconColour,
        };

        return React.createElement(ImageSlider, props);
    }

    public getOutputs(): IOutputs {
        return {};
    }

    public destroy(): void {}
}
