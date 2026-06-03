import { IInputs, IOutputs } from './generated/ManifestTypes';
import * as React from 'react';
import { ImageSlider } from './components/imageslider';
import { SliderRecord, ImageSliderProps } from './utils/interfaces';

// ─────────────────────────────────────────────────────────────────────────────
// URL extraction helpers
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Attempts to pull a usable URL string out of whatever getValue() returns.
 *
 * Power Apps / PCF can return any of the following for image-adjacent columns:
 *   • string          – plain-text URL field or a coerced thumbnail URL
 *   • ImageObject     – { fileContent, mimeType, thumbnailUrl? }
 *   • any other object – inspected for common URL-shaped keys
 *   • null / undefined – column not mapped or folder record
 */
function extractUrlFromValue(
    raw: ReturnType<ComponentFramework.PropertyHelper.DataSetApi.EntityRecord['getValue']>,
): string {
    if (!raw) return '';

    // 1. Plain string — the happy path and legacy support
    if (typeof raw === 'string') {
        return raw.trim();
    }

    // 2. PCF ImageObject / FileObject — { thumbnailUrl?, fileContent, mimeType }
    if (typeof raw === 'object') {
        const obj = raw as unknown as Record<string, unknown>;

        // thumbnailUrl is set when Power Apps provides a preview URL
        if (typeof obj['thumbnailUrl'] === 'string' && obj['thumbnailUrl']) {
            return obj['thumbnailUrl'] as string;
        }

        // Some environments expose the thumbnail URL under these keys
        for (const key of ['Large', 'Medium', 'Small', 'large', 'medium', 'small', 'url', 'Url', 'URL']) {
            if (typeof obj[key] === 'string' && obj[key]) {
                return obj[key] as string;
            }
        }

        // Last resort for ImageObject: base64-encode the file content
        if (typeof obj['fileContent'] === 'string' && obj['fileContent']) {
            const mime = (obj['mimeType'] as string) || 'image/jpeg';
            return `data:${mime};base64,${obj['fileContent']}`;
        }
    }

    return '';
}

/**
 * Reads a property-set column from a record and returns a URL string or ''.
 * Tries getValue() first; falls back to getFormattedValue() which sometimes
 * returns the URL string even when getValue() returns an object.
 */
function readUrlColumn(record: ComponentFramework.PropertyHelper.DataSetApi.EntityRecord, columnName: string): string {
    const raw = record.getValue(columnName);
    const url = extractUrlFromValue(raw);
    if (url) return url;

    // getFormattedValue fallback
    const formatted = record.getFormattedValue(columnName);
    return formatted ? formatted.trim() : '';
}

// ─────────────────────────────────────────────────────────────────────────────
// Record resolution with full diagnostics
// ─────────────────────────────────────────────────────────────────────────────

function resolveRecord(record: ComponentFramework.PropertyHelper.DataSetApi.EntityRecord): SliderRecord {
    const id = record.getRecordId();

    // ── Raw values for every mapped column ──────────────────────────────────
    const rawLarge = record.getValue('ThumbnailLarge');
    const rawMedium = record.getValue('ThumbnailMedium');
    const rawSmall = record.getValue('ThumbnailSmall');
    const rawLegacy = record.getValue('ImageURL');
    const rawName = record.getValue('ImageName');

    // ── Formatted values (fallback layer) ───────────────────────────────────
    const fmtLarge = record.getFormattedValue('ThumbnailLarge');
    const fmtMedium = record.getFormattedValue('ThumbnailMedium');
    const fmtSmall = record.getFormattedValue('ThumbnailSmall');
    const fmtLegacy = record.getFormattedValue('ImageURL');

    // ── Extensive diagnostics — visible in browser DevTools console ──────────
    console.group(`[ImageSliderPCF] Record: ${id}`);

    console.group('ThumbnailLarge');
    console.log('getValue:', rawLarge);
    console.log('typeof:', typeof rawLarge);
    if (rawLarge && typeof rawLarge === 'object') console.log('keys:', Object.keys(rawLarge as object));
    console.log('getFormattedValue:', fmtLarge);
    console.groupEnd();

    console.group('ThumbnailMedium');
    console.log('getValue:', rawMedium);
    console.log('typeof:', typeof rawMedium);
    if (rawMedium && typeof rawMedium === 'object') console.log('keys:', Object.keys(rawMedium as object));
    console.log('getFormattedValue:', fmtMedium);
    console.groupEnd();

    console.group('ThumbnailSmall');
    console.log('getValue:', rawSmall);
    console.log('typeof:', typeof rawSmall);
    if (rawSmall && typeof rawSmall === 'object') console.log('keys:', Object.keys(rawSmall as object));
    console.log('getFormattedValue:', fmtSmall);
    console.groupEnd();

    console.group('ImageURL (legacy)');
    console.log('getValue:', rawLegacy);
    console.log('typeof:', typeof rawLegacy);
    console.log('getFormattedValue:', fmtLegacy);
    console.groupEnd();

    // ── URL resolution: Large → Medium → Small → legacy ─────────────────────
    const urlLarge = extractUrlFromValue(rawLarge) || (fmtLarge ? fmtLarge.trim() : '');
    const urlMedium = extractUrlFromValue(rawMedium) || (fmtMedium ? fmtMedium.trim() : '');
    const urlSmall = extractUrlFromValue(rawSmall) || (fmtSmall ? fmtSmall.trim() : '');
    const urlLegacy = extractUrlFromValue(rawLegacy) || (fmtLegacy ? fmtLegacy.trim() : '');

    const resolvedUrl = urlLarge || urlMedium || urlSmall || urlLegacy;

    const name = (typeof rawName === 'string' ? rawName : record.getFormattedValue('ImageName')) || String(id);

    const isFolder = !resolvedUrl;

    console.log('Resolved URL:', resolvedUrl || '(none — record will be skipped)');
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
            console.group('[ImageSliderPCF] updateView — dataset refresh');
            console.log('Total records from dataset:', dataset.sortedRecordIds.length);

            this.items = dataset.sortedRecordIds.map((id) => resolveRecord(dataset.records[id]));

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

        this.iconColour = context.parameters.iconColour.raw || 'rgb(25,255,255)';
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
