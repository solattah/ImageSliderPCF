/**
 * A single resolved record ready for the slider to render.
 *
 * imageUrl  – The best available thumbnail URL (Large → Medium → Small → legacy ImageURL).
 *             Empty string when no URL could be extracted (folders, non-image files).
 * isFolder  – true when imageUrl is empty; the slider will skip these records.
 */
export interface SliderRecord {
    id: string | number;
    imageUrl: string;
    name: string;
    isFolder: boolean;
}

export interface ImageSliderProps {
    items: SliderRecord[];
    width?: number;
    iconColour?: string;
}
