/* eslint-disable react/prop-types */
import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import { mergeStyleSets } from '@fluentui/react/lib/Styling';
import { SliderRecord, ImageSliderProps } from '../utils/interfaces';
import '../css/image-slider.css';

// ─────────────────────────────────────────────────────────────────────────────
// Placeholders shown when no real data is available (design-time / empty state)
// ─────────────────────────────────────────────────────────────────────────────

const PLACEHOLDER_ITEMS: SliderRecord[] = [
    {
        id: 'placeholder-1',
        name: 'Sample Image 1',
        imageUrl: 'https://fabricweb.azureedge.net/fabric-website/placeholders/350x150.png',
        isFolder: false,
    },
    {
        id: 'placeholder-2',
        name: 'Sample Image 2',
        imageUrl: 'https://fabricweb.azureedge.net/fabric-website/placeholders/500x250.png',
        isFolder: false,
    },
];

// ─────────────────────────────────────────────────────────────────────────────
// Folder / broken-image placeholder
// A minimal grey card shown when the src fails to load at runtime.
// ─────────────────────────────────────────────────────────────────────────────

const ImageFallback: React.FC<{ name: string }> = ({ name }) => (
    <div
        style={{
            width: '100%',
            height: '100%',
            flexShrink: 0,
            flexGrow: 0,
            display: 'flex',
            flexDirection: 'column',
            alignItems: 'center',
            justifyContent: 'center',
            background: '#f3f2f1',
            color: '#605e5c',
            fontSize: '0.85rem',
            fontFamily: "Segoe UI, SegoeUI, 'Helvetica Neue', Helvetica, Arial, sans-serif",
            gap: '0.5rem',
        }}
    >
        <Icon iconName="Page" style={{ fontSize: '3rem', color: '#c8c6c4' }} />
        <span style={{ maxWidth: '80%', textAlign: 'center', wordBreak: 'break-word' }}>{name || 'File'}</span>
    </div>
);

// ─────────────────────────────────────────────────────────────────────────────
// Single slide — handles its own load-error state so one bad image
// never crashes the whole slider.
// ─────────────────────────────────────────────────────────────────────────────

interface SlideProps {
    record: SliderRecord;
    offset: number; // CSS translate percentage
    onClick: () => void;
}

const Slide: React.FC<SlideProps> = React.memo(({ record, offset, onClick }) => {
    const [errored, setErrored] = React.useState(false);

    // Reset error state when the URL changes (e.g. dataset refresh)
    React.useEffect(() => {
        setErrored(false);
    }, [record.imageUrl]);

    const slideStyle: React.CSSProperties = {
        translate: `${offset}%`,
        flexShrink: 0,
        flexGrow: 0,
        width: '100%',
        height: '100%',
        transition: 'translate 300ms ease-in-out',
        cursor: 'pointer',
    };

    if (errored) {
        return (
            <div style={slideStyle} onClick={onClick}>
                <ImageFallback name={record.name} />
            </div>
        );
    }

    return (
        <img
            src={record.imageUrl}
            alt={record.name}
            aria-label={record.name}
            className="img-slider-img"
            style={{ translate: `${offset}%`, cursor: 'pointer' }}
            onClick={onClick}
            loading="lazy"
            onError={() => {
                console.warn(`[ImageSliderPCF] Image failed to load for record "${record.name}":`, record.imageUrl);
                setErrored(true);
            }}
        />
    );
});

Slide.displayName = 'Slide';

// ─────────────────────────────────────────────────────────────────────────────
// Main slider
// ─────────────────────────────────────────────────────────────────────────────

export const ImageSlider = React.memo((props: ImageSliderProps) => {
    const { items = [], width, iconColour } = props;
    const [currentIndex, setCurrentIndex] = React.useState(0);

    // Filter out folders / records with no URL — they have nowhere useful to render
    const visibleItems = React.useMemo(() => {
        const filtered = items.filter((r) => !r.isFolder && r.imageUrl);
        return filtered.length > 0 ? filtered : PLACEHOLDER_ITEMS;
    }, [items]);

    // Keep index in bounds when the list shrinks (e.g. after a filter change)
    const safeIndex = Math.min(currentIndex, visibleItems.length - 1);
    React.useEffect(() => {
        if (currentIndex >= visibleItems.length) {
            setCurrentIndex(0);
        }
    }, [visibleItems.length, currentIndex]);

    // Fluent icon styles
    const classes = mergeStyleSets({
        iconArrow: { fontSize: '2em', color: iconColour },
        iconDot: { color: iconColour },
    });

    // Navigation
    const goTo = React.useCallback(
        (index: number) => {
            setCurrentIndex(Math.max(0, Math.min(index, visibleItems.length - 1)));
        },
        [visibleItems.length],
    );

    const handleKeyDown = React.useCallback(
        (e: React.KeyboardEvent<HTMLDivElement>) => {
            if (e.key === 'ArrowLeft') goTo(safeIndex - 1);
            else if (e.key === 'ArrowRight') goTo(safeIndex + 1);
        },
        [safeIndex, goTo],
    );

    function openFullSize() {
        const url = visibleItems[safeIndex]?.imageUrl;
        if (url) window.open(url, '_blank');
    }

    const currentRecord = visibleItems[safeIndex];

    const rootStyle = React.useMemo(
        () =>
            ({
                maxWidth: '1200px',
                width: width || '100%',
                aspectRatio: '16/9',
                margin: '0 auto',
            }) as React.CSSProperties,
        [width],
    );

    return (
        <div style={rootStyle} onKeyDown={handleKeyDown} tabIndex={0} aria-label="Image Slider">
            <div className="img-slider-container">
                {/* Slide strip */}
                <div className="img-slider-image-div">
                    {visibleItems.map((record, index) => (
                        <Slide
                            key={record.id}
                            record={record}
                            offset={-100 * (safeIndex - index)}
                            onClick={openFullSize}
                        />
                    ))}
                </div>

                {/* Caption */}
                {currentRecord?.name && (
                    <div
                        style={{
                            position: 'absolute',
                            bottom: '2rem',
                            left: 0,
                            right: 0,
                            textAlign: 'center',
                            color: '#fff',
                            textShadow: '0 1px 3px rgba(0,0,0,0.8)',
                            fontSize: '0.85rem',
                            padding: '0 3rem',
                            pointerEvents: 'none',
                            fontFamily: "Segoe UI, SegoeUI, 'Helvetica Neue', Helvetica, Arial, sans-serif",
                        }}
                    >
                        {currentRecord.name}
                    </div>
                )}

                {/* Previous arrow */}
                {safeIndex > 0 && (
                    <button
                        onClick={() => goTo(safeIndex - 1)}
                        className="img-slider-btn"
                        style={{ left: '0' }}
                        aria-label="Previous image"
                    >
                        <Icon iconName="ChevronLeft" className={classes.iconArrow} />
                    </button>
                )}

                {/* Next arrow */}
                {safeIndex < visibleItems.length - 1 && (
                    <button
                        onClick={() => goTo(safeIndex + 1)}
                        className="img-slider-btn"
                        style={{ right: '0' }}
                        aria-label="Next image"
                    >
                        <Icon iconName="ChevronRight" className={classes.iconArrow} />
                    </button>
                )}

                {/* Dot navigation */}
                <div className="img-slider-dots">
                    {visibleItems.map((record, index) => (
                        <button
                            key={record.id}
                            className="img-slider-dot-btn"
                            aria-label={`Go to image ${index + 1}: ${record.name}`}
                            aria-current={safeIndex === index ? 'true' : 'false'}
                            onClick={() => goTo(index)}
                        >
                            {safeIndex === index ? (
                                <Icon iconName="Location" className={classes.iconDot} />
                            ) : (
                                <Icon iconName="LocationCircle" className={classes.iconDot} />
                            )}
                        </button>
                    ))}
                </div>
            </div>
        </div>
    );
});

ImageSlider.displayName = 'ImageSlider';

export default ImageSlider;
