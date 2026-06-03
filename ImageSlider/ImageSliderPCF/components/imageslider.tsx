import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import { mergeStyleSets } from '@fluentui/react/lib/Styling';
import { ImageSliderItem, ImageSliderProps } from '../utils/interfaces';
import '../css/image-slider.css';

const IMAGES = [
    {
        id: 1,
        name: 'Placeholder 350x150',
        imageUrl: 'https://fabricweb.azureedge.net/fabric-website/placeholders/350x150.png',
    },
    {
        id: 2,
        name: 'Placeholder 500x250',
        imageUrl: 'https://fabricweb.azureedge.net/fabric-website/placeholders/500x250.png',
    },
] as ImageSliderItem[];

export const ImageSlider = React.memo((props: ImageSliderProps) => {
    const { imageUrls = [], width, iconColour } = props;
    const [imageIndex, setImageIndex] = React.useState(0);

    // Filter to only items that have a usable URL, then fall back to placeholders
    const imageList = React.useMemo(() => {
        const valid = imageUrls.filter((item) => item?.imageUrl);
        return valid.length > 0 ? valid : IMAGES;
    }, [imageUrls]);

    // Keep imageIndex in bounds when the list changes
    const safeIndex = Math.min(imageIndex, imageList.length - 1);
    React.useEffect(() => {
        if (imageIndex >= imageList.length) {
            setImageIndex(0);
        }
    }, [imageList, imageIndex]);

    const classes = mergeStyleSets({
        iconArrow: {
            fontSize: '2em',
            color: iconColour,
        },
        iconDot: {
            color: iconColour,
        },
    });

    const IconLeft = () => <Icon iconName="ChevronLeft" className={classes.iconArrow} />;
    const IconRight = () => <Icon iconName="ChevronRight" className={classes.iconArrow} />;
    const IconCircle = () => <Icon iconName="LocationCircle" className={classes.iconDot} />;
    const IconCircleDot = () => <Icon iconName="Location" className={classes.iconDot} />;

    function previousImage() {
        setImageIndex((i) => Math.max(0, i - 1));
    }

    function nextImage() {
        setImageIndex((i) => Math.min(imageList.length - 1, i + 1));
    }

    function downloadImage() {
        const url = imageList[safeIndex]?.imageUrl;
        if (url) {
            window.open(url, '_blank');
        }
    }

    const rootStyle = React.useMemo(() => {
        return {
            maxWidth: '1200px',
            width: width,
            aspectRatio: '16/9',
            margin: '0 auto',
        } as React.CSSProperties;
    }, [width]);

    return (
        <div style={rootStyle}>
            <div className="img-slider-container">
                <div className="img-slider-image-div">
                    {imageList.map((item) => {
                        return (
                            <img
                                key={item.id}
                                src={item.imageUrl}
                                aria-label={item.name ?? ''}
                                className="img-slider-img"
                                style={{ translate: `${-100 * safeIndex}%` }}
                                onClick={downloadImage}
                                loading="lazy"
                            />
                        );
                    })}
                </div>
                {imageList[safeIndex]?.name ?? ''}

                {safeIndex > 0 && (
                    <button onClick={previousImage} className="img-slider-btn" style={{ left: '0' }}>
                        <IconLeft />
                    </button>
                )}
                {safeIndex < imageList.length - 1 && (
                    <button onClick={nextImage} className="img-slider-btn" style={{ right: '0' }}>
                        <IconRight />
                    </button>
                )}

                <div className="img-slider-dots">
                    {imageList.map((_, index) => {
                        return (
                            <button
                                key={index}
                                className="img-slider-dot-btn"
                                aria-label="Image Slider Dot"
                                onClick={() => setImageIndex(index)}
                            >
                                {' '}
                                {safeIndex === index ? <IconCircleDot /> : <IconCircle />}
                            </button>
                        );
                    })}
                </div>
            </div>
        </div>
    );
});

ImageSlider.displayName = 'ImageSlider';

export default ImageSlider;
