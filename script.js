// Slide navigation functionality
let currentSlide = 0;
const slides = document.querySelectorAll('.slide');
const totalSlides = slides.length;

// Show specific slide
function showSlide(n) {
    if (n >= totalSlides) {
        currentSlide = 0;
    } else if (n < 0) {
        currentSlide = totalSlides - 1;
    } else {
        currentSlide = n;
    }

    slides.forEach((slide, index) => {
        slide.classList.remove('active');
        if (index === currentSlide) {
            slide.classList.add('active');
        }
    });
    
    // Update navigation button states
    updateNavButtons();
}

// Next slide
function nextSlide() {
    if (currentSlide < totalSlides - 1) {
        showSlide(currentSlide + 1);
    }
}

// Previous slide
function prevSlide() {
    if (currentSlide > 0) {
        showSlide(currentSlide - 1);
    }
}

// Fullscreen functionality
function toggleFullscreen() {
    if (!document.fullscreenElement && 
        !document.webkitFullscreenElement && 
        !document.mozFullScreenElement && 
        !document.msFullscreenElement) {
        // Enter fullscreen
        const element = document.documentElement;
        if (element.requestFullscreen) {
            element.requestFullscreen();
        } else if (element.webkitRequestFullscreen) {
            element.webkitRequestFullscreen();
        } else if (element.mozRequestFullScreen) {
            element.mozRequestFullScreen();
        } else if (element.msRequestFullscreen) {
            element.msRequestFullscreen();
        }
    } else {
        // Exit fullscreen
        if (document.exitFullscreen) {
            document.exitFullscreen();
        } else if (document.webkitExitFullscreen) {
            document.webkitExitFullscreen();
        } else if (document.mozCancelFullScreen) {
            document.mozCancelFullScreen();
        } else if (document.msExitFullscreen) {
            document.msExitFullscreen();
        }
    }
}

// Helper function to convert hex to RGB
function hexToRgb(hex) {
    if (!hex) return null;
    hex = hex.replace('#', '');
    if (hex.length === 3) {
        hex = hex.split('').map(char => char + char).join('');
    }
    const r = parseInt(hex.substring(0, 2), 16);
    const g = parseInt(hex.substring(2, 4), 16);
    const b = parseInt(hex.substring(4, 6), 16);
    return { r, g, b };
}

// Helper function to extract color from element
function getElementColor(element) {
    const computed = window.getComputedStyle(element);
    const color = computed.color || computed.getPropertyValue('color');
    if (color && color.startsWith('#')) {
        return hexToRgb(color);
    } else if (color && color.startsWith('rgb')) {
        const matches = color.match(/\d+/g);
        if (matches && matches.length >= 3) {
            return { r: parseInt(matches[0]), g: parseInt(matches[1]), b: parseInt(matches[2]) };
        }
    }
    return hexToRgb('#2d3748'); // Default color
}

// Helper function to extract background color
function getBackgroundColor(element) {
    const computed = window.getComputedStyle(element);
    const bgColor = computed.backgroundColor || computed.getPropertyValue('background-color');
    if (bgColor && bgColor !== 'rgba(0, 0, 0, 0)' && bgColor !== 'transparent') {
        if (bgColor.startsWith('#')) {
            return hexToRgb(bgColor);
        } else if (bgColor.startsWith('rgb')) {
            const matches = bgColor.match(/\d+/g);
            if (matches && matches.length >= 3) {
                return { r: parseInt(matches[0]), g: parseInt(matches[1]), b: parseInt(matches[2]) };
            }
        }
    }
    return null;
}

// Helper function to get font size in points
function getFontSize(element) {
    const computed = window.getComputedStyle(element);
    const fontSize = computed.fontSize;
    if (fontSize) {
        const size = parseFloat(fontSize);
        // Convert px to pt (1px ≈ 0.75pt, but we'll use a better conversion)
        return Math.round(size * 0.75);
    }
    return 14;
}

// Helper function to check if element is bold
function isBold(element) {
    const computed = window.getComputedStyle(element);
    const fontWeight = computed.fontWeight;
    return parseInt(fontWeight) >= 600 || fontWeight === 'bold' || 
           element.tagName.startsWith('H') ||
           element.classList.contains('font-bold') ||
           element.classList.contains('font-semibold');
}

// Download as PPTX with full styling
async function downloadAsPPTX() {
    try {
        const pptx = new PptxGenJS();
        pptx.layout = 'LAYOUT_WIDE';
        
        // Set presentation properties
        pptx.author = 'C S Sachindra';
        pptx.company = 'SISYA';
        pptx.title = 'SISYA - Major Deliverables Report';
        pptx.subject = 'Major Deliverables Report (26 Feb 2025 → 19 Nov 2025)';
        
        // Process each slide
        slides.forEach((slideElement, index) => {
            const slide = pptx.addSlide();
            
            // Get slide container
            const slideContainer = slideElement.querySelector('.slide-container');
            if (!slideContainer) return;
            
            // Get background color of slide container
            const bgColor = getBackgroundColor(slideContainer);
            if (bgColor) {
                slide.background = { color: `#${bgColor.r.toString(16).padStart(2, '0')}${bgColor.g.toString(16).padStart(2, '0')}${bgColor.b.toString(16).padStart(2, '0')}` };
            }
            
            // Extract header/title
            const header = slideContainer.querySelector('.header');
            if (header) {
                const headerBg = getBackgroundColor(header) || hexToRgb('#1a365d');
                const headerTitle = header.querySelector('h1, h2, .text-2xl, .text-3xl, .text-4xl, .text-5xl');
                if (headerTitle) {
                    const titleText = headerTitle.textContent.trim();
                    const titleColor = getElementColor(headerTitle);
                    const titleSize = getFontSize(headerTitle);
                    
                    // Add header background
                    slide.addShape(pptx.ShapeType.rect, {
                        x: 0,
                        y: 0,
                        w: 10,
                        h: 0.8,
                        fill: { color: `#${headerBg.r.toString(16).padStart(2, '0')}${headerBg.g.toString(16).padStart(2, '0')}${headerBg.b.toString(16).padStart(2, '0')}` },
                        line: { color: 'FFFFFF', width: 0 }
                    });
                    
                    // Add title
                    slide.addText(titleText, {
                        x: 0.5,
                        y: 0.1,
                        w: 9,
                        h: 0.6,
                        fontSize: titleSize,
                        bold: isBold(headerTitle),
                        color: `#${titleColor.r.toString(16).padStart(2, '0')}${titleColor.g.toString(16).padStart(2, '0')}${titleColor.b.toString(16).padStart(2, '0')}`,
                        align: 'left',
                        valign: 'middle'
                    });
                }
            }
            
            // Extract main content
            const contentWrapper = slideContainer.querySelector('.content-wrapper');
            if (contentWrapper) {
                let yPos = header ? 1.0 : 0.5;
                
                // Process deliverable cards
                const cards = contentWrapper.querySelectorAll('.deliverable-card, .system-card, .impact-category, .skill-category');
                if (cards.length > 0) {
                    cards.forEach((card, cardIdx) => {
                        if (yPos > 6.5) return;
                        
                        const cardBg = getBackgroundColor(card);
                        const cardStyle = window.getComputedStyle(card);
                        const borderLeft = cardStyle.borderLeftWidth;
                        const borderColor = cardStyle.borderLeftColor;
                        
                        // Extract card title
                        const cardTitle = card.querySelector('.deliverable-title, .system-title, .category-title, h1, h2, h3, .text-xl, .text-2xl');
                        if (cardTitle) {
                            const titleText = cardTitle.textContent.trim();
                            const titleColor = getElementColor(cardTitle);
                            const titleSize = getFontSize(cardTitle);
                            
                            slide.addText(titleText, {
                                x: 0.5,
                                y: yPos,
                                w: 9,
                                h: 0.4,
                                fontSize: titleSize,
                                bold: isBold(cardTitle),
                                color: `#${titleColor.r.toString(16).padStart(2, '0')}${titleColor.g.toString(16).padStart(2, '0')}${titleColor.b.toString(16).padStart(2, '0')}`,
                                align: 'left'
                            });
                            yPos += 0.5;
                        }
                        
                        // Extract list items
                        const listItems = card.querySelectorAll('li, .feature-list li, .item-list li');
                        listItems.forEach((li, liIdx) => {
                            if (yPos > 6.5) return;
                            const text = li.textContent.trim();
                            if (!text || text.length < 3) return;
                            
                            const textColor = getElementColor(li);
                            const textSize = getFontSize(li);
                            
                            slide.addText(`• ${text}`, {
                                x: 0.7,
                                y: yPos,
                                w: 8.5,
                                h: 0.3,
                                fontSize: textSize,
                                bold: isBold(li),
                                color: `#${textColor.r.toString(16).padStart(2, '0')}${textColor.g.toString(16).padStart(2, '0')}${textColor.b.toString(16).padStart(2, '0')}`,
                                align: 'left',
                                bullet: { type: 'number', code: '1.' }
                            });
                            yPos += 0.35;
                        });
                        
                        // Extract paragraphs
                        const paragraphs = card.querySelectorAll('p:not(.system-title):not(.category-title)');
                        paragraphs.forEach((p) => {
                            if (yPos > 6.5) return;
                            const text = p.textContent.trim();
                            if (!text || text.length < 3) return;
                            
                            const textColor = getElementColor(p);
                            const textSize = getFontSize(p);
                            
                            slide.addText(text, {
                                x: 0.5,
                                y: yPos,
                                w: 9,
                                h: 0.3,
                                fontSize: textSize,
                                bold: isBold(p),
                                color: `#${textColor.r.toString(16).padStart(2, '0')}${textColor.g.toString(16).padStart(2, '0')}${textColor.b.toString(16).padStart(2, '0')}`,
                                align: 'left',
                                breakLine: true
                            });
                            yPos += 0.4;
                        });
                        
                        yPos += 0.2; // Space between cards
                    });
                } else {
                    // Fallback: extract all text elements
                    const textElements = contentWrapper.querySelectorAll('p, li, h1, h2, h3, h4, h5, h6');
                    textElements.forEach((elem) => {
                        if (yPos > 6.5) return;
                        const text = elem.textContent.trim();
                        if (!text || text.length < 3) return;
                        
                        const textColor = getElementColor(elem);
                        const textSize = getFontSize(elem);
                        
                        slide.addText(text, {
                            x: 0.5,
                            y: yPos,
                            w: 9,
                            h: 0.3,
                            fontSize: textSize,
                            bold: isBold(elem),
                            color: `#${textColor.r.toString(16).padStart(2, '0')}${textColor.g.toString(16).padStart(2, '0')}${textColor.b.toString(16).padStart(2, '0')}`,
                            align: 'left',
                            breakLine: true
                        });
                        yPos += 0.4;
                    });
                }
            } else {
                // For title slides (like slide 1)
                const titleSlide = slideContainer.querySelector('h1, h2, .text-5xl, .text-4xl');
                if (titleSlide) {
                    const titleText = titleSlide.textContent.trim();
                    const titleColor = getElementColor(titleSlide);
                    const titleSize = getFontSize(titleSlide);
                    
                    slide.addText(titleText, {
                        x: 0.5,
                        y: 3,
                        w: 9,
                        h: 1,
                        fontSize: titleSize,
                        bold: isBold(titleSlide),
                        color: `#${titleColor.r.toString(16).padStart(2, '0')}${titleColor.g.toString(16).padStart(2, '0')}${titleColor.b.toString(16).padStart(2, '0')}`,
                        align: 'center',
                        valign: 'middle'
                    });
                }
            }
        });
        
        // Generate and download
        const filename = 'SISYA_Major_Deliverables_Report.pptx';
        await pptx.writeFile({ fileName: filename });
        
        // Show notification
        console.log('PPTX file downloaded successfully with full styling!');
    } catch (error) {
        console.error('Error generating PPTX:', error);
        alert('Error generating PPTX file. Please check the console for details.');
    }
}

// Keyboard navigation
document.addEventListener('keydown', (e) => {
    if (e.key === 'ArrowRight' || e.key === 'ArrowDown' || e.key === ' ') {
        e.preventDefault();
        nextSlide();
        updateNavButtons();
    } else if (e.key === 'ArrowLeft' || e.key === 'ArrowUp') {
        e.preventDefault();
        prevSlide();
        updateNavButtons();
    } else if (e.key === 'f' || e.key === 'F') {
        // F key for fullscreen
        e.preventDefault();
        toggleFullscreen();
    } else if (e.key === 'd' || e.key === 'D') {
        // D key for download PPTX
        e.preventDefault();
        downloadAsPPTX();
    } else if (e.key === 'Escape') {
        // ESC key to exit fullscreen
        if (document.fullscreenElement || 
            document.webkitFullscreenElement || 
            document.mozFullScreenElement || 
            document.msFullscreenElement) {
            toggleFullscreen();
        }
    }
});

// Update navigation button states
function updateNavButtons() {
    const prevBtn = document.getElementById('prevBtn');
    const nextBtn = document.getElementById('nextBtn');
    
    if (prevBtn) {
        prevBtn.disabled = currentSlide === 0;
    }
    if (nextBtn) {
        nextBtn.disabled = currentSlide === totalSlides - 1;
    }
}

// Add event listeners for arrow buttons
document.addEventListener('DOMContentLoaded', () => {
    const prevBtn = document.getElementById('prevBtn');
    const nextBtn = document.getElementById('nextBtn');
    
    if (prevBtn) {
        prevBtn.addEventListener('click', () => {
            prevSlide();
        });
    }
    
    if (nextBtn) {
        nextBtn.addEventListener('click', () => {
            nextSlide();
        });
    }
    
    // Initial button state update
    updateNavButtons();
});

// Initialize
showSlide(0);

