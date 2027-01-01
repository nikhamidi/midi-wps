/**
 * Input: PPT operation parameters
 * Output: PPT operation result
 * Pos: macOS add-in PPT handler. If you change this file, update this header and the README in its folder.
 * PPT operation handler - Mac
 * Implements PPT operations with the WPS JavaScript API
 * @author Laowang's team
 */

// Colour schemes (check the design guidelines before changing them)
var COLOR_SCHEMES = {
    business: { title: 0x2F5496, body: 0x333333 },
    tech: { title: 0x00B0F0, body: 0x404040 },
    creative: { title: 0xFF6B6B, body: 0x4A4A4A },
    minimal: { title: 0x000000, body: 0x666666 }
};

/**
 * Get the current presentation
 */
function getActivePresentation(params) {
    try {
        var app = Application;
        var pres = app.ActivePresentation;
        if (!pres) {
            return { success: false, error: 'No presentation is open' };
        }

        var slides = [];
        for (var i = 1; i <= pres.Slides.Count; i++) {
            var slide = pres.Slides.Item(i);
            var shapes = [];
            for (var j = 1; j <= slide.Shapes.Count; j++) {
                var shape = slide.Shapes.Item(j);
                var text = '';
                try {
                    if (shape.HasTextFrame && shape.TextFrame.HasText) {
                        var fullText = shape.TextFrame.TextRange.Text;
                        text = fullText.substring(0, Math.min(50, fullText.length));
                    }
                } catch (e) {}
                shapes.push({ name: shape.Name, type: shape.Type, text: text });
            }
            slides.push({ index: i, shapeCount: slide.Shapes.Count, shapes: shapes });
        }

        return {
            success: true,
            data: {
                name: pres.Name,
                path: pres.FullName,
                slideCount: pres.Slides.Count,
                slides: slides
            }
        };
    } catch (e) {
        return { success: false, error: 'Failed to get presentation information: ' + e.message };
    }
}

/**
 * Add a slide
 * @param {Object} params - { layout: 'title'|'title_content'|'blank'|'two_column', position: number, title: string }
 */
function addSlide(params) {
    try {
        var app = Application;
        var pres = app.ActivePresentation;
        if (!pres) {
            return { success: false, error: 'No presentation is open' };
        }

        var layouts = { title: 1, title_content: 2, blank: 12, two_column: 3 };
        var layoutType = layouts[params.layout] || 2;
        var position = params.position || (pres.Slides.Count + 1);

        var slide = pres.Slides.Add(position, layoutType);

        if (params.title && slide.Shapes.HasTitle) {
            slide.Shapes.Title.TextFrame.TextRange.Text = params.title;
        }

        return { success: true, data: { slideIndex: position } };
    } catch (e) {
        return { success: false, error: 'Failed to add a slide: ' + e.message };
    }
}

/**
 * Add a text box
 * @param {Object} params - { slideIndex, text, left, top, width, height, fontSize, fontName }
 */
function addTextBox(params) {
    try {
        var app = Application;
        var pres = app.ActivePresentation;
        if (!pres) {
            return { success: false, error: 'No presentation is open' };
        }

        var slideIndex = params.slideIndex || app.ActiveWindow.Selection.SlideRange.SlideIndex;
        var slide = pres.Slides.Item(slideIndex);

        var left = params.left || 100;
        var top = params.top || 100;
        var width = params.width || 400;
        var height = params.height || 50;

        // 1 = msoTextOrientationHorizontal
        var shape = slide.Shapes.AddTextbox(1, left, top, width, height);
        shape.TextFrame.TextRange.Text = params.text || '';

        if (params.fontSize) {
            shape.TextFrame.TextRange.Font.Size = params.fontSize;
        }
        if (params.fontName) {
            shape.TextFrame.TextRange.Font.Name = params.fontName;
        }

        return { success: true, data: { shapeName: shape.Name } };
    } catch (e) {
        return { success: false, error: 'Failed to add a text box: ' + e.message };
    }
}

/**
 * Set the slide title
 * @param {Object} params - { slideIndex, title }
 */
function setSlideTitle(params) {
    try {
        var app = Application;
        var pres = app.ActivePresentation;
        if (!pres) {
            return { success: false, error: 'No presentation is open' };
        }

        var slide = pres.Slides.Item(params.slideIndex);
        if (slide.Shapes.HasTitle) {
            slide.Shapes.Title.TextFrame.TextRange.Text = params.title;
        }

        return { success: true, data: {} };
    } catch (e) {
        return { success: false, error: 'Failed to set the slide title: ' + e.message };
    }
}

/**
 * Use one font
 * @param {Object} params - { fontName }
 */
function unifyFont(params) {
    try {
        var app = Application;
        var pres = app.ActivePresentation;
        if (!pres) {
            return { success: false, error: 'No presentation is open' };
        }

        var fontName = params.fontName || 'Microsoft YaHei';
        var count = 0;

        for (var i = 1; i <= pres.Slides.Count; i++) {
            var slide = pres.Slides.Item(i);
            for (var j = 1; j <= slide.Shapes.Count; j++) {
                var shape = slide.Shapes.Item(j);
                try {
                    if (shape.HasTextFrame && shape.TextFrame.HasText) {
                        shape.TextFrame.TextRange.Font.Name = fontName;
                        count++;
                    }
                } catch (e) {}
            }
        }

        return { success: true, data: { fontName: fontName, count: count } };
    } catch (e) {
        return { success: false, error: 'Failed to unify fonts: ' + e.message };
    }
}

/**
 * Beautify slides
 * @param {Object} params - { slideIndex, style: 'business'|'tech'|'creative'|'minimal' }
 */
function beautifySlide(params) {
    try {
        var app = Application;
        var pres = app.ActivePresentation;
        if (!pres) {
            return { success: false, error: 'No presentation is open' };
        }

        var slideIndex = params.slideIndex || app.ActiveWindow.Selection.SlideRange.SlideIndex;
        var slide = pres.Slides.Item(slideIndex);

        var scheme = COLOR_SCHEMES[params.style] || COLOR_SCHEMES.business;
        var count = 0;

        for (var j = 1; j <= slide.Shapes.Count; j++) {
            var shape = slide.Shapes.Item(j);
            try {
                if (shape.HasTextFrame && shape.TextFrame.HasText) {
                    var textRange = shape.TextFrame.TextRange;
                    // Font size >= 24 counts as a title, otherwise body text
                    if (textRange.Font.Size >= 24) {
                        textRange.Font.Color.RGB = scheme.title;
                    } else {
                        textRange.Font.Color.RGB = scheme.body;
                    }
                    count++;
                }
            } catch (e) {}
        }

        return { success: true, data: { style: params.style || 'business', count: count } };
    } catch (e) {
        return { success: false, error: 'Failed to beautify the slide: ' + e.message };
    }
}

/**
 * PPT operation routing
 */
function handlePPT(action, params) {
    switch (action) {
        case 'getActivePresentation':
            return getActivePresentation(params);
        case 'addSlide':
            return addSlide(params);
        case 'addTextBox':
            return addTextBox(params);
        case 'setSlideTitle':
            return setSlideTitle(params);
        case 'unifyFont':
            return unifyFont(params);
        case 'beautifySlide':
            return beautifySlide(params);
        default:
            return { success: false, error: 'Unknown PPT operation: ' + action };
    }
}

// export
module.exports = {
    handlePPT: handlePPT,
    getActivePresentation: getActivePresentation,
    addSlide: addSlide,
    addTextBox: addTextBox,
    setSlideTitle: setSlideTitle,
    unifyFont: unifyFont,
    beautifySlide: beautifySlide
};
