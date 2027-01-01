/**
 * Input: PPT image parameters (insert, delete, style, export slide as image)
 * Output: image results
 * Pos: PPT image tools. If you change this file, update this header and the README in its folder.
 * PPT image tools
 * Inserts, deletes and styles images, and exports slides as images
 *
 * Contains:
 * - wps_ppt_insert_ppt_image: insert an image on a slide
 * - wps_ppt_delete_ppt_image: delete an image from a slide
 * - wps_ppt_set_image_style: Set the image style
 * - wps_ppt_export_slide_as_image: export a slide as an image (PNG/JPG/GIF/BMP)
 */

import { v4 as uuidv4 } from 'uuid';
import {
  ToolDefinition,
  ToolHandler,
  ToolCallResult,
  ToolCategory,
  RegisteredTool,
} from '../../types/tools';
import { wpsClient } from '../../client/wps-client';
import { WpsAppType } from '../../types/wps';

// ==================== 1. Insert an image ====================

export const insertPptImageDefinition: ToolDefinition = {
  name: 'wps_ppt_insert_ppt_image',
  description: ` Insert an image on a slide.

Supports common image formats (PNG, JPG, BMP, GIF and more).
Position and size are optional, with defaults if left out.

Use for:
- "Insert an image on slide 2"
- "Put this picture in the PPT"
- "Insert a logo at the bottom right of the slide: logo"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      filePath: {
        type: 'string',
        description: 'Image file path',
      },
      left: {
        type: 'number',
        description: 'Left offset (points), optional',
      },
      top: {
        type: 'number',
        description: 'Top offset (points), optional',
      },
      width: {
        type: 'number',
        description: 'Width (points), optional. Keeps the original proportions if left out',
      },
      height: {
        type: 'number',
        description: 'Height (points), optional. Keeps the original proportions if left out',
      },
    },
    required: ['slideIndex', 'filePath'],
  },
};

export const insertPptImageHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, filePath, left, top, width, height } = args as {
    slideIndex: number;
    filePath: string;
    left?: number;
    top?: number;
    width?: number;
    height?: number;
  };

  try {
    // Cross-platform parameters: both macOS and Windows read params.path, so send path and imagePath
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      imageIndex?: number;
    }>(
      'insertPptImage',
      { slideIndex, filePath, path: filePath, imagePath: filePath, left, top, width, height },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      let text = ` Image inserted!\nSlide: ${slideIndex}\nFile: ${filePath}`;
      if (left !== undefined && top !== undefined) text += `\n Position: (${left}, ${top})`;
      if (width !== undefined) text += `\n Width: ${width}`;
      if (height !== undefined) text += `\n Height: ${height}`;
      if (response.data?.imageIndex) text += `\n Image index: ${response.data.imageIndex}`;

      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to insert the image: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error inserting the image: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 2. Delete an image ====================

export const deletePptImageDefinition: ToolDefinition = {
  name: 'wps_ppt_delete_ppt_image',
  description: ` Delete an image from a slide.

Use for:
- "Delete image 1 on slide 2"
- "Remove this image"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      imageIndex: {
        type: 'number',
        description: 'Image index (starting from 1)',
      },
    },
    required: ['slideIndex', 'imageIndex'],
  },
};

export const deletePptImageHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, imageIndex } = args as {
    slideIndex: number;
    imageIndex: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'deletePptImage',
      { slideIndex, imageIndex },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Image deleted!\nSlide: ${slideIndex}\nImage: ${imageIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to delete the image: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error deleting the image: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 3. Set the image style ====================

export const setImageStyleDefinition: ToolDefinition = {
  name: 'wps_ppt_set_image_style',
  description: ` Set the style of an image on a slide.

style object properties:
- border: border settings {enabled: boolean, color: string, weight: number}
- shadow: shadow settings {enabled: boolean, color: string, blur: number, offsetX: number, offsetY: number}
- opacity: Transparency (0-100)
- rotation: rotation angle (0-360)
- cropTop/cropBottom/cropLeft/cropRight: crop ratio (0-1)

Use for:
- "Add a border to the image"
- "Set an image shadow"
- "Rotate the image 45 degrees"
- "Crop the image"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      imageIndex: {
        type: 'number',
        description: 'Image index (starting from 1)',
      },
      style: {
        type: 'object',
        description: 'Image style object',
        properties: {
          border: {
            type: 'object',
            description: 'border settings ',
            properties: {
              enabled: { type: 'boolean', description: 'Whether to show a border' },
              color: { type: 'string', description: 'Border colour' },
              weight: { type: 'number', description: 'Border weight (points)' },
            },
          },
          shadow: {
            type: 'object',
            description: 'shadow settings ',
            properties: {
              enabled: { type: 'boolean', description: 'Whether to show a shadow' },
              color: { type: 'string', description: 'Shadow colour' },
              blur: { type: 'number', description: 'Blur radius' },
              offsetX: { type: 'number', description: 'Horizontal offset' },
              offsetY: { type: 'number', description: 'Vertical offset' },
            },
          },
          opacity: { type: 'number', description: 'Transparency (0-100)' },
          rotation: { type: 'number', description: 'rotation angle (0-360)' },
          cropTop: { type: 'number', description: 'Top crop ratio (0-1)' },
          cropBottom: { type: 'number', description: 'Bottom crop ratio (0-1)' },
          cropLeft: { type: 'number', description: 'Left crop ratio (0-1)' },
          cropRight: { type: 'number', description: 'Right crop ratio (0-1)' },
        },
      },
    },
    required: ['slideIndex', 'imageIndex', 'style'],
  },
};

export const setImageStyleHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, imageIndex, style } = args as {
    slideIndex: number;
    imageIndex: number;
    style: Record<string, unknown>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setImageStyle',
      { slideIndex, imageIndex, style },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Image style set!\nSlide: ${slideIndex}\nImage: ${imageIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the image style: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the image style: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 4. Export a slide as an image ====================

export const exportSlideAsImageDefinition: ToolDefinition = {
  name: 'wps_ppt_export_slide_as_image',
  description: ` Export a slide as an image (PNG/JPG/JPEG/GIF/BMP).

Calls the native WPS Slide.Export(FileName, FilterName, ScaleWidth, ScaleHeight) interface,
for a pixel-accurate result without the layout, font and shape distortion of going through PDF.

Supported format (FilterName) values:
- PNG (default, recommended for screenshots and lossless display)
- JPG / JPEG (handled by the JPG filter, smaller files)
- GIF (256 colours, suits simple graphics)
- BMP (uncompressed, largest files)

Use for:
- "Export slide 3 as a PNG for me"
- "Export every slide of the presentation as a 1920x1080 JPG"
- "Save the cover slide as a high-resolution image for the web"

Notes:
- outputPath must be an absolute path
- macOS : export to ~/Downloads or another folder you can write to, to avoid sandbox permission errors
- Uses 1280x720 (16:9 default) if width and height are left out `,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      outputPath: {
        type: 'string',
        description: 'Absolute path of the output image (such as /Users/xxx/Downloads/slide1.png)',
      },
      format: {
        type: 'string',
        enum: ['PNG', 'JPG', 'JPEG', 'GIF', 'BMP'],
        description: 'Image format, default PNG',
      },
      width: {
        type: 'number',
        description: 'Output image width (pixels), default 1280',
      },
      height: {
        type: 'number',
        description: 'Output image height (pixels), default 720',
      },
    },
    required: ['slideIndex', 'outputPath'],
  },
};

export const exportSlideAsImageHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, outputPath, format, width, height } = args as {
    slideIndex: number;
    outputPath: string;
    format?: string;
    width?: number;
    height?: number;
  };

  // Normalise format: JPEG uses the JPG filter in WPS COM
  const rawFormat = (format || 'PNG').toUpperCase();
  const filterName = rawFormat === 'JPEG' ? 'JPG' : rawFormat;
  const finalWidth = width || 1280;
  const finalHeight = height || 720;

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message?: string;
      slideIndex?: number;
      outputPath?: string;
      format?: string;
    }>(
      'exportSlideAsImage',
      {
        slideIndex,
        outputPath,
        // Cross-platform parameters: both path and outputPath are accepted on macOS and Windows
        path: outputPath,
        format: filterName,
        width: finalWidth,
        height: finalHeight,
      },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      const text =
        ` Slide exported as an image!\n` +
        ` Slide: ${slideIndex}\n` +
        ` Format: ${filterName}\n` +
        ` Size: ${finalWidth} x ${finalHeight}\n` +
        ` Output path: ${outputPath}`;

      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to export the slide as an image: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error exporting the slide as an image: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 5. Replace an image in place (layout does not move) ====================

export const replacePptImageDefinition: ToolDefinition = {
  name: 'wps_ppt_replace_ppt_image',
  description: ` Replace an image on a slide in place: keeps the position, size and rotation, deletes the old image and inserts the new one in the same rectangle. Use it to swap template images for your own without moving the layout.

Use for:
- "Replace shape 2 (image) on slide 5 with D:/figs/fig15.png, same position and size"
- "Replace the main cover image but keep the layout"
- "Change the picture on this slide without touching the layout"

Notes:
- Find the shape index of the image with wps_ppt_get_shapes first (shapeIndex)
- The new image is fitted to the position and size of the old one, so the layout is not disturbed `,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      shapeIndex: {
        type: 'number',
        description: 'Shape index of the image to replace (starting from 1, from get_shapes)',
      },
      name: {
        type: 'string',
        description: 'Shape name of the image to replace (use this or shapeIndex)',
      },
      filePath: {
        type: 'string',
        description: 'Full path of the new image file',
      },
    },
    required: ['slideIndex', 'filePath'],
  },
};

export const replacePptImageHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex, name, filePath } = args as {
    slideIndex: number;
    shapeIndex?: number;
    name?: string;
    filePath: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      name: string;
      left: number;
      top: number;
      width: number;
      height: number;
    }>(
      'replacePptImage',
      { slideIndex, shapeIndex, name, filePath, path: filePath, imagePath: filePath },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Image replaced in place (same position and size)!\nSlide: ${slideIndex}\nNew image: ${filePath}\nPosition: (${Math.round(response.data.left)}, ${Math.round(response.data.top)})  Size: ${Math.round(response.data.width)} x ${Math.round(response.data.height)}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to replace the image: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error replacing the image: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all image Tools
 */
export const imageTools: RegisteredTool[] = [
  { definition: insertPptImageDefinition, handler: insertPptImageHandler },
  { definition: deletePptImageDefinition, handler: deletePptImageHandler },
  { definition: setImageStyleDefinition, handler: setImageStyleHandler },
  { definition: exportSlideAsImageDefinition, handler: exportSlideAsImageHandler },
  { definition: replacePptImageDefinition, handler: replacePptImageHandler },
];

export default imageTools;
