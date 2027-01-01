/**
 * Input: PPT animation and transition parameters
 * Output: animation and transition results
 * Pos: PPT animation and transition tools. If you change this file, update this header and the README in its folder.
 * PPT animation tools - animations and slide transitions
 * Adds, deletes, orders and presets animations, and sets slide transitions
 *
 * Contains:
 * - wps_ppt_add_animation: add an animation
 * - wps_ppt_remove_animation: remove an animation
 * - wps_ppt_get_animations: List the animations
 * - wps_ppt_set_animation_order: Set the animation order
 * - wps_ppt_add_animation_preset: add a preset entrance animation
 * - wps_ppt_add_emphasis_animation: Add an emphasis animation
 * - wps_ppt_set_slide_transition: Set the slide transition
 * - wps_ppt_remove_slide_transition: Remove the slide transition
 * - wps_ppt_apply_transition_to_all: Apply a transition to all slides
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

// ==================== 1. add an animation ====================

/**
 * add an animation
 * Add an animation to a shape on a slide
 */
export const addAnimationDefinition: ToolDefinition = {
  name: 'wps_ppt_add_animation',
  description: ` Add an animation to a shape on a slide.

Use for:
- "Add a fade-in animation to shape 2 on slide 1"
- "Add a fly-in effect to the title"
- "Add animations so the elements appear one by one"`,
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
        description: 'Shape index (starting from 1)',
      },
      effect: {
        type: 'string',
        description: 'Animation name, such as "fadeIn", "flyIn" or "wipe"',
      },
      trigger: {
        type: 'string',
        description: 'Trigger',
        enum: ['onClick', 'withPrevious', 'afterPrevious'],
      },
    },
    required: ['slideIndex', 'shapeIndex', 'effect'],
  },
};

export const addAnimationHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex, effect, trigger } = args as {
    slideIndex: number;
    shapeIndex: number;
    effect: string;
    trigger?: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      animationIndex: number;
    }>(
      'addAnimation',
      {
        slideIndex,
        shapeIndex,
        effect,
        trigger: trigger || 'onClick',
      },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const triggerName: Record<string, string> = {
        onClick: 'on click',
        withPrevious: 'with previous',
        afterPrevious: 'after previous',
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Animation added!\nSlide: ${slideIndex}\nShape: ${shapeIndex}\nEffect: ${effect}\nTrigger: ${triggerName[trigger || 'onClick'] || trigger}\nAnimation number: ${response.data.animationIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to add the animation: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error adding the animation: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 2. remove an animation ====================

/**
 * remove an animation
 * Remove an animation from a slide
 */
export const removeAnimationDefinition: ToolDefinition = {
  name: 'wps_ppt_remove_animation',
  description: ` Remove an animation from a slide.

Use for:
- "Delete animation 2 on slide 1"
- "Remove this animation"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      animationIndex: {
        type: 'number',
        description: 'Animation index (starting from 1)',
      },
    },
    required: ['slideIndex', 'animationIndex'],
  },
};

export const removeAnimationHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, animationIndex } = args as {
    slideIndex: number;
    animationIndex: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'removeAnimation',
      { slideIndex, animationIndex },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Animation removed!\nSlide: ${slideIndex}\nRemoved animation: ${animationIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to remove the animation: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error removing the animation: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 3. List the animations ====================

/**
 * List the animations
 * Show all animations on a slide
 */
export const getAnimationsDefinition: ToolDefinition = {
  name: 'wps_ppt_get_animations',
  description: ` List all animations on a slide.

Use for:
- "Which animations are on slide 1?"
- "List all animations on this slide"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
    },
    required: ['slideIndex'],
  },
};

export const getAnimationsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex } = args as { slideIndex: number };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      animations: Array<{
        index: number;
        effect: string;
        trigger: string;
        shapeName: string;
      }>;
    }>(
      'getAnimations',
      { slideIndex },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const animations = response.data.animations;
      if (!animations || animations.length === 0) {
        return {
          id: uuidv4(),
          success: true,
          content: [
            {
              type: 'text',
              text: ` Slide ${slideIndex} has no animations. `,
            },
          ],
        };
      }

      const triggerName: Record<string, string> = {
        onClick: 'on click',
        withPrevious: 'with previous',
        afterPrevious: 'after previous',
      };

      let output = ` Animations on slide ${slideIndex} (${animations.length} in total):\n`;
      animations.forEach((anim) => {
        output += `  ${anim.index}. [${anim.shapeName}] ${anim.effect} - ${triggerName[anim.trigger] || anim.trigger}\n`;
      });

      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: output }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to list the animations: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error listing the animations: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 4. Set the animation order ====================

/**
 * Set the animation order
 * Change the playback order of animations
 */
export const setAnimationOrderDefinition: ToolDefinition = {
  name: 'wps_ppt_set_animation_order',
  description: ` Change the playback order of animations.

Use for:
- "Play animation 3 first"
- "Change the animation order"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      animationIndex: {
        type: 'number',
        description: 'Current animation index (starting from 1)',
      },
      newOrder: {
        type: 'number',
        description: 'New playback position (starting from 1)',
      },
    },
    required: ['slideIndex', 'animationIndex', 'newOrder'],
  },
};

export const setAnimationOrderHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, animationIndex, newOrder } = args as {
    slideIndex: number;
    animationIndex: number;
    newOrder: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setAnimationOrder',
      { slideIndex, animationIndex, newOrder },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Animation order changed!\nSlide: ${slideIndex}\nAnimation ${animationIndex} → new position ${newOrder}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to change the animation order: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error changing the animation order: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 5. add a preset entrance animation ====================

/**
 * add a preset entrance animation
 * Common entrance animation presets, to make adding animations easier
 */
export const addAnimationPresetDefinition: ToolDefinition = {
  name: 'wps_ppt_add_animation_preset',
  description: ` Add a preset entrance animation to a shape.

Supported presets:
- fadeIn: fade in
- flyIn: fly in
- wipe: wipe
- zoom: zoom
- bounce: bounce
- spin: spin

Use for:
- "Add a fade-in effect to the title"
- "Make this shape fly in"
- "Add a bounce entrance animation"`,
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
        description: 'Shape index (starting from 1)',
      },
      preset: {
        type: 'string',
        description: 'Preset animation type',
        enum: ['fadeIn', 'flyIn', 'wipe', 'zoom', 'bounce', 'spin'],
      },
    },
    required: ['slideIndex', 'shapeIndex', 'preset'],
  },
};

export const addAnimationPresetHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex, preset } = args as {
    slideIndex: number;
    shapeIndex: number;
    preset: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      animationIndex: number;
    }>(
      'addAnimationPreset',
      { slideIndex, shapeIndex, preset },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const presetName: Record<string, string> = {
        fadeIn: 'fade in',
        flyIn: 'fly in',
        wipe: 'wipe',
        zoom: 'zoom',
        bounce: 'bounce',
        spin: 'spin',
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Preset animation added!\nSlide: ${slideIndex}\nShape: ${shapeIndex}\nPreset: ${presetName[preset] || preset}\nAnimation number: ${response.data.animationIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to add the preset animation: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error adding the preset animation: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 6. Add an emphasis animation ====================

/**
 * Add an emphasis animation
 * Add an emphasis animation to an existing shape
 */
export const addEmphasisAnimationDefinition: ToolDefinition = {
  name: 'wps_ppt_add_emphasis_animation',
  description: ` Add an emphasis animation to a shape, to highlight it during the presentation.

Supported effects:
- pulse: pulse
- spin: spin
- grow: grow/shrink
- teeter: teeter
- colorPulse: colour pulse

Use for:
- "Make this element flash so it stands out"
- "Add a pulse emphasis effect"
- "Spin the image for emphasis"`,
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
        description: 'Shape index (starting from 1)',
      },
      effect: {
        type: 'string',
        description: 'Emphasis animation',
        enum: ['pulse', 'spin', 'grow', 'teeter', 'colorPulse'],
      },
    },
    required: ['slideIndex', 'shapeIndex', 'effect'],
  },
};

export const addEmphasisAnimationHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex, effect } = args as {
    slideIndex: number;
    shapeIndex: number;
    effect: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      animationIndex: number;
    }>(
      'addEmphasisAnimation',
      { slideIndex, shapeIndex, effect },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const effectName: Record<string, string> = {
        pulse: 'pulse',
        spin: 'spin',
        grow: 'grow/shrink',
        teeter: 'teeter',
        colorPulse: 'colour pulse',
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Emphasis animation added!\nSlide: ${slideIndex}\nShape: ${shapeIndex}\nEffect: ${effectName[effect] || effect}\nAnimation number: ${response.data.animationIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to add the emphasis animation: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error adding the emphasis animation: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 7. Set the slide transition ====================

/**
 * Set the slide transition
 * Set the transition of a slide
 */
export const setSlideTransitionDefinition: ToolDefinition = {
  name: 'wps_ppt_set_slide_transition',
  description: ` Set the transition of a slide.

Common transitions:
- fade: fade
- push: push
- wipe: wipe
- split: split
- reveal: reveal
- cover: cover
- curtains: curtains
- blinds: blinds

Use for:
- "Add a fade transition to slide 1"
- "Set the slide transition to push"
- "Add a transition"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      effect: {
        type: 'string',
        description: 'Transition name',
      },
      duration: {
        type: 'number',
        description: 'Transition duration (seconds), default 1',
      },
      sound: {
        type: 'string',
        description: 'Path of a sound file to play during the transition (optional)',
      },
    },
    required: ['slideIndex', 'effect'],
  },
};

export const setSlideTransitionHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, effect, duration, sound } = args as {
    slideIndex: number;
    effect: string;
    duration?: number;
    sound?: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setSlideTransition',
      {
        slideIndex,
        effect,
        duration: duration || 1,
        sound,
      },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      let output = ` Transition set!\nSlide: ${slideIndex}\nEffect: ${effect}\nDuration: ${duration || 1} s `;
      if (sound) {
        output += `\n Sound: ${sound}`;
      }

      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: output }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the transition: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the transition: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 8. Remove the slide transition ====================

/**
 * Remove the slide transition
 * Clear the transition of a slide
 */
export const removeSlideTransitionDefinition: ToolDefinition = {
  name: 'wps_ppt_remove_slide_transition',
  description: ` Remove the transition of a slide.

Use for:
- "Cancel the transition on slide 1"
- "Remove the slide transition animation"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
    },
    required: ['slideIndex'],
  },
};

export const removeSlideTransitionHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex } = args as { slideIndex: number };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'removeSlideTransition',
      { slideIndex },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Transition removed!\nSlide: ${slideIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to remove the transition: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error removing the transition: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 9. Apply a transition to all slides ====================

/**
 * Apply a transition to all slides
 * Set one transition on all slides
 */
export const applyTransitionToAllDefinition: ToolDefinition = {
  name: 'wps_ppt_apply_transition_to_all',
  description: ` Apply one transition to all slides.

Use for:
- "Add a fade transition to every slide"
- "Use the same transition everywhere"
- "Use the push transition on all slides"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      effect: {
        type: 'string',
        description: 'Transition name, such as "fade", "push" or "wipe"',
      },
      duration: {
        type: 'number',
        description: 'Transition duration (seconds), default 1',
      },
    },
    required: ['effect'],
  },
};

export const applyTransitionToAllHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { effect, duration } = args as {
    effect: string;
    duration?: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      slideCount: number;
    }>(
      'applyTransitionToAll',
      {
        effect,
        duration: duration || 1,
      },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Transition applied to all slides!\nEffect: ${effect}\nDuration: ${duration || 1} s\nSlides: ${response.data.slideCount}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to apply the transition: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error applying the transition: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all animation and transition Tools
 */
export const animationTools: RegisteredTool[] = [
  { definition: addAnimationDefinition, handler: addAnimationHandler },
  { definition: removeAnimationDefinition, handler: removeAnimationHandler },
  { definition: getAnimationsDefinition, handler: getAnimationsHandler },
  { definition: setAnimationOrderDefinition, handler: setAnimationOrderHandler },
  { definition: addAnimationPresetDefinition, handler: addAnimationPresetHandler },
  { definition: addEmphasisAnimationDefinition, handler: addEmphasisAnimationHandler },
  { definition: setSlideTransitionDefinition, handler: setSlideTransitionHandler },
  { definition: removeSlideTransitionDefinition, handler: removeSlideTransitionHandler },
  { definition: applyTransitionToAllDefinition, handler: applyTransitionToAllHandler },
];

export default animationTools;
