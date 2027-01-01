/**
 * Input: proofreading parameters
 * Output: proofreading results and tracked changes
 * Pos: Word proofreading tools. If you change this file, update this header and the README in its folder.
 * Word proofreading tools - proofreading and Track Changes
 * Proofreads documents, controls Track Changes and replaces exact ranges
 *
 * Contains:
 * - wps_word_enable_track_changes: turn Track Changes on or off
 * - wps_word_get_track_changes_status: get the Track Changes status
 * - wps_word_replace_range: replace text by character range (tracked when Track Changes is on)
 * - wps_word_proofread_basic: basic text proofreading (finds typos and grammar problems in Chinese text with regular expressions)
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

export const enableTrackChangesDefinition: ToolDefinition = {
  name: 'wps_word_enable_track_changes',
  description: ` Turn Track Changes on or off in a Word document.
Turn it on before making proofreading changes, so every change can be traced.

Use for:
- "Start proofreading with Track Changes on"
- "Turn off Track Changes"
- "Turn on Track Changes, I am about to edit"`,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      enable: {
        type: 'boolean',
        description: 'true=turn Track Changes on, false=turn it off. Default true',
      },
    },
  },
};

export const enableTrackChangesHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { enable } = args as { enable?: boolean };
  const enabled = typeof enable === 'boolean' ? enable : true;

  try {
    const response = await wpsClient.executeMethod<{
      trackChanges: boolean;
      active: boolean;
    }>(
      'enableTrackChanges',
      { enable: enabled },
      WpsAppType.WRITER
    );

    if (response.success && response.data) {
      const status = response.data.active ? 'on' : 'off';
      const hint = response.data.active ? 'All later changes will be tracked.' : 'Later changes will not be tracked.';
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Track Changes is ${status}! ${hint}`,
          },
        ],
      };
    }
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Failed to set Track Changes: ${response.error}` }],
      error: response.error,
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting Track Changes: ${errMsg}` }],
      error: errMsg,
    };
  }
};

export const getTrackChangesStatusDefinition: ToolDefinition = {
  name: 'wps_word_get_track_changes_status',
  description: ` Get the Track Changes status of the current document.

Use for:
- "Is Track Changes on?"
- "How many tracked changes are in the document?"
- "Check the Track Changes status"`,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {},
  },
};

export const getTrackChangesStatusHandler: ToolHandler = async (
  _args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{
      trackChanges: boolean;
      revisionCount: number;
    }>(
      'getTrackChangesStatus',
      {},
      WpsAppType.WRITER
    );

    if (response.success && response.data) {
      const d = response.data;
      const status = d.trackChanges ? 'on' : 'off';
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Track Changes: ${status}\nTracked changes: ${d.revisionCount}`,
          },
        ],
      };
    }
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Failed to get the Track Changes status: ${response.error}` }],
      error: response.error,
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error getting the Track Changes status: ${errMsg}` }],
      error: errMsg,
    };
  }
};

export const replaceRangeDefinition: ToolDefinition = {
  name: 'wps_word_replace_range',
  description: ` Replace text in a Word document by exact character range.
With Track Changes on, this is recorded as a tracked change.

Use for:
- Fix a typo at a known position while proofreading
- Replace exact text in a paragraph
- Replace content when the start and end positions are known

Note: call wps_word_enable_track_changes first to turn on Track Changes. `,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      start_pos: {
        type: 'number',
        description: 'Start character position (starting from 0)',
      },
      end_pos: {
        type: 'number',
        description: 'End character position',
      },
      text: {
        type: 'string',
        description: 'Replacement text',
      },
    },
    required: ['start_pos', 'end_pos', 'text'],
  },
};

export const replaceRangeHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { start_pos, end_pos, text } = args as {
    start_pos: number;
    end_pos: number;
    text: string;
  };

  if (start_pos === undefined || end_pos === undefined) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The start and end positions are required!' }],
      error: 'Missing position arguments',
    };
  }

  if (typeof start_pos !== 'number' || typeof end_pos !== 'number' || !Number.isInteger(start_pos) || !Number.isInteger(end_pos)) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The start and end positions must be integers!' }],
      error: 'Wrong type for position arguments',
    };
  }

  if (start_pos < 0 || end_pos < 0) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The positions cannot be negative!' }],
      error: 'Negative position arguments',
    };
  }

  if (start_pos >= end_pos) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The start position must be before the end position!' }],
      error: 'Invalid position range',
    };
  }

  if (text == null) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The replacement text cannot be null!' }],
      error: 'Replacement text is null',
    };
  }

  try {
    const response = await wpsClient.executeMethod<{
      startPos: number;
      endPos: number;
      originalText: string;
      newText: string;
    }>(
      'replaceRange',
      { startPos: start_pos, endPos: end_pos, text },
      WpsAppType.WRITER
    );

    if (response.success && response.data) {
      const d = response.data;
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Replaced!\nOriginal: "${d.originalText}"\nNew: "${d.newText}"\nPosition: ${d.startPos}-${d.endPos}`,
          },
        ],
      };
    }
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Replace failed: ${response.error}` }],
      error: response.error,
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Replace error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

export const proofreadBasicDefinition: ToolDefinition = {
  name: 'wps_word_proofread_basic',
  description: ` Run a basic proofread of CHINESE text and detect common problems. It does not check English or Malay.
Uses regular expressions locally and needs no API call.

Checks for:
- Commonly confused Chinese characters
- Repeated characters
- Repeated punctuation
- Mixed Chinese and English punctuation
- Common wrong word combinations
- Unusual spaces around numbers
- Common internet slang and misspellings

Returns the position, original text, suggestion and type of each problem.

Use for:
- A basic check before proofreading
- Processing paragraphs in bulk
- Finding common errors in a document quickly
Note: at most 50000 characters per call. Split longer text, about 20 paragraphs per batch. `,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      text: {
        type: 'string',
        description: 'Text to proofread',
      },
      start_offset: {
        type: 'number',
        description: 'Offset of this text in the document, used to work out exact positions',
      },
    },
    required: ['text'],
  },
};

interface ProofreadIssue {
  offset: number;
  length: number;
  original: string;
  suggestion: string;
  type: string;
  context: string;
}

function runBasicProofreading(text: string, baseOffset: number = 0): ProofreadIssue[] {
  const issues: ProofreadIssue[] = [];

  type Rule = {
    pattern: RegExp;
    type: string;
    getSuggestion: (match: string) => string;
  };

  const rules: Rule[] = [
    {
      pattern: /(狠|很|真|非|极|异|格|大|更|最|顶|十|万)的(好|坏|快|慢|多|少|高|低|长|短|大|小|厚|薄|深|浅|早|晚|对|像|开心|难过|高兴|努力)/g,
      type: 'confused 的/得',
      getSuggestion: (m) => m.replace('的', '得'),
    },
    {
      pattern: /(?:(?:动词|形容|努力|飞快|慢慢|静静|默默|悄悄|使劲|不断|不停|一口|一致|大力|全力|肆意)的|不停的)/g,
      type: 'confused 的/地',
      getSuggestion: (m) => m.replace('的', '地'),
    },
    {
      pattern: /(做|搞|弄|写|说|画|跑|跳|走|看|听|吃|喝)的(太|很|非常|比较|极为|十分|挺|有点|有些)/g,
      type: 'confused 的/得',
      getSuggestion: (m) => m.replace(/(做|搞|弄|写|说|画|跑|跳|走|看|听|吃|喝)的/, '$1得'),
    },
    {
      pattern: /(笑|哭|叫|闹|做)的(合不拢嘴|不停|不亦乐乎|很|出神)/g,
      type: 'confused 的/得',
      getSuggestion: (m) => m.replace(/(笑|哭|叫|闹|做)的/, '$1得'),
    },
    {
      pattern: /在(次|来)/g,
      type: 'confused 在/再',
      getSuggestion: (m) => '再' + m.substring(1),
    },
    {
      pattern: /([\u4e00-\u9fff])\1{1,}/g,
      type: 'repeated character',
      getSuggestion: (m) => m[1],
    },
    {
      pattern: /([，。；：、！？]){2,}/g,
      type: 'repeated punctuation',
      getSuggestion: (m) => m[1],
    },
    {
      pattern: /(\.\.\.+|……+)\.*/g,
      type: 'repeated punctuation',
      getSuggestion: () => '……',
    },
    {
      pattern: /(---|—————)/g,
      type: 'repeated punctuation',
      getSuggestion: () => '——',
    },
    {
      pattern: /[a-zA-Z]+[，]/g,
      type: 'mixed Chinese and English',
      getSuggestion: (m) => m.replace('，', ','),
    },
    {
      pattern: /[，][a-zA-Z]+/g,
      type: 'mixed Chinese and English',
      getSuggestion: (m) => m.replace('，', ','),
    },
    {
      pattern: /[。][a-zA-Z]/g,
      type: 'mixed Chinese and English',
      getSuggestion: (m) => m.replace('。', '.'),
    },
    {
      pattern: /(\d) ([,.;:!?])/g,
      type: 'space around number',
      getSuggestion: (m) => m.replace(' ', ''),
    },
    {
      pattern: /([,.;:!?]) (\d)/g,
      type: 'space around number',
      getSuggestion: (m) => m.replace(' ', ''),
    },
    {
      pattern: /的原因是因为/g,
      type: 'redundant wording',
      getSuggestion: () => '是因为',
    },
    {
      pattern: /的原因是由于/g,
      type: 'redundant wording',
      getSuggestion: () => '是由于',
    },
    {
      pattern: /大约(左右|上下)/g,
      type: 'redundant wording',
      getSuggestion: () => '大约',
    },
    {
      pattern: /目的是为了/g,
      type: 'redundant wording',
      getSuggestion: () => '是为了',
    },
    {
      pattern: /可以(说|看成|认为)是/g,
      type: 'redundant wording',
      getSuggestion: (m) => '可' + m.substring(2),
    },
    {
      pattern: /被(广大|众多)所/g,
      type: 'redundant wording',
      getSuggestion: () => '被',
    },
    {
      pattern: /好的吧/g,
      type: 'colloquial',
      getSuggestion: () => '好的',
    },
    {
      pattern: /这样子/g,
      type: 'colloquial',
      getSuggestion: () => '这样',
    },
    {
      pattern: /那样子/g,
      type: 'colloquial',
      getSuggestion: () => '那样',
    },
    {
      pattern: /去搞/g,
      type: 'colloquial',
      getSuggestion: () => '处理',
    },
    {
      pattern: /在搞/g,
      type: 'colloquial',
      getSuggestion: () => '在处理',
    },
    {
      pattern: /搞(定|完|好|妥)/g,
      type: 'colloquial',
      getSuggestion: () => '完成',
    },
    {
      pattern: /弄(好|完|妥|出来)/g,
      type: 'colloquial',
      getSuggestion: () => '完成',
    },
    {
      pattern: /去弄/g,
      type: 'colloquial',
      getSuggestion: () => '处理',
    },
    {
      pattern: /(干|有|说|做)啥/g,
      type: 'colloquial',
      getSuggestion: (m) => m[0].replace('啥', '什么'),
    },
    {
      pattern: /啥(都|也|的|呀)/g,
      type: 'colloquial',
      getSuggestion: (m) => '什' + '么' + m[1],
    },
    {
      pattern: /挺(好|大|多|快|高|长|难|重|重要|不错|合适|特别|关键)/g,
      type: 'colloquial',
      getSuggestion: (m) => '很' + m.substring(1),
    },
    {
      pattern: /(这|那)反正/g,
      type: 'colloquial',
      getSuggestion: (m) => m[0].includes('这') ? '这无论如何' : '那无论如何',
    },
    {
      pattern: /反正(说|就是|都|也)/g,
      type: 'colloquial',
      getSuggestion: (m) => '无论' + (m[1] === '说' ? '如何' : m[1]),
    },
    {
      pattern: /([。，])然后/g,
      type: 'colloquial',
      getSuggestion: (m) => m[1] === '。' ? '。随后' : '，接着',
    },
    {
      pattern: /就是(说|讲)/g,
      type: 'colloquial',
      getSuggestion: () => '即',
    },
    {
      pattern: /什么的/g,
      type: 'colloquial',
      getSuggestion: () => '等',
    },
    {
      pattern: /特别(好|大|多|快|高|长|重要|明显|突出|优秀)/g,
      type: 'colloquial',
      getSuggestion: (m) => '十分' + m.substring(2),
    },
    {
      pattern: /即(然|而)/g,
      type: 'confused 即/既',
      getSuggestion: (m) => '既' + m.substring(1),
    },
    {
      pattern: /变的/g,
      type: 'confused 的/地/得',
      getSuggestion: () => '变得',
    },
    {
      pattern: /做的/g,
      type: 'confused 的/地/得',
      getSuggestion: () => '做得',
    },
    {
      pattern: /签定(合同|协议|合约|约定)/g,
      type: 'legal term',
      getSuggestion: (m) => '签订' + m.substring(2),
    },
    {
      pattern: /(知识|所有|著作|专利|商标|许可)(权)力/g,
      type: 'legal term',
      getSuggestion: (m) => m.replace(/权力$/, '权利'),
    },
    {
      pattern: /权力(维护|保护|保障|归属)/g,
      type: 'legal term',
      getSuggestion: (m) => '权利' + m.substring(2),
    },
    {
      pattern: /隐蔽性工程/g,
      type: 'engineering term',
      getSuggestion: () => '隐蔽工程',
    },
    {
      pattern: /算数(错误|问题|计算|统计)/g,
      type: 'common misspelling',
      getSuggestion: (m) => '算术' + m.substring(2),
    },
    {
      pattern: /([2-9])大(方面|部分|模块|功能|内容|阶段|类型|类别|层次|层面)/g,
      type: 'measure word',
      getSuggestion: (m) => m[0].replace(/(\d)大/, '$1个'),
    },
    {
      pattern: /其它(人|事|物|方面|单位|情况|问题|费用|知识产权|的|，|。|；|：)/g,
      type: 'consistent wording',
      getSuggestion: (m) => 'Other' + m[1],
    },
    {
      pattern: /\. \./g,
      type: 'extra punctuation',
      getSuggestion: () => '.',
    },
    {
      pattern: /([\u4e00-\u9fff])(\.\.|。\.)/g,
      type: 'extra punctuation',
      getSuggestion: (m) => m[1] + '.',
    },
    {
      pattern: /([\u4e00-\u9fff])\。\.([\u4e00-\u9fff])/g,
      type: 'extra punctuation',
      getSuggestion: (m) => m[1] + '。' + m[2],
    },
    {
      pattern: /([\u4e00-\u9fff]):([\u4e00-\u9fff])/g,
      type: 'Chinese punctuation',
      getSuggestion: (m) => m[0].replace(':', '：'),
    },
    {
      pattern: /([\u4e00-\u9fff]),([\u4e00-\u9fff])/g,
      type: 'Chinese punctuation',
      getSuggestion: (m) => m[0].replace(',', '，'),
    },
    {
      pattern: /(包括|以下|如下|例如|比如|主要有)(的|以下)?；(?!\s)/g,
      type: 'Chinese punctuation',
      getSuggestion: (m) => m.replace('；', '：'),
    },
    {
      pattern: /偏离程度的很/g,
      type: 'extra character',
      getSuggestion: () => '偏离程度很',
    },
    {
      pattern: /的的程度/g,
      type: 'extra character',
      getSuggestion: () => '的程度',
    },
    {
      pattern: /进行了一次/g,
      type: 'colloquial',
      getSuggestion: (m) => m.replace('进行了一次', '进行了'),
    },
    {
      pattern: /涉及到/g,
      type: 'extra character',
      getSuggestion: () => '涉及',
    },
    {
      pattern: /付诸于/g,
      type: 'extra character',
      getSuggestion: () => '付诸',
    },
    {
      pattern: /诉诸于/g,
      type: 'extra character',
      getSuggestion: () => '诉诸',
    },
    {
      pattern: /归结为(说|讲)是/g,
      type: 'extra character',
      getSuggestion: () => '归结为',
    },
    {
      pattern: /也就是说/g,
      type: 'extra character',
      getSuggestion: () => '即',
    },
    {
      pattern: /进行(研究|分析|讨论|审查|调查|检查|测试|验证|处理|整改|排查|评估)/g,
      type: 'colloquial',
      getSuggestion: (m) => m.substring(2),
    },
    {
      pattern: /并非是/g,
      type: 'extra character',
      getSuggestion: () => '并非',
    },
    {
      pattern: /必须要/g,
      type: 'extra character',
      getSuggestion: () => '必须',
    },
    {
      pattern: /全部都/g,
      type: 'extra character',
      getSuggestion: () => '全部',
    },
    {
      pattern: /进一步地/g,
      type: 'extra character',
      getSuggestion: () => '进一步',
    },
    {
      pattern: /现如今/g,
      type: 'extra character',
      getSuggestion: () => '如今',
    },
    {
      pattern: /最为(重要|关键|核心|突出|显著)/g,
      type: 'extra character',
      getSuggestion: (m) => '最' + m[1],
    },
    {
      pattern: /以下([一二三四五六七八九十两])(控制|方面|类型|方式|阶段|部分|模块|方法|条件|要求|类别|层次|层面)/g,
      type: 'missing character',
      getSuggestion: (m) => m.replace(/([一二三四五六七八九十两])/, '$1种'),
    },
    {
      pattern: /安全评测/g,
      type: 'common misspelling',
      getSuggestion: () => '安全测评',
    },
    {
      pattern: /软件评测/g,
      type: 'common misspelling',
      getSuggestion: () => '软件测评',
    },
  ];

  for (const rule of rules) {
    let match: RegExpExecArray | null;
    const regex = new RegExp(rule.pattern.source, 'g');
    while ((match = regex.exec(text)) !== null) {
      const orig = match[0];
      const suggestion = rule.getSuggestion(orig);
      if (orig !== suggestion) {
        const start = match.index;
        const beforeCtx = text.substring(Math.max(0, start - 10), start);
        const afterCtx = text.substring(start + orig.length, start + orig.length + 10);
        issues.push({
          offset: baseOffset + start,
          length: orig.length,
          original: orig,
          suggestion,
          type: rule.type,
          context: `...${beforeCtx}[${orig}]${afterCtx}...`,
        });
      }
    }
  }

  return issues;
}

export const proofreadBasicHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { text, start_offset } = args as {
    text: string;
    start_offset?: number;
  };

  if (!text || text.trim() === '') {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The text cannot be empty!' }],
      error: 'Text is empty',
    };
  }

  if (text.length > 50000) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The text is too long (over 50000 characters). Process it in batches of at most 50000 characters.' }],
      error: 'Text too long',
    };
  }

  try {
    const baseOffset = typeof start_offset === 'number' ? start_offset : 0;
    const issues = runBasicProofreading(text, baseOffset);

    if (issues.length === 0) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: 'Basic proofread done, no obvious problems found.',
          },
        ],
      };
    }

    const lines = issues.map(
      (issue, i) =>
        `${i + 1}. [${issue.type}] Position ${issue.offset}\n` +
        `   Original: "${issue.original}"\n` +
        `   Suggestion: "${issue.suggestion}"\n` +
        `   Context: ${issue.context}`
    );

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Basic proofread done, ${issues.length} problems found:\n\n${lines.join('\n\n')}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Basic proofread error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

export const proofreadTools: RegisteredTool[] = [
  { definition: enableTrackChangesDefinition, handler: enableTrackChangesHandler },
  { definition: getTrackChangesStatusDefinition, handler: getTrackChangesStatusHandler },
  { definition: replaceRangeDefinition, handler: replaceRangeHandler },
  { definition: proofreadBasicDefinition, handler: proofreadBasicHandler },
];

export default proofreadTools;
