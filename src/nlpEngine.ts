interface PatternDef {
  pattern: RegExp;
  groups: string[];
  rowSum?: boolean;
  columnSum?: boolean;
  rowAvg?: boolean;
  columnAvg?: boolean;
  ascending?: boolean;
  type?: string;
}

export class NLPEngine {
  private numberWords: Record<string, number> = {
    zero: 0, one: 1, two: 2, three: 3, four: 4,
    five: 5, six: 6, seven: 7, eight: 8, nine: 9,
    ten: 10, eleven: 11, twelve: 12, thirteen: 13,
    fourteen: 14, fifteen: 15, sixteen: 16, seventeen: 17,
    eighteen: 18, nineteen: 19, twenty: 20, first: 1,
    second: 2, third: 3, fourth: 4, fifth: 5,
  };

  private colorMap: Record<string, string> = {
    red: 'FF0000', green: '00FF00', blue: '0000FF',
    yellow: 'FFFF00', orange: 'FFA500', purple: '800080',
    pink: 'FFC0CB', black: '000000', white: 'FFFFFF',
    gray: '808080', grey: '808080', cyan: '00FFFF',
    magenta: 'FF00FF', 'light blue': 'ADD8E6', 'dark blue': '00008B',
    'light green': '90EE90', 'dark green': '006400',
  };

  private commandPatterns: Record<string, PatternDef[]> = {
    write_cell: [
      { pattern: /(?:write|put|enter|type|add|set)\s+["']?(.+?)["']?\s+(?:in|to|at)\s+(?:cell\s+)?([A-Za-z]+\d+)/i, groups: ['value', 'cell'] },
      { pattern: /(?:cell\s+)?([A-Za-z]+\d+)\s+(?:should be|equals?|is)\s+["']?(.+?)["']?$/i, groups: ['cell', 'value'] },
      { pattern: /(?:set|make)\s+(?:cell\s+)?([A-Za-z]+\d+)\s+(?:to|as|equal to)\s+["']?(.+?)["']?$/i, groups: ['cell', 'value'] },
    ],
    read_cell: [
      { pattern: /(?:read|get|show|what(?:'s| is))\s+(?:in\s+)?(?:cell\s+)?([A-Za-z]+\d+)/i, groups: ['cell'] },
      { pattern: /(?:what(?:'s| is))\s+(?:the\s+)?(?:value\s+)?(?:in|of|at)\s+(?:cell\s+)?([A-Za-z]+\d+)/i, groups: ['cell'] },
    ],
    clear_cell: [
      { pattern: /(?:clear|delete|remove|erase)\s+(?:cell\s+)?([A-Za-z]+\d+)/i, groups: ['cell'] },
      { pattern: /(?:clear|delete|remove|erase)\s+(?:cells?\s+)?(?:from\s+)?([A-Za-z]+\d+)\s+(?:to|through)\s+([A-Za-z]+\d+)/i, groups: ['start_cell', 'end_cell'] },
    ],
    format_bold: [
      { pattern: /(?:make|format|set)\s+(?:cell\s+)?([A-Za-z]+\d+)\s+(?:as\s+)?bold/i, groups: ['cell'] },
      { pattern: /bold\s+(?:cell\s+)?([A-Za-z]+\d+)/i, groups: ['cell'] },
      { pattern: /(?:make|format|set)\s+(?:range\s+)?([A-Za-z]+\d+)\s*(?:to|:|-)\s*([A-Za-z]+\d+)\s+(?:as\s+)?bold/i, groups: ['start_cell', 'end_cell'] },
    ],
    format_italic: [
      { pattern: /(?:make|format|set)\s+(?:cell\s+)?([A-Za-z]+\d+)\s+(?:as\s+)?italic/i, groups: ['cell'] },
      { pattern: /italic\s+(?:cell\s+)?([A-Za-z]+\d+)/i, groups: ['cell'] },
    ],
    format_color: [
      { pattern: /(?:make|set|change)\s+(?:cell\s+)?([A-Za-z]+\d+)\s+(?:background\s+)?(?:color\s+)?(?:to\s+)?(\w+(?:\s+\w+)?)\s*(?:color)?/i, groups: ['cell', 'color'] },
      { pattern: /(?:color|highlight)\s+(?:cell\s+)?([A-Za-z]+\d+)\s+(?:with\s+)?(\w+(?:\s+\w+)?)/i, groups: ['cell', 'color'] },
      { pattern: /(?:highlight|color)\s+(?:the\s+)?(?:top\s+)?row\s+(?:with\s+)?(\w+(?:\s+\w+)?)/i, groups: ['color'] },
    ],
    format_column: [
      { pattern: /(?:color|colour|highlight)\s+column\s+([A-Za-z]+)\s+(?:with\s+)?(\w+)/i, groups: ['column', 'color'] },
      { pattern: /(?:make|set|change)\s+column\s+([A-Za-z]+)\s+(?:color\s+)?(?:to\s+)?(\w+)/i, groups: ['column', 'color'] },
      { pattern: /column\s+([A-Za-z]+)\s+(?:color|colour)\s+(\w+)/i, groups: ['column', 'color'] },
      { pattern: /(?:do\s+)?column\s+([A-Za-z]+)\s+(\w+)\s+(?:color|colour)/i, groups: ['column', 'color'] },
      { pattern: /(\w+)\s+(?:color|colour)\s+(?:for\s+)?column\s+([A-Za-z]+)/i, groups: ['color', 'column'] },
    ],
    format_currency: [
      { pattern: /(?:format|make|set)\s+(?:cell\s+)?([A-Za-z]+\d+)\s+(?:as\s+)?currency/i, groups: ['cell'] },
      { pattern: /(?:format|make|set)\s+(?:range\s+)?([A-Za-z]+\d+)\s*(?:to|:|-)\s*([A-Za-z]+\d+)\s+(?:as\s+)?currency/i, groups: ['start_cell', 'end_cell'] },
    ],
    insert_row: [
      { pattern: /(?:insert|add)\s+(?:a\s+)?(?:new\s+)?row(?:\s+at)?\s*(?:row\s+)?(\d+|first|second|third|fourth|fifth|\w+)/i, groups: ['row'] },
      { pattern: /(?:insert|add)\s+(\d+|one|two|three|four|five|\w+)\s+rows?\s+(?:at\s+)?(?:row\s+)?(\d+)?/i, groups: ['count', 'row'] },
    ],
    delete_row: [
      { pattern: /(?:delete|remove)\s+row\s*(\d+)/i, groups: ['row'] },
      { pattern: /(?:delete|remove)\s+(?:the\s+)?(\d+|first|second|third|fourth|fifth|\w+)\s+row/i, groups: ['row'] },
    ],
    insert_column: [
      { pattern: /(?:insert|add)\s+(?:a\s+)?(?:new\s+)?column(?:\s+at)?\s*(?:column\s+)?([A-Za-z])/i, groups: ['column'] },
      { pattern: /(?:insert|add)\s+(\d+|one|two|three|\w+)\s+columns?\s+(?:at\s+)?(?:column\s+)?([A-Za-z])?/i, groups: ['count', 'column'] },
    ],
    delete_column: [
      { pattern: /(?:delete|remove)\s+column\s*([A-Za-z])/i, groups: ['column'] },
    ],
    sum: [
      { pattern: /(?:do\s+)?(?:the\s+)?sum\s+(?:of\s+)?row\s+(\d+)/i, groups: ['row'], rowSum: true },
      { pattern: /(?:sum|total|add)\s+(?:up\s+)?row\s+(\d+)/i, groups: ['row'], rowSum: true },
      { pattern: /(?:calculate|compute)\s+(?:the\s+)?sum\s+(?:of\s+)?row\s+(\d+)/i, groups: ['row'], rowSum: true },
      { pattern: /row\s+(\d+)\s+(?:sum|total)/i, groups: ['row'], rowSum: true },
      { pattern: /(?:do\s+)?(?:the\s+)?sum\s+(?:of\s+)?column\s+([A-Za-z]+)/i, groups: ['column'], columnSum: true },
      { pattern: /(?:sum|total|add)\s+(?:up\s+)?column\s+([A-Za-z]+)/i, groups: ['column'], columnSum: true },
      { pattern: /(?:calculate|compute)\s+(?:the\s+)?sum\s+(?:of\s+)?column\s+([A-Za-z]+)/i, groups: ['column'], columnSum: true },
      { pattern: /column\s+([A-Za-z]+)\s+(?:sum|total)/i, groups: ['column'], columnSum: true },
      { pattern: /(?:sum|add up|total)\s+(?:cells?\s+)?(?:from\s+)?([A-Za-z]+\d+)\s+(?:to|through)\s+([A-Za-z]+\d+)(?:\s+(?:in|at|to)\s+(?:cell\s+)?([A-Za-z]+\d+))?/i, groups: ['start', 'end', 'result'] },
      { pattern: /(?:calculate|compute)\s+(?:the\s+)?sum\s+(?:of\s+)?([A-Za-z]+\d+)\s*(?:to|:|-)\s*([A-Za-z]+\d+)/i, groups: ['start', 'end'] },
    ],
    average: [
      { pattern: /(?:do\s+)?(?:the\s+)?average\s+(?:of\s+)?row\s+(\d+)/i, groups: ['row'], rowAvg: true },
      { pattern: /(?:calculate|compute)\s+(?:the\s+)?average\s+(?:of\s+)?row\s+(\d+)/i, groups: ['row'], rowAvg: true },
      { pattern: /(?:average|mean)\s+(?:of\s+)?row\s+(\d+)/i, groups: ['row'], rowAvg: true },
      { pattern: /(?:do\s+)?(?:the\s+)?average\s+(?:of\s+)?column\s+([A-Za-z]+)/i, groups: ['column'], columnAvg: true },
      { pattern: /(?:calculate|compute)\s+(?:the\s+)?average\s+(?:of\s+)?column\s+([A-Za-z]+)/i, groups: ['column'], columnAvg: true },
      { pattern: /(?:average|mean)\s+(?:of\s+)?column\s+([A-Za-z]+)/i, groups: ['column'], columnAvg: true },
      { pattern: /(?:average|mean)\s+(?:of\s+)?(?:cells?\s+)?(?:from\s+)?([A-Za-z]+\d+)\s+(?:to|through)\s+([A-Za-z]+\d+)(?:\s+(?:in|at|to)\s+(?:cell\s+)?([A-Za-z]+\d+))?/i, groups: ['start', 'end', 'result'] },
      { pattern: /(?:calculate|compute)\s+(?:the\s+)?average\s+(?:of\s+)?([A-Za-z]+\d+)\s*(?:to|:|-)\s*([A-Za-z]+\d+)/i, groups: ['start', 'end'] },
    ],
    max: [
      { pattern: /(?:max|maximum|highest)\s+(?:of\s+)?(?:cells?\s+)?(?:from\s+)?([A-Za-z]+\d+)\s+(?:to|through)\s+([A-Za-z]+\d+)/i, groups: ['start', 'end'] },
      { pattern: /(?:find|get)\s+(?:the\s+)?(?:max|maximum|highest)\s+(?:value\s+)?(?:in|of)\s+([A-Za-z]+\d+)\s*(?:to|:|-)\s*([A-Za-z]+\d+)/i, groups: ['start', 'end'] },
    ],
    min: [
      { pattern: /(?:min|minimum|lowest)\s+(?:of\s+)?(?:cells?\s+)?(?:from\s+)?([A-Za-z]+\d+)\s+(?:to|through)\s+([A-Za-z]+\d+)/i, groups: ['start', 'end'] },
      { pattern: /(?:find|get)\s+(?:the\s+)?(?:min|minimum|lowest)\s+(?:value\s+)?(?:in|of)\s+([A-Za-z]+\d+)\s*(?:to|:|-)\s*([A-Za-z]+\d+)/i, groups: ['start', 'end'] },
    ],
    formula: [
      { pattern: /(?:insert|add|put)\s+formula\s+["']?(.+?)["']?\s+(?:in|to|at)\s+(?:cell\s+)?([A-Za-z]+\d+)/i, groups: ['formula', 'cell'] },
      { pattern: /(?:cell\s+)?([A-Za-z]+\d+)\s+(?:formula|equals?)\s+["']?(.+?)["']?$/i, groups: ['cell', 'formula'] },
    ],
    chart_bar: [
      { pattern: /(?:create|make|add|insert)\s+(?:a\s+)?bar\s+chart(?:\s+(?:for|from|using))?\s*(?:data\s+)?(?:in\s+)?(?:range\s+)?([A-Za-z]+\d+)\s*(?:to|:|-)\s*([A-Za-z]+\d+)?/i, groups: ['start', 'end'] },
      { pattern: /(?:create|make|add|insert)\s+(?:a\s+)?bar\s+chart\s+(?:for|from|of)\s+(?:the\s+)?(\w+)\s+data/i, groups: ['data_type'] },
    ],
    chart_pie: [
      { pattern: /(?:create|make|add|insert)\s+(?:a\s+)?pie\s+chart(?:\s+(?:for|from|using))?\s*(?:data\s+)?(?:in\s+)?(?:range\s+)?([A-Za-z]+\d+)\s*(?:to|:|-)\s*([A-Za-z]+\d+)?/i, groups: ['start', 'end'] },
      { pattern: /(?:create|make|add|insert)\s+(?:a\s+)?pie\s+chart\s+(?:for|from|of)\s+(?:the\s+)?(\w+)\s+data/i, groups: ['data_type'] },
    ],
    chart_line: [
      { pattern: /(?:create|make|add|insert)\s+(?:a\s+)?line\s+chart(?:\s+(?:for|from|using))?\s*(?:data\s+)?(?:in\s+)?(?:range\s+)?([A-Za-z]+\d+)\s*(?:to|:|-)\s*([A-Za-z]+\d+)?/i, groups: ['start', 'end'] },
    ],
    sort: [
      { pattern: /sort\s+(?:by\s+)?column\s+([A-Za-z])\s+(?:in\s+)?(?:ascending|asc)/i, groups: ['column'], ascending: true },
      { pattern: /sort\s+(?:by\s+)?column\s+([A-Za-z])\s+(?:in\s+)?(?:descending|desc)/i, groups: ['column'], ascending: false },
      { pattern: /sort\s+(?:data\s+)?(?:by\s+)?column\s+([A-Za-z])/i, groups: ['column'], ascending: true },
      { pattern: /sort\s+(?:the\s+)?data\s+(?:in\s+)?(?:ascending|asc)/i, groups: [], ascending: true },
      { pattern: /sort\s+(?:the\s+)?data\s+(?:in\s+)?(?:descending|desc)/i, groups: [], ascending: false },
    ],
    filter: [
      { pattern: /filter\s+(?:by\s+)?column\s+([A-Za-z])\s+(?:where|for|with)\s+["']?(.+?)["']?$/i, groups: ['column', 'value'] },
      { pattern: /filter\s+(?:data\s+)?(?:where\s+)?([A-Za-z])\s*(?:=|equals?|is)\s*["']?(.+?)["']?$/i, groups: ['column', 'value'] },
      { pattern: /(?:show|display)\s+(?:only\s+)?(?:rows?\s+)?(?:where\s+)?column\s+([A-Za-z])\s+(?:=|equals?|is)\s+["']?(.+?)["']?$/i, groups: ['column', 'value'] },
    ],
    create_sheet: [
      { pattern: /(?:create|add|make)\s+(?:a\s+)?(?:new\s+)?sheet\s+(?:named?|called?)\s+["']?(.+?)["']?$/i, groups: ['name'] },
      { pattern: /(?:new|add)\s+sheet\s+["']?(.+?)["']?$/i, groups: ['name'] },
    ],
    delete_sheet: [
      { pattern: /(?:delete|remove)\s+sheet\s+["']?(.+?)["']?$/i, groups: ['name'] },
    ],
    rename_sheet: [
      { pattern: /rename\s+sheet\s+["']?(.+?)["']?\s+(?:to|as)\s+["']?(.+?)["']?$/i, groups: ['old_name', 'new_name'] },
    ],
    switch_sheet: [
      { pattern: /(?:switch|go)\s+to\s+sheet\s+["']?(.+?)["']?$/i, groups: ['name'] },
      { pattern: /(?:open|select)\s+sheet\s+["']?(.+?)["']?$/i, groups: ['name'] },
    ],
    merge_cells: [
      { pattern: /merge\s+(?:cells?\s+)?([A-Za-z]+\d+)\s*(?:to|:|-|through)\s*([A-Za-z]+\d+)/i, groups: ['start', 'end'] },
    ],
    border: [
      { pattern: /(?:add|put)\s+(?:a\s+)?border\s+(?:to\s+)?(?:cell\s+)?([A-Za-z]+\d+)/i, groups: ['cell'] },
      { pattern: /(?:add|put)\s+(?:a\s+)?border\s+(?:to\s+)?(?:range\s+)?([A-Za-z]+\d+)\s*(?:to|:|-)\s*([A-Za-z]+\d+)/i, groups: ['start', 'end'] },
    ],
    sample_data: [
      { pattern: /(?:create|add|generate|insert)\s+(?:some\s+)?sample\s+(?:sales\s+)?data/i, groups: [], type: 'sales' },
      { pattern: /(?:create|add|generate)\s+(?:sample\s+)?(?:sales|revenue)\s+data/i, groups: [], type: 'sales' },
      { pattern: /(?:create|add|generate)\s+(?:sample\s+)?employee\s+data/i, groups: [], type: 'employees' },
      { pattern: /(?:create|add|generate)\s+(?:sample\s+)?inventory\s+data/i, groups: [], type: 'inventory' },
    ],
    context_chart: [
      { pattern: /(?:create|make|show|display)\s+(?:a\s+)?pie\s+chart\s+(?:for|of|showing)\s+(\w+)\s+(?:by|per|for each)\s+(\w+)/i, groups: ['data_field', 'category_field'] },
      { pattern: /(?:create|make|show)\s+(?:a\s+)?bar\s+chart\s+(?:for|of|showing)\s+(\w+)\s+(?:by|per|for each)\s+(\w+)/i, groups: ['data_field', 'category_field'] },
      { pattern: /(?:visualize|chart|graph)\s+(\w+)\s+(?:by|per|grouped by)\s+(\w+)/i, groups: ['data_field', 'category_field'] },
    ],
    context_analysis: [
      { pattern: /(?:show|calculate|get|find)\s+(?:the\s+)?average\s+(?:of\s+)?(?:column\s+)?([A-Za-z])\s+(?:for|where|when)\s+(\w+)\s+(?:only|equals?|is)?/i, groups: ['column', 'filter_context'] },
      { pattern: /(?:show|calculate|what(?:'s| is))\s+(?:the\s+)?(?:total|sum)\s+(?:of\s+)?(\w+)\s+(?:for|in|during)\s+(\w+)/i, groups: ['data_field', 'time_context'] },
      { pattern: /(?:filter|show|display)\s+(?:data\s+)?(?:for|where)\s+(\w+)\s+(?:is|equals?|=)\s+["']?(\w+)["']?/i, groups: ['field', 'value'] },
      { pattern: /(?:analyze|summarize)\s+(\w+)\s+(?:data|values)?/i, groups: ['data_type'] },
    ],
    save: [
      { pattern: /save\s+(?:the\s+)?(?:workbook|file|document)/i, groups: [] },
      { pattern: /save\s+(?:as\s+)?["']?(.+?)["']?$/i, groups: ['filename'] },
    ],
    new_workbook: [
      { pattern: /(?:create|start|open)\s+(?:a\s+)?new\s+(?:workbook|file|spreadsheet)/i, groups: [] },
    ],
    list_sheets: [
      { pattern: /(?:list|show|display)\s+(?:all\s+)?sheets/i, groups: [] },
      { pattern: /what\s+sheets?\s+(?:do\s+)?(?:we\s+)?have/i, groups: [] },
    ],
    help: [
      { pattern: /^help$|^what can you do|^commands?$|^show commands/i, groups: [] },
    ],
    copy_cell: [
      { pattern: /copy\s+(?:cell\s+)?([A-Za-z]+\d+)\s+to\s+([A-Za-z]+\d+)/i, groups: ['source', 'destination'] },
      { pattern: /copy\s+([A-Za-z]+\d+)\s+(?:to|into)\s+([A-Za-z]+\d+)/i, groups: ['source', 'destination'] },
    ],
    find: [
      { pattern: /find\s+["']?(.+?)["']?(?:\s+in\s+sheet)?$/i, groups: ['value'] },
      { pattern: /search\s+(?:for\s+)?["']?(.+?)["']?$/i, groups: ['value'] },
      { pattern: /where\s+is\s+["']?(.+?)["']?$/i, groups: ['value'] },
    ],
    replace: [
      { pattern: /replace\s+["']?(.+?)["']?\s+with\s+["']?(.+?)["']?$/i, groups: ['search', 'replace'] },
      { pattern: /find\s+and\s+replace\s+["']?(.+?)["']?\s+(?:with|to)\s+["']?(.+?)["']?$/i, groups: ['search', 'replace'] },
    ],
    count_column: [
      { pattern: /count\s+(?:cells?\s+in\s+)?column\s+([A-Za-z]+)/i, groups: ['column'] },
      { pattern: /how\s+many\s+(?:cells?\s+)?(?:in\s+)?column\s+([A-Za-z]+)/i, groups: ['column'] },
    ],
    max_column: [
      { pattern: /(?:max|maximum)\s+(?:of\s+)?column\s+([A-Za-z]+)/i, groups: ['column'] },
      { pattern: /(?:find|get|what(?:'s| is))\s+(?:the\s+)?(?:max|maximum|highest)\s+(?:value\s+)?(?:in\s+)?column\s+([A-Za-z]+)/i, groups: ['column'] },
    ],
    min_column: [
      { pattern: /(?:min|minimum)\s+(?:of\s+)?column\s+([A-Za-z]+)/i, groups: ['column'] },
      { pattern: /(?:find|get|what(?:'s| is))\s+(?:the\s+)?(?:min|minimum|lowest)\s+(?:value\s+)?(?:in\s+)?column\s+([A-Za-z]+)/i, groups: ['column'] },
    ],
    auto_fit: [
      { pattern: /auto\s*fit\s+(?:all\s+)?columns?/i, groups: [] },
      { pattern: /fit\s+(?:column\s+)?widths?/i, groups: [] },
      { pattern: /adjust\s+(?:column\s+)?widths?/i, groups: [] },
    ],
    clear_sheet: [
      { pattern: /clear\s+(?:all\s+)?(?:the\s+)?sheet/i, groups: [] },
      { pattern: /clear\s+(?:all\s+)?data/i, groups: [] },
      { pattern: /delete\s+all\s+data/i, groups: [] },
    ],
    freeze: [
      { pattern: /freeze\s+(?:panes?\s+)?(?:at\s+)?(?:row\s+)?(\d+)?/i, groups: ['row'] },
      { pattern: /freeze\s+(?:the\s+)?(?:top\s+)?(?:header\s+)?row/i, groups: [] },
    ],
    unfreeze: [
      { pattern: /unfreeze\s+(?:panes?|all)?/i, groups: [] },
    ],
  };

  public parseNumber(text: string): number | null {
    const t = text.toLowerCase().trim();
    if (/^\d+$/.test(t)) return parseInt(t, 10);
    return this.numberWords[t] ?? null;
  }

  public getColorCode(colorName: string): string | null {
    return this.colorMap[colorName.toLowerCase()] ?? null;
  }

  public interpretCommand(rawCommand: string): { action: string; params: Record<string, any>; message?: string } {
    const fixed = this.fixSpeechErrors(rawCommand.trim());
    return this.interpretWithRules(fixed);
  }

  private fixSpeechErrors(command: string): string {
    let c = command;
    const excelPatterns: Array<[RegExp, string]> = [
      [/\bsome\s+of\s+row\b/gi, 'sum of row'],
      [/\bsome\s+of\s+column\b/gi, 'sum of column'],
      [/\bsome\s+of\s+col\b/gi, 'sum of column'],
      [/\bsome\s+row\b/gi, 'sum row'],
      [/\bsome\s+column\b/gi, 'sum column'],
      [/\bsome\s+col\b/gi, 'sum column'],
      [/\bdo\s+some\s+of\s+row\b/gi, 'do sum of row'],
      [/\bdo\s+some\s+of\s+column\b/gi, 'do sum of column'],
      [/\bdo\s+some\s+row\b/gi, 'do sum row'],
      [/\bdo\s+some\s+column\b/gi, 'do sum column'],
      [/\bdo\s+some\s+of\b/gi, 'do sum of'],
      [/\bcalculate\s+some\b/gi, 'calculate sum'],
      [/\bfind\s+some\b/gi, 'find sum'],
      [/\bget\s+some\b/gi, 'get sum'],
      [/\badd\s+some\b/gi, 'add sum'],
      [/\btotal\s+some\b/gi, 'total sum'],
      [/\bthe\s+some\s+of\b/gi, 'the sum of'],
      [/\bshow\s+some\s+of\b/gi, 'show sum of'],
    ];
    for (const [pat, rep] of excelPatterns) c = c.replace(pat, rep);

    const general: Array<[RegExp, string]> = [
      [/\braw\b/gi, 'row'],
      [/\braws\b/gi, 'rows'],
      [/\bcaller\b/gi, 'column'],
      [/\bcalm\b/gi, 'column'],
      [/\bcolum\b/gi, 'column'],
      [/\bsheet\s+one\b/gi, 'sheet 1'],
      [/\bsheet\s+to\b/gi, 'sheet 2'],
      [/\bsheet\s+too\b/gi, 'sheet 2'],
      [/\bsheet\s+three\b/gi, 'sheet 3'],
      [/\bbowled\b/gi, 'bold'],
      [/\bweight\b/gi, 'write'],
      [/\bright\s+(\d+|to)\b/gi, 'write $1'],
    ];
    for (const [pat, rep] of general) c = c.replace(pat, rep);
    return c;
  }

  private interpretWithRules(command: string): { action: string; params: Record<string, any>; message?: string } {
    const lower = command.toLowerCase().trim();
    for (const [actionType, patterns] of Object.entries(this.commandPatterns)) {
      for (const pInfo of patterns) {
        const match = pInfo.pattern.exec(lower);
        if (!match) continue;

        const params: Record<string, any> = {};
        pInfo.groups.forEach((groupName, i) => {
          const val = match[i + 1];
          if (val) {
            const v = val.trim();
            if (groupName === 'row' || groupName === 'count') {
              params[groupName] = this.parseNumber(v) ?? 1;
            } else if (groupName === 'color') {
              params.bg_color = this.getColorCode(v) ?? v;
            } else if (['cell', 'start', 'end', 'start_cell', 'end_cell', 'result', 'result_cell', 'column'].includes(groupName)) {
              params[groupName] = v.toUpperCase();
            } else {
              params[groupName] = v;
            }
          }
        });

        if (pInfo.ascending !== undefined) params.ascending = pInfo.ascending;
        if (pInfo.type !== undefined) params.type = pInfo.type;

        if (pInfo.rowSum && 'row' in params) return { action: 'sum_row', params: { row: Number(params.row) } };
        if (pInfo.rowAvg && 'row' in params) return { action: 'average_row', params: { row: Number(params.row) } };
        if (pInfo.columnAvg && 'column' in params) return { action: 'average_column', params: { column: String(params.column).toUpperCase() } };
        if (pInfo.columnSum && 'column' in params) return { action: 'sum_column', params: { column: String(params.column).toUpperCase() } };

        if (actionType === 'format_column') {
          const col = String(params.column || 'A').toUpperCase();
          const hex = this.getColorCode(String(params.bg_color || params.color || '').toLowerCase());
          return { action: 'format_column', params: { column: col, bg_color: hex || 'FFFF00' } };
        }

        if (actionType === 'context_chart') {
          const title = `${params.data_field || 'Data'} by ${params.category_field || 'Category'}`;
          return {
            action: lower.includes('pie') ? 'chart_pie' : 'chart_bar',
            params: { data_range: 'A1:B10', title, context: params },
          };
        }

        if (actionType === 'context_analysis') {
          params.context_aware = true;
          if (lower.includes('average')) return { action: 'average', params: { start: 'A1', end: 'A10', context: params } };
          if (lower.includes('sum') || lower.includes('total')) return { action: 'sum', params: { start: 'A1', end: 'A10', context: params } };
          return { action: 'filter', params };
        }

        return { action: actionType, params };
      }
    }

    return {
      action: 'unknown',
      params: {},
      message: `I couldn't understand the command: '${command}'. Try saying 'help' for available commands.`,
    };
  }

  public getHelpText(): string {
    return `📊 **Voice-Controlled Excel Assistant - Available Commands**

**Data Entry:**
• "Write 'Hello' to cell A1"
• "Set cell B2 to 100"
• "Read cell A1"
• "Clear cell B2" / "Clear cells A1 to B10"

**Formatting:**
• "Make cell A1 bold"
• "Format B2 as italic"
• "Color cell C3 red" / "Highlight A1 yellow"
• "Format D4 as currency"
• "Add border to A1:D10"
• "Merge cells A1 to C1"

**Rows & Columns:**
• "Insert row at row 5"
• "Delete row 3"
• "Insert column at column B"
• "Delete column C"

**Formulas:**
• "Sum A1 to A10 in cell A11"
• "Average B1 through B10"
• "Find the maximum in C1 to C20"
• "Insert formula =B1*C1 in cell D1"

**Charts:**
• "Create a bar chart for A1:B10"
• "Create a pie chart for sales data"
• "Create a line chart"

**Data Operations:**
• "Sort by column A ascending"
• "Sort data descending"
• "Filter column B where value is Sales"

**Sheets:**
• "Create new sheet named 'Report'"
• "Delete sheet 'Old Data'"
• "Switch to sheet 'Summary'"
• "List all sheets"

**Sample Data:**
• "Create sample sales data"
• "Add sample employee data"
• "Generate inventory data"

**File Operations:**
• "Save the workbook"
• "Create new workbook"`;
  }
}
