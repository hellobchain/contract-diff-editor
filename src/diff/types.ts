export interface ParaInfo {
  blockId: string;
  text: string;
  index: number;
}

export interface TextRange {
  start: number;
  length: number;
}

export type SensitiveKind = 'percent' | 'duration' | 'amount';

export interface SensitiveMark extends TextRange {
  kind: SensitiveKind;
}

export type ChunkKind = 'modified' | 'added' | 'deleted';

export interface ChunkEdit {
  leftStart: number;
  leftLength: number;
  rightText: string;
}

export interface DiffChunk {
  id: string;
  kind: ChunkKind;
  left?: ParaInfo;
  right?: ParaInfo;
  leftRanges: TextRange[];
  rightRanges: TextRange[];
  leftSensitive: SensitiveMark[];
  rightSensitive: SensitiveMark[];
  edits: ChunkEdit[];
  sensitiveOnly: boolean;
  formatChanged: boolean;
  formatSummary: string;
}

export interface DiffGroup {
  chunks: DiffChunk[];
}

export interface DiffStats {
  modified: number;
  added: number;
  deleted: number;
  formatted: number;
  total: number;
  groups: number;
}

export interface DiffResult {
  chunks: DiffChunk[];
  groups: DiffGroup[];
  leftToRight: Map<string, string>;
  rightToLeft: Map<string, string>;
  stats: DiffStats;
}
