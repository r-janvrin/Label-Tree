import { ILabelNode } from '../models/ILabelNode';
import { IAccessService } from '../services/IAccessService';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface ILabelTreeProps {
  /** The forest of label trees to render. Each top-level item is a "group" root. */
  labels: ILabelNode[];

  /** Set of group IDs to check access for. */
  uniqueIds: string[];

  /** Custom access-checking implementation. See services/IAccessService.ts. */
  accessService: IAccessService;

  /** Optional title rendered above the tree. */
  title?: string;

  /** When true, all root nodes start expanded. Defaults to false. */
  defaultExpandRoots?: boolean;

  /**
   * If the web part's labelsJson property failed to parse/validate, this
   * holds a human-readable message. LabelTree shows it as a dismissible
   * banner above the (fallback) tree.
   */
  configError?: string;

  context: WebPartContext;
}
