/**
 * A single node in the label tree.
 * A "root" node (no parent) represents a group; its children represent
 * the drill-down hierarchy of labels underneath that group.
 */
export interface ILabelNode {
  /** Unique Display name of the label / group. */
  name: string;


  /** Child nodes. Omit or leave empty for a leaf label. */
  children?: ILabelNode[];

  /** ID of the Microsoft Security Group for this report */
  groupId?: string;

  /**
   * Optional link target. Rendered as a clickable link
   * Expanding/collapsing is always done
   * via the chevron, independent of this link.
   */
  url?: string;
}
