/**
 * One row in the property pane's "Label rows" collection editor.
 * The tree is reconstructed from these flat rows using parentId:
 * a row with no parentId is a root (group); a row whose parentId
 * matches another row's id becomes that row's child.
 */
export interface ILabelRow {
  name: string;
  groupId?: string;
  /** id of the parent row, or empty/undefined for a root/group node. */
  parentId?: string;

  /**
   * Link target for this row. Only meaningful on root rows (no
   * parentId) - the tree renders it as a clickable link on the group
   * name. Ignored on child rows.
   */
  url?: string;
}
