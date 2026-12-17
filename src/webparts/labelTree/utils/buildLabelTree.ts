import { ILabelNode } from '../models/ILabelNode';
import { ILabelRow } from '../models/ILabelRow';

export interface IBuildLabelTreeResult {
  tree: ILabelNode[];
  uniqueIds: string[],
  error?: string;
}

/**
 * Builds a nested ILabelNode[] tree from the flat rows edited in the
 * property pane's collection-data grid. Rows with no parentId become
 * root nodes (groups); everything else is nested under the row whose
 * id matches its parentId.
 *
 * Returns a validation error (and an empty tree) instead of throwing,
 * so the caller can fall back to sample data and surface a message.
 */
export function buildLabelTree(rows: ILabelRow[]): IBuildLabelTreeResult {
  if (!rows || rows.length === 0) {
    return { tree: [], uniqueIds: [] };
  }

  const byId = new Map<string, ILabelRow>();

  for (const row of rows) {
    const id = (row.name || '').trim();
    if (!id) {
      return { tree: [], uniqueIds: [], error: 'Every row needs a non-empty "Id".' };
    }
    if (byId.has(id)) {
      return { tree: [], uniqueIds: [], error: `Duplicate id "${id}" - every row's Id must be unique.` };
    }
    if (!row.name || row.name.trim().length === 0) {
      return { tree: [], uniqueIds: [], error: `Row "${id}" is missing a "Name".` };
    }
    byId.set(id, row);
  }

  // Validate parent references and detect cycles.
  //I'm not sure I actually want to have one invalid parent ID crash the whole tree?
  for (const row of rows) {
    const parentId = (row.parentId || '').trim();
    if (!parentId) {
      continue;
    }
    if (parentId === row.name) {
      return { tree: [], uniqueIds: [], error: `Row "${row.name}" lists itself as its own parent.` };
    }
    if (!byId.has(parentId)) { 
      return {
        tree: [],
        uniqueIds: [], 
        error: `Row "${row.name}" has parent id "${parentId}", which doesn't match any row's Id.`
      };
    }
    

    const visited = new Set<string>([row.name]);
    let current: string | undefined = parentId;
    while (current) {
      if (visited.has(current)) {
        return { tree: [], uniqueIds: [], error: `Circular parent chain detected involving row "${row.name}".` };
      }
      visited.add(current);
      const parentRow: ILabelRow | undefined = byId.get(current);
      current = parentRow && parentRow.parentId ? parentRow.parentId.trim() : undefined;
    }
  }

  // Group children by parentId, preserving original row order.
  const childrenByParent = new Map<string, ILabelRow[]>();
  const roots: ILabelRow[] = [];
  

  for (const row of rows) {
    const parentId = (row.parentId || '').trim();
    if (!parentId) {
      roots.push(row);
    } else {
      const siblings = childrenByParent.get(parentId) || [];
      siblings.push(row);
      childrenByParent.set(parentId, siblings);
    }
  }

  const toNode = (row: ILabelRow): ILabelNode => {
    const children = childrenByParent.get(row.name);
    return {
      name: row.name,
      groupId: row.groupId,
      url: row.url && row.url.trim().length > 0 ? row.url.trim() : undefined,
      children: children && children.length > 0 ? children.map(toNode) : undefined
    };
  };

  const uniqueIds: Set<string> = new Set<string>()

  for(const row of rows) {
    if(row.groupId){
      uniqueIds.add(row.groupId);
    }
  }

  return { tree: roots.map(toNode), uniqueIds: Array.from(uniqueIds) };
}
