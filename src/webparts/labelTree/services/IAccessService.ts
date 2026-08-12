/**
 * Contract for checking whether the current user has access to a given
 * root-level group/label node.
 */
export interface IAccessService {
  hasAccess(groupIds: string[]): Promise<{map: Map<string, boolean>, err: string}>;
}
