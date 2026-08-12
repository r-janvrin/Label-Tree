import * as React from 'react';
import { MessageBar, MessageBarType } from '@fluentui/react';
import { ILabelTreeProps } from './ILabelTreeProps';
import { TreeNode } from './TreeNode';
import styles from './LabelTree.module.scss'; //this line causes an error in Visual Studio but not in compiling
import { WebPartContext } from '@microsoft/sp-webpart-base';


//
function getCachedMap(uniqueIds: string[], context: WebPartContext): Map<string, boolean | undefined>{
  const cachedUser = localStorage.getItem("cache:tree.activeUser") ?? "";
  const cacheMap = localStorage.getItem("cache:tree.accessible_groups") ?? "[]";  //empty if not in cache
  const activeUser = context.pageContext.user.loginName;

  if(cachedUser !== activeUser) return new Map(uniqueIds.map((l) => [l, undefined]));

  try{
    const m = new Map<string, boolean>(JSON.parse(cacheMap));
    const uniqueMap = new Map<string, boolean | undefined>();

    //If the ID isn't in the cached map, have it be undefined
    uniqueIds.forEach(id => uniqueMap.set(id, m.has(id) ? m.get(id) : undefined));
    return uniqueMap;
  } catch(error){
    console.error(error)
  }
  //Something is wrong with the cache, have it be undefined
  return new Map(uniqueIds.map((l) => [l, undefined]));
}


export const LabelTree: React.FC<ILabelTreeProps> = (props) => {
  const { labels, uniqueIds, accessService, title, defaultExpandRoots, configError, context } = props;

  

  const [expandedIds, setExpandedIds] = React.useState<Set<string>>(
    () => new Set(defaultExpandRoots ? labels.map((l) => l.name) : [])
  );

  const [accessMap, setAccessMap] = React.useState<Map<string, boolean | undefined>>(//Default to the cached value for all groups. Spinner if not in cache
    getCachedMap(uniqueIds, context)
  );

  const [accessError, setAccessError] = React.useState<string | undefined>();

  React.useEffect(() => {
    let cancelled = false;

    //Check access for the user
    const load = async (ids: string[]): Promise<void> => {
      accessService.hasAccess(ids)
        .then((results) => {
          if (cancelled) return;
          setAccessMap(results.map);
          setAccessError(undefined);
          if(results.err) setAccessError(results.err);
        })
        .catch((error) => { //If there is an error, no access
          if (cancelled) return;
          //Default to "no access"
          setAccessError("Something went wrong while checking permissions. Access indicators may be invalid")
          console.error(error);
          setAccessMap(new Map( ids.map((id) => [id, false])));
        });
        
        return;
    };


    // eslint-disable-next-line @typescript-eslint/no-floating-promises
    load(uniqueIds).catch(err => console.error(err));

    return () => {
      cancelled = true;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [labels, accessService]);

  const onToggleExpand = React.useCallback((id: string) => {
    setExpandedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) {
        next.delete(id);
      } else {
        next.add(id);
      }
      return next;
    });
  }, []);

  return (
    <div className={styles.labelTree}>
      {title ? <div className={styles.header}>{title}</div> : null}
      {configError ? (
        <MessageBar messageBarType={MessageBarType.warning} className={styles.configError}>
          {configError}
        </MessageBar>
      ) : null}
      {accessError ? (
        <MessageBar messageBarType={MessageBarType.warning} className={styles.configError}>
          {accessError}
        </MessageBar>
      ) : null}
      <div className={styles.treeContainer}>
        {labels.length === 0 ? (
          <div className={styles.emptyState}>No labels to display.</div>
        ) : (
          labels.map((root) => (
            <TreeNode
              key={root.name}
              node={root}
              level={0}
              isRoot={true}
              expandedIds={expandedIds}
              onToggleExpand={onToggleExpand}
              accessMap={accessMap}
            />
          ))
        )}
      </div>
    </div>
  );
};
