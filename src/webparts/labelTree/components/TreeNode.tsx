import * as React from 'react';
import { Icon, Checkbox, Spinner, SpinnerSize, TooltipHost } from '@fluentui/react';
import { ILabelNode } from '../models/ILabelNode';
import styles from './LabelTree.module.scss'; //this line causes an error in Visual Studio but not in compiling

export interface ITreeNodeProps {
  node: ILabelNode;
  level: number;
  isRoot: boolean;
  expandedIds: Set<string>;
  onToggleExpand: (id: string) => void;
  /** undefined = loading, true = has access, false = no access. */
  accessMap: Map<string, boolean | undefined>;
}

export const TreeNode: React.FC<ITreeNodeProps> = (props) => {
  const { node, level, isRoot, expandedIds, onToggleExpand, accessMap } = props;
  const hasChildren = !!node.children && node.children.length > 0;
  const isExpanded = expandedIds.has(node.name);
  const access = accessMap.get(node.groupId ?? "");

  const rowClassName = [
    styles.treeRow,
    isRoot ? styles.rootRow : styles.childRow
  ].join(' ');

  const toggle = (): void => {
    if (hasChildren) {
      onToggleExpand(node.name);
    }
  };

  const onChevronKeyDown = (e: React.KeyboardEvent): void => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      toggle();
    }
  };

  const renderAccessIndicator = (): JSX.Element => {
    if (access === undefined) {
      return (
        <span className={styles.accessIndicator}>
          <Spinner size={SpinnerSize.xSmall} />
        </span>
      );
    }
    return (
      <span className={styles.accessIndicator}>
        <TooltipHost content={access ? 'You have access to this group' : 'You do not have access to this group'}>
          <Checkbox
           checked={access} 
           disabled 
           label={undefined} 
           styles={{
            checkbox: {
              backgroundColor: access ? '#3fba3f' : '#ffffff',
              borderColor: access ? '#2e8b2e' : '#c2c2c2',
            },
            checkmark: {
              color: '#fff',
            },
          }}
          />
        </TooltipHost>
      </span>
    );
  };

  const renderLabel = (): JSX.Element => {
    if (node.url) { //Check mark with link
      return (
        <a className={styles.headerLink} href={node.url} target="_blank" rel="noopener noreferrer">
          <span className={styles.nodeLabel}>{node.name}</span>
        </a>
        );
    }
    // if (node.url) { //link with no Access
    //   return (
    //     <a className={styles.nodeLabelLink} href={node.url} target="_blank" rel="noopener noreferrer">
    //       <span className={styles.nodeLabel}>{node.name}</span>
    //     </a>
    //     );
    // }
    if (hasChildren) { //Expand chevron box to cover entire row - Has children but no link
      return (
        <span
          className={styles.clickableRow}
          role="button"
          tabIndex={0}
          onClick={toggle}
          onKeyDown={onChevronKeyDown}
        >
          <Icon iconName={isExpanded ? 'ChevronDown' : 'ChevronRight'} className={styles.chevron} />
          {node.groupId ? renderAccessIndicator(): null}
          <span className={styles.nodeLabel}>{node.name}</span>
        </span>
      );
    }
    return (
      <a>
        <span className={styles.nodeLabel}>{node.name}</span>
      </a>
    );
  };

  return (
    <div className={styles.treeNode}>
      <div className={rowClassName} style={{ paddingLeft: level * 20 }}>
        {!(hasChildren && !node.url) ? 
        <span
          className={styles.chevronSlot}
          onClick={hasChildren ? toggle : undefined}
          role={hasChildren ? 'button' : undefined}
          aria-expanded={hasChildren ? isExpanded : undefined}
          aria-label={hasChildren ? (isExpanded ? 'Collapse' : 'Expand') : undefined}
          tabIndex={hasChildren ? 0 : undefined}
          onKeyDown={hasChildren ? onChevronKeyDown : undefined}
        >
          {hasChildren ? (
            <Icon iconName={isExpanded ? 'ChevronDown' : 'ChevronRight'} className={styles.chevron} />
          ) : null}
        </span> : null}

        {node.groupId && node.url ? renderAccessIndicator() : null}

        {renderLabel()}
        

        
        
      </div>

      {hasChildren && isExpanded ? (
        <div className={styles.childrenContainer}>
          {node.children!.map((child) => (
            <TreeNode
              key={child.name}
              node={child}
              level={level + 1}
              isRoot={false}
              expandedIds={expandedIds}
              onToggleExpand={onToggleExpand}
              accessMap={accessMap}
            />
          ))}
        </div>
      ) : null}
    </div>
  );
};
