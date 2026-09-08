import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  PropertyFieldCollectionData,
  CustomCollectionFieldType
} from '@pnp/spfx-property-controls/lib/PropertyFieldCollectionData';

import * as strings from 'LabelTreeWebPartStrings';
import { LabelTree } from './components/LabelTree';
import { ILabelTreeProps } from './components/ILabelTreeProps';
import { IAccessService } from './services/IAccessService';
import { AccessService } from './services/AccessService';
import { ILabelNode } from './models/ILabelNode';
import { ILabelRow } from './models/ILabelRow';
import { buildLabelTree } from './utils/buildLabelTree';

import { get_list_items } from './services/QueryListService'

export interface ILabelTreeWebPartProps {
  title: string;
  useList: boolean;
  defaultExpandRoots: boolean;
  /** Flat rows edited in the property pane's collection-data grid. */
  labelRows: ILabelRow[];
}

export default class LabelTreeWebPart extends BaseClientSideWebPart<ILabelTreeWebPartProps> {
  private accessService!: IAccessService;

  private rows!: ILabelRow[]

  protected async onInit(): Promise<void> {
    this.accessService = new AccessService(this.context);

    this.rows = this.properties.labelRows;

    if(this.properties.useList){
      try{
        this.rows = await get_list_items(this.context);
      }
      catch(error: any){ // eslint-disable-line @typescript-eslint/no-explicit-any
        console.error(error)
      }
    }
      

    return super.onInit();
  }

  public render(): void {
    const { labels, uniqueIds, error } = this.getLabelTrees();

    const element: React.ReactElement<ILabelTreeProps> = React.createElement(LabelTree, {
      labels,
      uniqueIds: uniqueIds,
      accessService: this.accessService,
      title: this.properties.title,
      defaultExpandRoots: this.properties.defaultExpandRoots,
      configError: error,
      context: this.context
    });

    ReactDom.render(element, this.domElement);
  }

  /**
   * Converts the property pane's flat labelRows into the nested
   * ILabelNode[] tree.
   * (missing id/name, bad parentId reference, or a parent cycle).
   */
  private getLabelTrees(): { labels: ILabelNode[]; uniqueIds: string[], error?: string } {
    const rows = this.rows;

    if (!rows || rows.length === 0) {
      return { labels: [], uniqueIds: [] };
    }

    const { tree, uniqueIds, error } = buildLabelTree(rows);
    if (error) {
      return {
        labels: [],
        uniqueIds: [],
        error: `Label rows configuration is invalid: ${error}`
      };
    }

    return { labels: tree, uniqueIds: uniqueIds };
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }


  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('title', {
                  label: strings.TitleFieldLabel
                }),
                PropertyPaneToggle('useList', {
                  label: strings.ListFieldLabel
                }),
                PropertyPaneToggle('defaultExpandRoots', {
                  label: strings.DefaultExpandRootsFieldLabel
                })
              ]
            },
            {
              groupName: strings.LabelRowsGroupName,
              groupFields: [
                PropertyFieldCollectionData('labelRows', {
                  key: 'labelRows',
                  label: strings.LabelRowsFieldLabel,
                  panelHeader: strings.LabelRowsPanelHeader,
                  manageBtnLabel: strings.LabelRowsManageButtonLabel,
                  enableSorting: true,
                  disabled: false,
                  value: this.properties.labelRows,
                  fields: [
                    {
                      id: 'name',
                      title: strings.LabelRowsNameColumn,
                      type: CustomCollectionFieldType.string,
                      required: true,
                      placeholder: strings.LabelRowsNamePlaceholder
                    },
                    {
                      id: 'parentId',
                      title: strings.LabelRowsParentIdColumn,
                      type: CustomCollectionFieldType.string,
                      required: false,
                      placeholder: strings.LabelRowsParentIdPlaceholder
                    },
                    {
                      id: 'url',
                      title: strings.LabelRowsUrlColumn,
                      type: CustomCollectionFieldType.url,
                      required: false,
                      placeholder: strings.LabelRowsUrlPlaceholder
                    },
                    {
                      id: 'groupId',
                      title: strings.LabelRowsSecurityColumn,
                      type: CustomCollectionFieldType.string,
                      required: false,
                      placeholder: strings.LabelRowsSecurityPlaceholder
                    }
                  ]
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
