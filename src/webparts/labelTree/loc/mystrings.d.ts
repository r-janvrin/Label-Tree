declare interface ILabelTreeWebPartStrings {
  PropertyPaneDescription: string;
  BasicGroupName: string;
  TitleFieldLabel: string;
  ListFieldLabel: string;
  DefaultExpandRootsFieldLabel: string;
  LabelRowsGroupName: string;
  LabelRowsFieldLabel: string;
  LabelRowsPanelHeader: string;
  LabelRowsManageButtonLabel: string;
  LabelRowsNameColumn: string;
  LabelRowsNamePlaceholder: string;
  LabelRowsDescriptionColumn: string;
  LabelRowsParentIdColumn: string;
  LabelRowsParentIdPlaceholder: string;
  LabelRowsUrlColumn: string;
  LabelRowsUrlPlaceholder: string;
  LabelRowsSecurityColumn: string;
  LabelRowsSecurityPlaceholder: string;
}

declare module 'LabelTreeWebPartStrings' {
  const strings: ILabelTreeWebPartStrings;
  export = strings;
}
