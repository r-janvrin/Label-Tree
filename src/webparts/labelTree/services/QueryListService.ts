import { WebPartContext } from '@microsoft/sp-webpart-base';
import { spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/views";
import "@pnp/sp/items";

import { ILabelRow } from '../models/ILabelRow';




// This function is used to Query the SharePoint List "Data Portal Apps". Currently, it is unused because it would add in ~150-200ms in loading time each visit.
// It is preferred when using lists as it gets the items in the order they appear
export async function get_list_items (context: WebPartContext): Promise<ILabelRow[]> {
    console.log("Start: ", new Date().getTime())
    const VIEW_XML = `<?xml version="1.0" encoding="utf-8"?><entry xml:base="https://uoguelphca.sharepoint.com/sites/InstitutionalDataPortal/_api/" xmlns="http://www.w3.org/2005/Atom" xmlns:d="http://schemas.microsoft.com/ado/2007/08/dataservices" xmlns:m="http://schemas.microsoft.com/ado/2007/08/dataservices/metadata" xmlns:georss="http://www.georss.org/georss" xmlns:gml="http://www.opengis.net/gml"><id>https://uoguelphca.sharepoint.com/sites/InstitutionalDataPortal/_api/Web/Lists(guid'6cfd1df1-b3ed-4ab0-9c66-cec7c2aea2d1')/Views(guid'847f6292-93a9-45c2-a016-ff6086e16873')</id><category term="SP.View" scheme="http://schemas.microsoft.com/ado/2007/08/dataservices/scheme" /><link rel="edit" href="Web/Lists(guid'6cfd1df1-b3ed-4ab0-9c66-cec7c2aea2d1')/Views(guid'847f6292-93a9-45c2-a016-ff6086e16873')" /><title /><updated>2026-08-11T17:42:30Z</updated><author><name /></author><content type="application/xml"><m:properties><d:ListViewXml>&lt;View Name="{847F6292-93A9-45C2-A016-FF6086E16873}" DefaultView="TRUE" MobileView="TRUE" MobileDefaultView="TRUE" Type="HTML" DisplayName="All Items" Url="/sites/InstitutionalDataPortal/Lists/Data Portal Apps/AllItems.aspx" Level="1" BaseViewID="1" ContentTypeID="0x" ImageUrl="/_layouts/15/images/generic.png?rev=50" &gt;&lt;Query/&gt;&lt;ViewFields&gt;&lt;FieldRef Name="LinkTitle"/&gt;&lt;FieldRef Name="ParentName"/&gt;&lt;FieldRef Name="SecurityGroupID"/&gt;&lt;FieldRef Name="Link"/&gt;&lt;/ViewFields&gt;&lt;RowLimit Paged="TRUE"&gt;30&lt;/RowLimit&gt;&lt;JSLink&gt;clienttemplates.js&lt;/JSLink&gt;&lt;XslLink Default="TRUE"&gt;main.xsl&lt;/XslLink&gt;&lt;Toolbar Type="Standard"/&gt;&lt;/View&gt;</d:ListViewXml></m:properties></content></entry>`

    const siteUrl = "https://uoguelphca.sharepoint.com/sites/InstitutionalDataPortal"
    const sp = spfi(siteUrl).using(SPFx(context));
    const list = sp.web.lists.getByTitle('Data Portal Apps');

    
    const result = await list.renderListDataAsStream({
        ViewXml: VIEW_XML
    });

    const rows: ILabelRow[] = []
    result.Row.forEach( (item: any) => // eslint-disable-line @typescript-eslint/no-explicit-any
        rows.push({
            name: item.Title ?? "INVALID_NAME",
            parentId: item.ParentName,
            groupId: item.SecurityGroupID,
            url: item.Link
        })
    ) //Could be expanded to create an item for each


    console.log("Done: ", new Date().getTime())
    return rows;
} 