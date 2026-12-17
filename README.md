## Summary

This Solution contains the Label Tree webpart for SPFx. The user provides a list of items and security groups and the part automatically checks and displays access for the signed-in user. It is important to note that this feature should not be used as a security feature, only as visual display for improved user experience.

## Used SharePoint Framework Version

[![version](https://img.shields.io/badge/version-1.22.2-green.svg)](https://img.shields.io/badge/version-1.22.2-green.svg)

## Applies to

- [SharePoint Framework](https://aka.ms/spfx)
- [Microsoft 365 tenant](https://docs.microsoft.com/sharepoint/dev/spfx/set-up-your-developer-tenant)

> Get your own free development tenant by subscribing to [Microsoft 365 developer program](http://aka.ms/o365devprogram)

## Prerequisites

No additional permissions required at this time. 

## Solution

| Solution    | Author(s)                                               |
| ----------- | ------------------------------------------------------- |
| labelTree   | Ryan Janvrin, University of Guelph Office of IRP        |


## Disclaimer

**THIS CODE IS PROVIDED _AS IS_ WITHOUT WARRANTY OF ANY KIND, EITHER EXPRESS OR IMPLIED, INCLUDING ANY IMPLIED WARRANTIES OF FITNESS FOR A PARTICULAR PURPOSE, MERCHANTABILITY, OR NON-INFRINGEMENT.**

---

## Getting started
### Clone repository and install dependencies

- Clone this repository
- Ensure that you are at the solution folder
- in the command-line run:
  - `npm install -g @rushstack/heft`
  - `npm install`

Other build commands can be listed using `heft --help`.

### Deploying to SharePoint
When you have made changes:
- Test in local browser
  - `heft build`
  - `heft start --nobrowser`
  - Go to your local workbench and view
- Get ready to move to SharePoint
  - `heft package-solution --production`
- Go to SharePoint and upload to the App Catalogue

## Overview of important files and folders
LabelTreeWebPart.ts: The main body of the web part. Contains web part property specifications as well as start-up behaviour.

utils/buildLabelTree.ts: Creates the tree relationship from a flat array of list items. Also validates tree for things that may crash it.

services/AccessService.ts, services/QueryListService.ts: Functions that are used to check access to security groups and fetch items from the Data Portal Apps list, respectively. 

components/LabelTree.tsx: Uses react framework to define how the web part should be built. Checks access to security groups using AccessService. 

components/TreeNode.tsx: Uses react framework to display a node in the web part. Called for each node to display access and link to a report.

components/LabelTree.module.scss: Formatting rules for LabelTree.tsx and TreeNode.tsx

## References

- [Getting started with SharePoint Framework](https://docs.microsoft.com/sharepoint/dev/spfx/set-up-your-developer-tenant)
- [Building for Microsoft teams](https://docs.microsoft.com/sharepoint/dev/spfx/build-for-teams-overview)
- [Use Microsoft Graph in your solution](https://docs.microsoft.com/sharepoint/dev/spfx/web-parts/get-started/using-microsoft-graph-apis)
- [Publish SharePoint Framework applications to the Marketplace](https://docs.microsoft.com/sharepoint/dev/spfx/publish-to-marketplace-overview)
- [Microsoft 365 Patterns and Practices](https://aka.ms/m365pnp) - Guidance, tooling, samples and open-source controls for your Microsoft 365 development
- [Heft Documentation](https://heft.rushstack.io/)