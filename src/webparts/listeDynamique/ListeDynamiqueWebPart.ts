import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';


import * as strings from 'ListeDynamiqueWebPartStrings';
import ListeDynamique from './components/ListeDynamique';
import { IListeDynamiqueProps } from './components/IListeDynamiqueProps';

// Définition de l'interface des propriétés du WebPart
export interface IListeDynamiqueWebPartProps {
  listName: string;
  siteUrl: string;
}

export default class ListeDynamiqueWebPart extends BaseClientSideWebPart<IListeDynamiqueWebPartProps> {

   

  public render(): void {
    const element: React.ReactElement<IListeDynamiqueProps> = React.createElement(
      ListeDynamique,
      {
        context: this.context,
        listName: this.properties.listName,
        siteUrl: this.properties.siteUrl
      }
    );

    ReactDom.render(element, this.domElement);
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
                PropertyPaneTextField('listName', {
                  label: 'Nom de la liste SharePoint'
                }),
                PropertyPaneTextField('siteUrl', {
                  label: 'URL du site SharePoint'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
