import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { initializeIcons } from '@fluentui/react/lib/Icons';

import * as strings from 'DocumentUploadWebPartStrings';
import DocumentUpload from './components/DocumentUpload';
import { IDocumentUploadProps } from './components/IDocumentUploadProps';

export interface IDocumentUploadWebPartProps {
  libraryName: string;
}

const DEFAULT_LIBRARY_NAME = 'DocumentSubmission';

export default class DocumentUploadWebPart extends BaseClientSideWebPart<IDocumentUploadWebPartProps> {

  private _root: Root | undefined;

  public render(): void {
    const element: React.ReactElement<IDocumentUploadProps> = React.createElement(
      DocumentUpload,
      {
        libraryName: this.properties.libraryName || DEFAULT_LIBRARY_NAME,
        userDisplayName: this.context.pageContext.user.displayName,
        webAbsoluteUrl: this.context.pageContext.web.absoluteUrl,
        spHttpClient: this.context.spHttpClient
      }
    );

    if (!this._root) {
      this._root = createRoot(this.domElement);
    }

    this._root.render(element);
  }

  protected onInit(): Promise<void> {
    initializeIcons();
    return Promise.resolve();
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    const { semanticColors, palette } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--bodyBackground', semanticColors.bodyBackground || null);
      this.domElement.style.setProperty('--bodyDivider', semanticColors.bodyDivider || null);
    }

    if (palette) {
      this.domElement.style.setProperty('--themePrimary', palette.themePrimary || null);
      this.domElement.style.setProperty('--neutralLighter', palette.neutralLighter || null);
      this.domElement.style.setProperty('--neutralTertiary', palette.neutralTertiary || null);
      this.domElement.style.setProperty('--neutralSecondary', palette.neutralSecondary || null);
    }
  }

  protected onDispose(): void {
    this._root?.unmount();
    this._root = undefined;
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
                PropertyPaneTextField('libraryName', {
                  label: strings.LibraryNameFieldLabel,
                  description: strings.LibraryNameFieldDescription
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
