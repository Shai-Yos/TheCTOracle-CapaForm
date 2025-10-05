import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart, PropertyPaneTextField } from '@microsoft/sp-webpart-base';
import * as React from 'react';
import * as ReactDom from 'react-dom';

import CapaForm, { ICapaFormProps } from './components/CapaForm';
import { setupSP, sp as spInstance } from '../../Shared/setupSP';

export interface ICapaFormWebPartProps {
  toEmail: string;
  msalClientId?: string;
  msalAuthority?: string;     // e.g. https://login.microsoftonline.com/<tenantId>
  msalRedirectUri?: string;   // the exact page hosting the web part
}

export default class CapaFormWebPart extends BaseClientSideWebPart<ICapaFormWebPartProps> {

  public async onInit(): Promise<void> {
    await super.onInit();
    setupSP(this.context);
  }

  public render(): void {
    const element: React.ReactElement<ICapaFormProps> = React.createElement(CapaForm, {
      sp: spInstance(),
      toEmail: this.properties.toEmail || 'capa-functional@contoso.com',
      aadTokenProviderFactory: this.context.aadTokenProviderFactory,

      // Pass your MSAL app settings to the React component
      msalClientId: this.properties.msalClientId,
      msalAuthority: this.properties.msalAuthority,
      msalRedirectUri: this.properties.msalRedirectUri
    });

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration() {
    return {
      pages: [
        {
          header: { description: 'CapaForm settings' },
          groups: [
            {
              groupName: 'Delivery',
              groupFields: [
                PropertyPaneTextField('toEmail', {
                  label: 'Recipient email',
                  placeholder: 'capa-functional@contoso.com'
                }),
                PropertyPaneTextField('msalClientId', {
                  label: 'MSAL Client ID (App ID)',
                  placeholder: 'xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx'
                }),
                PropertyPaneTextField('msalAuthority', {
                  label: 'MSAL Authority',
                  placeholder: 'https://login.microsoftonline.com/<tenant-id>'
                }),
                PropertyPaneTextField('msalRedirectUri', {
                  label: 'MSAL Redirect URI',
                  placeholder: 'https://<tenant>.sharepoint.com/sites/<site>/SitePages/<page>.aspx'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
