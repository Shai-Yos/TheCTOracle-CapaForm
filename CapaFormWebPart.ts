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
    
    // Set global MSAL configuration (runs once on page load, even in View mode)
    this._setGlobalMsalConfig();
  }

  private _setGlobalMsalConfig(): void {
    // Only set if not already configured
    if (!(window as any).__MSAL_CLIENT_ID) {
      // TODO: Replace these with your actual Azure AD App values
      (window as any).__MSAL_CLIENT_ID = '6cad1e5a-7eda-44f7-981f-00e03cba9bb9';
      (window as any).__MSAL_AUTHORITY = 'https://login.microsoftonline.com/1a407a2d-7675-4d17-8692-b3ac285306e4';
      (window as any).__MSAL_REDIRECT_URI = window.location.origin + window.location.pathname;
      
      console.log('✅ MSAL configuration set globally from CapaFormWebPart');
    }
  }

  public render(): void {
    const element: React.ReactElement<ICapaFormProps> = React.createElement(CapaForm, {
      sp: spInstance(),
      toEmail: this.properties.toEmail || 'ctami.capa@philips.com', // Default CAPA recipient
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
