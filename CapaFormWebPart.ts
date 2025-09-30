import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart, PropertyPaneTextField } from '@microsoft/sp-webpart-base';
import * as React from 'react';
import * as ReactDom from 'react-dom';

import CapaForm, { ICapaFormProps } from './components/CapaForm';
import { setupSP, sp as spInstance } from '../../Shared/setupSP';

export interface ICapaFormWebPartProps {
  toEmail: string;
}

export default class CapaFormWebPart extends BaseClientSideWebPart<ICapaFormWebPartProps> {

  public async onInit(): Promise<void> {
    await super.onInit();
    // Initialize your PnPjs singleton with the WP context
    setupSP(this.context);
  }

  public render(): void {
    const element: React.ReactElement<ICapaFormProps> = React.createElement(CapaForm, {
      sp: spInstance(),                               // <- uses your shared sp()
      toEmail: this.properties.toEmail || 'capa-functional@contoso.com',
      msGraphClientFactory: this.context.msGraphClientFactory,
      aadTokenProviderFactory: this.context.aadTokenProviderFactory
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
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
