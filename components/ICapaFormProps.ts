import { SPFI } from '@pnp/sp';
import { MSGraphClientFactory } from '@microsoft/sp-http';

export interface ICapaFormProps {
  sp: SPFI;
  toEmail: string;
  msGraphClientFactory?: MSGraphClientFactory;
  // expose AAD token provider factory for diagnostics (optional)
  aadTokenProviderFactory?: any;
}
