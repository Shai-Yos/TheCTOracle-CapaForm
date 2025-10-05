// ICapaFormProps.ts
import type { SPFI } from "@pnp/sp";
import type { AadTokenProviderFactory } from "@microsoft/sp-http";

export interface ICapaFormProps {
  sp: SPFI;
  toEmail?: string;
  aadTokenProviderFactory: AadTokenProviderFactory;

  msalClientId?: string;
  msalAuthority?: string; // https://login.microsoftonline.com/<tenantId>
  msalRedirectUri?: string;
}
