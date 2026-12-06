import type { SPHttpClient } from '@microsoft/sp-http';

export interface IDocumentUploadProps {
  /** Title of the document library on the current site that receives submissions. */
  libraryName: string;
  /** Display name of the signed-in user, shown for transparency on who is submitting. */
  userDisplayName: string;
  /** Absolute URL of the site hosting the web part. */
  webAbsoluteUrl: string;
  spHttpClient: SPHttpClient;
}
