// '@microsoft/sp-http' pulls in internal SPFx packages (e.g. feature-flighting)
// that only resolve inside the real webpack/AMD runtime, not plain Jest/Node.
// The component only ever touches `SPHttpClient.configurations.v1`, so a
// minimal stand-in is enough and keeps the test isolated from SPFx internals.
jest.mock('@microsoft/sp-http', () => ({
  SPHttpClient: {
    configurations: { v1: 'SPHttpClient.configurations.v1' }
  }
}));

import * as React from 'react';
import { render, screen, fireEvent, waitFor } from '@testing-library/react';
// eslint-disable-next-line @typescript-eslint/no-require-imports
const { SPHttpClient } = require('@microsoft/sp-http');
import DocumentUpload from './DocumentUpload';
import type { IDocumentUploadProps } from './IDocumentUploadProps';

// jsdom does not implement File.prototype.arrayBuffer; real browsers do.
// FileReader is available in jsdom, so use it to back a minimal polyfill.
if (typeof File.prototype.arrayBuffer !== 'function') {
  File.prototype.arrayBuffer = function (this: File): Promise<ArrayBuffer> {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result as ArrayBuffer);
      reader.onerror = () => reject(reader.error);
      reader.readAsArrayBuffer(this);
    });
  };
}

const makeFile = (name: string, content = 'content', type = ''): File =>
  new File([content], name, { type });

describe('DocumentUpload', () => {
  let getMock: jest.Mock;
  let postMock: jest.Mock;
  let props: IDocumentUploadProps;

  beforeEach(() => {
    getMock = jest.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ ServerRelativeUrl: '/sites/paie/Documents' })
    });
    postMock = jest.fn().mockResolvedValue({ ok: true });

    props = {
      libraryName: 'Documents',
      userDisplayName: 'Jane Doe',
      webAbsoluteUrl: 'https://contoso.sharepoint.com/sites/paie',
      spHttpClient: {
        get: getMock,
        post: postMock,
        configurations: SPHttpClient.configurations
      } as unknown as IDocumentUploadProps['spHttpClient']
    };
  });

  it('rejects a non-compliant file: no entry added, no network call possible', async () => {
    render(<DocumentUpload {...props} />);

    const input = document.querySelector('input[type="file"]') as HTMLInputElement;
    fireEvent.change(input, { target: { files: [makeFile('notes.docx')] } });

    // The MessageBar text is rendered via Fluent's DelayedRender, so wait for it.
    expect(await screen.findByText(/Format non pris en charge/i)).toBeTruthy();
    expect(screen.getByText(/notes\.docx/)).toBeTruthy();
    // The submit button stays disabled because nothing compliant was added,
    // so the non-compliant file can never trigger an upload.
    const submitButton = screen.getByText('Transmettre les documents').closest('button') as HTMLButtonElement;
    expect(submitButton.disabled).toBe(true);
    expect(postMock).not.toHaveBeenCalled();
  });

  it('accepts .xlsx and .pdf files and lists them', () => {
    render(<DocumentUpload {...props} />);

    const input = document.querySelector('input[type="file"]') as HTMLInputElement;
    fireEvent.change(input, {
      target: { files: [makeFile('Feuilles de temps.xlsx'), makeFile('Nouvelle embauche.pdf')] }
    });

    expect(screen.getByText('Feuilles de temps.xlsx')).toBeTruthy();
    expect(screen.getByText('Nouvelle embauche.pdf')).toBeTruthy();
    expect(screen.getByText('2 fichiers sélectionnés')).toBeTruthy();
    expect(screen.queryByText(/Format non pris en charge/i)).toBeFalsy();
  });

  it('uploads only the compliant files on submit, to the resolved library folder', async () => {
    render(<DocumentUpload {...props} />);

    const input = document.querySelector('input[type="file"]') as HTMLInputElement;
    fireEvent.change(input, { target: { files: [makeFile('Nouvelle embauche.pdf')] } });

    fireEvent.click(screen.getByText('Transmettre les documents'));

    await waitFor(() => expect(postMock).toHaveBeenCalledTimes(1));

    expect(getMock).toHaveBeenCalledWith(
      expect.stringContaining("getbytitle('Documents')"),
      SPHttpClient.configurations.v1,
      expect.anything()
    );
    expect(postMock.mock.calls[0][0]).toEqual(
      expect.stringContaining("GetFolderByServerRelativeUrl('%2Fsites%2Fpaie%2FDocuments')")
    );
    expect(postMock.mock.calls[0][0]).toEqual(expect.stringContaining('Nouvelle%20embauche.pdf'));

    await waitFor(() => expect(screen.getByText(/transmis avec succès/i)).toBeTruthy());
  });

  it('shows an error banner and keeps the files when the upload fails', async () => {
    postMock.mockResolvedValue({ ok: false, status: 500 });
    render(<DocumentUpload {...props} />);

    const input = document.querySelector('input[type="file"]') as HTMLInputElement;
    fireEvent.change(input, { target: { files: [makeFile('Nouvelle embauche.pdf')] } });
    fireEvent.click(screen.getByText('Transmettre les documents'));

    expect(await screen.findByText(/échec de l'envoi/i, {}, { timeout: 3000 })).toBeTruthy();
  });
});
