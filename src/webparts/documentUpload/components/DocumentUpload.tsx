import * as React from 'react';
import { useCallback, useRef, useState } from 'react';
import { SPHttpClient, type SPHttpClientResponse } from '@microsoft/sp-http';
import {
  DefaultButton,
  PrimaryButton,
  IconButton,
  Icon,
  MessageBar,
  MessageBarType,
  Spinner,
  SpinnerSize
} from '@fluentui/react';
import styles from './DocumentUpload.module.scss';
import type { IDocumentUploadProps } from './IDocumentUploadProps';

/** Only these file types may ever be sent to the document library. */
const ALLOWED_EXTENSIONS = ['.xlsx', '.pdf'];

interface ISelectedFile {
  id: string;
  file: File;
}

const getExtension = (fileName: string): string => {
  const lastDot = fileName.lastIndexOf('.');
  return lastDot === -1 ? '' : fileName.slice(lastDot).toLowerCase();
};

const isAllowedFile = (file: File): boolean => ALLOWED_EXTENSIONS.indexOf(getExtension(file.name)) !== -1;

const makeFileKey = (file: File): string => `${file.name}-${file.size}-${file.lastModified}`;

const formatFileSize = (bytes: number): string => {
  if (bytes < 1024) {
    return `${bytes} o`;
  }
  const kiloBytes = bytes / 1024;
  if (kiloBytes < 1024) {
    return `${Math.round(kiloBytes)} Ko`;
  }
  return `${(kiloBytes / 1024).toFixed(1)} Mo`;
};

const getFileIconName = (fileName: string): string => {
  switch (getExtension(fileName)) {
    case '.xlsx':
      return 'ExcelDocument';
    case '.pdf':
      return 'PDF';
    default:
      return 'Page';
  }
};

const DocumentUpload: React.FC<IDocumentUploadProps> = (props) => {
  const { libraryName, userDisplayName, webAbsoluteUrl, spHttpClient } = props;

  const [selectedFiles, setSelectedFiles] = useState<ISelectedFile[]>([]);
  const [isDragging, setIsDragging] = useState<boolean>(false);
  const [isSubmitting, setIsSubmitting] = useState<boolean>(false);
  const [errorMessage, setErrorMessage] = useState<string | undefined>(undefined);
  const [successMessage, setSuccessMessage] = useState<string | undefined>(undefined);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const dragDepth = useRef(0);

  const addFiles = useCallback((fileList: FileList | null): void => {
    if (!fileList || fileList.length === 0) {
      return;
    }

    const incoming = Array.from(fileList);
    const accepted = incoming.filter(isAllowedFile);
    const rejected = incoming.filter(file => !isAllowedFile(file));

    setSuccessMessage(undefined);
    setErrorMessage(
      rejected.length > 0
        ? `Format non pris en charge (seuls .xlsx et .pdf sont acceptés) : ${rejected.map(file => file.name).join(', ')}`
        : undefined
    );

    // Non-compliant files stop right here: they are never added to the
    // selection, so there is no code path that can later upload them.
    if (accepted.length === 0) {
      return;
    }

    setSelectedFiles(previous => {
      const existingKeys = new Set(previous.map(entry => makeFileKey(entry.file)));
      const additions = accepted
        .filter(file => !existingKeys.has(makeFileKey(file)))
        .map(file => ({ id: makeFileKey(file), file }));
      return [...previous, ...additions];
    });
  }, []);

  const handleFileInputChange = useCallback((event: React.ChangeEvent<HTMLInputElement>): void => {
    addFiles(event.target.files);
    event.target.value = '';
  }, [addFiles]);

  const handleDrop = useCallback((event: React.DragEvent<HTMLDivElement>): void => {
    event.preventDefault();
    dragDepth.current = 0;
    setIsDragging(false);
    addFiles(event.dataTransfer.files);
  }, [addFiles]);

  const handleDragOver = useCallback((event: React.DragEvent<HTMLDivElement>): void => {
    event.preventDefault();
  }, []);

  const handleDragEnter = useCallback((event: React.DragEvent<HTMLDivElement>): void => {
    event.preventDefault();
    dragDepth.current += 1;
    setIsDragging(true);
  }, []);

  const handleDragLeave = useCallback((event: React.DragEvent<HTMLDivElement>): void => {
    event.preventDefault();
    dragDepth.current = Math.max(0, dragDepth.current - 1);
    if (dragDepth.current === 0) {
      setIsDragging(false);
    }
  }, []);

  const removeFile = useCallback((id: string): void => {
    setSelectedFiles(previous => previous.filter(entry => entry.id !== id));
  }, []);

  const resetForm = useCallback((): void => {
    setSelectedFiles([]);
    setErrorMessage(undefined);
    setSuccessMessage(undefined);
  }, []);

  const getLibraryRootFolderUrl = async (): Promise<string> => {
    const endpoint = `${webAbsoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(libraryName)}')/rootFolder?$select=ServerRelativeUrl`;
    const response: SPHttpClientResponse = await spHttpClient.get(endpoint, SPHttpClient.configurations.v1, {
      headers: { Accept: 'application/json;odata=nometadata' }
    });

    if (!response.ok) {
      throw new Error(`Bibliothèque « ${libraryName} » introuvable sur ce site.`);
    }

    const body: { ServerRelativeUrl: string } = await response.json();
    return body.ServerRelativeUrl;
  };

  const uploadFile = async (folderServerRelativeUrl: string, file: File): Promise<void> => {
    const buffer = await file.arrayBuffer();
    const endpoint = `${webAbsoluteUrl}/_api/web/GetFolderByServerRelativeUrl('${encodeURIComponent(folderServerRelativeUrl)}')/Files/AddUsingPath(decodedurl='${encodeURIComponent(file.name)}',overwrite=false)`;

    const response: SPHttpClientResponse = await spHttpClient.post(endpoint, SPHttpClient.configurations.v1, {
      headers: {
        Accept: 'application/json;odata=nometadata',
        'Content-Type': 'application/octet-stream'
      },
      body: buffer
    });

    if (!response.ok) {
      throw new Error(`${file.name} : échec de l'envoi (code ${response.status}).`);
    }
  };

  const handleSubmit = async (): Promise<void> => {
    setErrorMessage(undefined);
    setSuccessMessage(undefined);

    // Defense in depth: re-filter right before the network call so a
    // non-compliant file can never reach the document library, even if the
    // in-memory selection were somehow tampered with between selection and submit.
    const compliantFiles = selectedFiles.filter(entry => isAllowedFile(entry.file));
    if (compliantFiles.length === 0) {
      setErrorMessage('Aucun fichier valide (.xlsx ou .pdf) à transmettre.');
      return;
    }

    setIsSubmitting(true);
    try {
      const folderUrl = await getLibraryRootFolderUrl();
      for (const entry of compliantFiles) {
        await uploadFile(folderUrl, entry.file);
      }
      setSelectedFiles([]);
      setSuccessMessage('Vos documents ont été transmis avec succès.');
    } catch (error) {
      setErrorMessage(error instanceof Error ? error.message : 'La transmission a échoué. Veuillez réessayer.');
    } finally {
      setIsSubmitting(false);
    }
  };

  const hasFiles = selectedFiles.length > 0;

  return (
    <section className={styles.documentUpload}>
      <h2 className={styles.title}>Transmettez vos documents</h2>
      <p className={styles.subtitle}>
        Transmettez de manière sécurisée les documents nécessaires au traitement de votre paie.
      </p>
      <p className={styles.submittedBy}>
        Connecté en tant que <strong>{userDisplayName}</strong>
      </p>

      {errorMessage && (
        <MessageBar
          messageBarType={MessageBarType.error}
          onDismiss={() => setErrorMessage(undefined)}
          className={styles.messageBar}
        >
          {errorMessage}
        </MessageBar>
      )}

      {successMessage && (
        <MessageBar
          messageBarType={MessageBarType.success}
          onDismiss={() => setSuccessMessage(undefined)}
          className={styles.messageBar}
        >
          {successMessage}
        </MessageBar>
      )}

      <div
        className={isDragging ? `${styles.dropzone} ${styles.dragging}` : styles.dropzone}
        onDrop={handleDrop}
        onDragOver={handleDragOver}
        onDragEnter={handleDragEnter}
        onDragLeave={handleDragLeave}
      >
        <Icon iconName="CloudUpload" className={styles.dropzoneIcon} />
        <strong>Glissez-déposez vos fichiers ici</strong>
        <span className={styles.dropzoneHint}>ou sélectionnez-les à partir de votre appareil.</span>
        <PrimaryButton
          text="Sélectionner des fichiers"
          onClick={() => fileInputRef.current?.click()}
          disabled={isSubmitting}
        />
        <input
          ref={fileInputRef}
          type="file"
          accept=".xlsx,.pdf"
          multiple
          hidden
          onChange={handleFileInputChange}
        />
      </div>

      {hasFiles && (
        <>
          <p className={styles.fileCount}>
            {selectedFiles.length} fichier{selectedFiles.length > 1 ? 's' : ''} sélectionné{selectedFiles.length > 1 ? 's' : ''}
          </p>
          <ul className={styles.fileList}>
            {selectedFiles.map(({ id, file }) => (
              <li key={id} className={styles.fileRow}>
                <Icon iconName={getFileIconName(file.name)} className={styles.fileIcon} />
                <div className={styles.fileInfo}>
                  <div className={styles.fileName}>{file.name}</div>
                  <div className={styles.fileSize}>{formatFileSize(file.size)}</div>
                </div>
                <IconButton
                  iconProps={{ iconName: 'Cancel' }}
                  ariaLabel={`Retirer ${file.name}`}
                  onClick={() => removeFile(id)}
                  disabled={isSubmitting}
                />
              </li>
            ))}
          </ul>
        </>
      )}

      <div className={styles.actions}>
        <DefaultButton text="Annuler" onClick={resetForm} disabled={isSubmitting || (!hasFiles && !errorMessage)} />
        <PrimaryButton onClick={() => { handleSubmit().catch(() => { /* errors are surfaced via errorMessage state */ }); }} disabled={!hasFiles || isSubmitting}>
          {isSubmitting
            ? <Spinner size={SpinnerSize.small} label="Envoi en cours..." labelPosition="right" />
            : 'Transmettre les documents'}
        </PrimaryButton>
      </div>

      <p className={styles.trustNote}>
        <Icon iconName="CompletedSolid" className={styles.trustIcon} />
        Vos documents sont transmis directement dans la bibliothèque sécurisée de ce site.
      </p>
    </section>
  );
};

export default DocumentUpload;
