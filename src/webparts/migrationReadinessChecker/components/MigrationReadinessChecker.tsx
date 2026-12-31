import * as React from 'react';
import styles from './MigrationReadinessChecker.module.scss';
import type { IMigrationReadinessCheckerProps } from './IMigrationReadinessCheckerProps';
import { checkFile, IIssue } from './migrationChecks';
import { spfi, SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';

interface ILibraryItem {
  Id: number;
  FileLeafRef: string;
  FileRef: string;
  FileSystemObjectType: number;
  File?: { Length: string };
}

interface IFileResult {
  id: number;
  name: string;
  path: string;
  issues: IIssue[];
}

interface IMigrationReadinessCheckerState {
  libraryName: string;
  scanning: boolean;
  scanned: boolean;
  scannedLibrary: string;
  filesScanned: number;
  results: IFileResult[];
  error: string;
}

export default class MigrationReadinessChecker extends React.Component<IMigrationReadinessCheckerProps, IMigrationReadinessCheckerState> {
  constructor(props: IMigrationReadinessCheckerProps) {
    super(props);
    this.state = {
      libraryName: '',
      scanning: false,
      scanned: false,
      scannedLibrary: '',
      filesScanned: 0,
      results: [],
      error: ''
    };
  }

  private _scanLibrary = async (): Promise<void> => {
    const libraryName = this.state.libraryName.trim();
    if (!libraryName) {
      this.setState({ error: 'Enter a library name to scan.', scanned: false });
      return;
    }

    this.setState({ scanning: true, scanned: false, error: '', results: [] });

    try {
      const sp = spfi().using(SPFx(this.props.context));
      // Page through the library so lists over the 5000-item view threshold still load
      const pager = sp.web.lists
        .getByTitle(libraryName)
        .items.select('Id', 'FileLeafRef', 'FileRef', 'FileSystemObjectType', 'File/Length')
        .expand('File')
        .top(5000)[Symbol.asyncIterator]();
      const items: ILibraryItem[] = [];
      let page = await pager.next();
      while (!page.done) {
        items.push(...(page.value as ILibraryItem[]));
        page = await pager.next();
      }

      // Folders are list items too, but only files migrate with size/name rules
      const files = items.filter((item) => item.FileSystemObjectType === 0);
      const results: IFileResult[] = [];

      files.forEach((item) => {
        const issues = checkFile(
          { name: item.FileLeafRef, path: item.FileRef, sizeBytes: Number(item.File?.Length ?? 0) },
          this.props.policyLimitGb
        );
        if (issues.length > 0) {
          results.push({ id: item.Id, name: item.FileLeafRef, path: item.FileRef, issues });
        }
      });

      this.setState({
        scanning: false,
        scanned: true,
        scannedLibrary: libraryName,
        filesScanned: files.length,
        results
      });
    } catch (err) {
      const status = (err as { status?: number }).status;
      const message = err instanceof Error ? err.message : String(err);
      const notFound = status === 404 || /does not exist/i.test(message);
      this.setState({
        scanning: false,
        error: notFound
          ? `Library "${libraryName}" was not found on this site. Check the name and try again.`
          : `Scan failed: ${message}`
      });
    }
  };

  private _onKeyDown = (e: React.KeyboardEvent<HTMLInputElement>): void => {
    if (e.key === 'Enter' && !this.state.scanning) {
      void this._scanLibrary();
    }
  };

  private _renderResults(): React.ReactNode {
    const { results, filesScanned, scannedLibrary } = this.state;
    const issueCount = results.reduce((sum, file) => sum + file.issues.length, 0);

    return (
      <>
        <p className={styles.summary}>
          <strong>{filesScanned}</strong> {filesScanned === 1 ? 'file' : 'files'} scanned in {scannedLibrary},{' '}
          <strong>{issueCount}</strong> {issueCount === 1 ? 'issue' : 'issues'} found
          {results.length > 0 && <> in {results.length} {results.length === 1 ? 'file' : 'files'}</>}
        </p>

        {results.length === 0 ? (
          <div className={styles.success}>No issues found - ready to migrate</div>
        ) : (
          <table className={styles.table}>
            <thead>
              <tr>
                <th>File name</th>
                <th>Issue</th>
                <th>Suggested fix</th>
              </tr>
            </thead>
            <tbody>
              {results.map((file) =>
                file.issues.map((issue, index) => (
                  <tr
                    key={`${file.id}-${index}`}
                    className={index === 0 ? styles.firstIssueRow : undefined}
                  >
                    {index === 0 && (
                      <td rowSpan={file.issues.length} className={styles.fileCell}>
                        <div className={styles.fileName} title={file.name}>{file.name}</div>
                        <div className={styles.filePath} title={file.path}>{file.path}</div>
                      </td>
                    )}
                    <td>
                      <span className={`${styles.badge} ${issue.severity === 'blocker' ? styles.blocker : styles.warning}`}>
                        {issue.severity === 'blocker' ? 'Blocker' : 'Fixable'}
                      </span>
                      <span className={styles.issueText}>{issue.message}</span>
                    </td>
                    <td className={styles.fixText}>{issue.fix}</td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        )}
      </>
    );
  }

  public render(): React.ReactElement<IMigrationReadinessCheckerProps> {
    const { libraryName, scanning, scanned, error } = this.state;

    return (
      <section className={styles.migrationReadinessChecker}>
        <h3 className={styles.title}>Migration Readiness Checker</h3>
        <div className={styles.searchRow}>
          <input
            className={styles.input}
            type="text"
            placeholder="Document library name (e.g. Documents)"
            value={libraryName}
            onChange={(e) => this.setState({ libraryName: e.target.value })}
            onKeyDown={this._onKeyDown}
          />
          <button className={styles.button} onClick={() => { void this._scanLibrary(); }} disabled={scanning}>
            {scanning ? 'Scanning...' : 'Scan'}
          </button>
        </div>

        {scanning && <div className={styles.state}>Scanning library...</div>}
        {error && <div className={styles.error}>{error}</div>}
        {scanned && !error && this._renderResults()}
      </section>
    );
  }
}
