import * as React from 'react';
import styles from './SiteAccessAuditor.module.scss';
import type { ISiteAccessAuditorProps } from './ISiteAccessAuditorProps';
import { spfi, SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/security';
import '@pnp/sp/site-groups';
import '@pnp/sp/site-users';
import '@pnp/sp/lists';
import '@pnp/sp/folders';
import '@pnp/sp/items';

interface IAccessRow {
  id: number;
  name: string;
  type: string;
  permission: string;
}

interface IGroupMember {
  id: number;
  name: string;
  email: string;
}

interface IGroupInfo {
  groupId: number;
  groupName: string;
  permission: string;
  members: IGroupMember[];
}

interface IUniquePermissionList {
  listTitle: string;
  rows: IAccessRow[];
  expanded: boolean;
}

interface ISharedFile {
  fileName: string;
  sharedWith: { name: string; type: string; permission: string }[];
}

interface ISiteAccessAuditorState {
  rows: IAccessRow[];
  groupDetails: IGroupInfo[];
  uniquePermissionLists: IUniquePermissionList[];
  loading: boolean;
  loadingUnique: boolean;
  error: string;
  searchTerm: string;
  searchResult: { name: string; accessVia: { groupName: string; permission: string }[] } | null;
  searchNotFound: boolean;
  libraryNameInput: string;
  sharedFiles: ISharedFile[];
  scanningLibrary: boolean;
  scanError: string;
}

const HIDDEN_GROUP_KEYWORDS = ['Limited Access', 'OrgLinks', 'Style Resource Readers', 'Excel Services Viewers'];

export default class SiteAccessAuditor extends React.Component<ISiteAccessAuditorProps, ISiteAccessAuditorState> {
  constructor(props: ISiteAccessAuditorProps) {
    super(props);
    this.state = {
      rows: [],
      groupDetails: [],
      uniquePermissionLists: [],
      loading: true,
      loadingUnique: true,
      error: '',
      searchTerm: '',
      searchResult: null,
      searchNotFound: false,
      libraryNameInput: '',
      sharedFiles: [],
      scanningLibrary: false,
      scanError: ''
    };
  }

  public componentDidMount(): void {
    void this._loadAccess();
    void this._loadUniquePermissionLists();
  }

  private _buildRowsFromAssignments = async (
    assignments: any[],
    sp: ReturnType<typeof spfi>,
    collectGroupDetails: boolean
  ): Promise<{ rows: IAccessRow[]; groupDetails: IGroupInfo[] }> => {
    const rows: IAccessRow[] = [];
    const groupDetails: IGroupInfo[] = [];

    for (const assignment of assignments) {
      const member = assignment.Member;
      const bindings = assignment.RoleDefinitionBindings || [];

      const type = member.PrincipalType === 8 ? 'Group' : 'User';
      const name = member.Title || member.LoginName;

      const isHidden = HIDDEN_GROUP_KEYWORDS.some((keyword) => name.indexOf(keyword) !== -1);
      if (isHidden) {
        continue;
      }

      const permissionNames = bindings
        .filter((binding: any) => binding.Hidden === false)
        .map((binding: any) => binding.Name)
        .join(', ');

      if (!permissionNames) {
        continue;
      }

      rows.push({
        id: assignment.PrincipalId,
        name,
        type,
        permission: permissionNames
      });

      if (collectGroupDetails && type === 'Group') {
        try {
          const groupUsers = await sp.web.siteGroups.getById(assignment.PrincipalId).users();
          const members: IGroupMember[] = groupUsers
            .filter((u: any) => u.PrincipalType === 1)
            .map((u: any) => ({ id: u.Id, name: u.Title, email: u.Email }));

          groupDetails.push({
            groupId: assignment.PrincipalId,
            groupName: name,
            permission: permissionNames,
            members
          });
        } catch {
          // skip groups we can't expand
        }
      }
    }

    return { rows, groupDetails };
  };

  private _loadAccess = async (): Promise<void> => {
    try {
      const sp = spfi().using(SPFx(this.props.context));
      const assignments = await sp.web.roleAssignments.expand('Member', 'RoleDefinitionBindings')();
      const { rows, groupDetails } = await this._buildRowsFromAssignments(assignments as any[], sp, true);
      this.setState({ rows, groupDetails, loading: false });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      this.setState({ error: message, loading: false });
    }
  };

  private _loadUniquePermissionLists = async (): Promise<void> => {
    try {
      const sp = spfi().using(SPFx(this.props.context));

      const lists = await sp.web.lists
        .select('Title', 'HasUniqueRoleAssignments', 'Hidden')();

      const uniqueLists = (lists as any[]).filter(
        (l) => l.HasUniqueRoleAssignments === true && l.Hidden === false
      );

      const result: IUniquePermissionList[] = [];

      for (const list of uniqueLists) {
        try {
          const assignments = await sp.web.lists
            .getByTitle(list.Title)
            .roleAssignments.expand('Member', 'RoleDefinitionBindings')();

          const { rows } = await this._buildRowsFromAssignments(assignments as any[], sp, false);

          if (rows.length > 0) {
            result.push({ listTitle: list.Title, rows, expanded: false });
          }
        } catch {
          // skip lists we can't read role assignments for
        }
      }

      this.setState({ uniquePermissionLists: result, loadingUnique: false });
    } catch {
      this.setState({ loadingUnique: false });
    }
  };

  private _scanLibraryForSharedFiles = async (): Promise<void> => {
    const libraryName = this.state.libraryNameInput.trim();
    if (!libraryName) {
      return;
    }

    this.setState({ scanningLibrary: true, scanError: '', sharedFiles: [] });

    try {
      const sp = spfi().using(SPFx(this.props.context));

      const items = await sp.web.lists
        .getByTitle(libraryName)
        .items.select('Id', 'FileLeafRef', 'HasUniqueRoleAssignments')
        .top(50)();

      const uniqueItems = (items as any[]).filter((i) => i.HasUniqueRoleAssignments === true);

      const sharedFiles: ISharedFile[] = [];

      for (const item of uniqueItems) {
        try {
          const assignments = await sp.web.lists
            .getByTitle(libraryName)
            .items.getById(item.Id)
            .roleAssignments.expand('Member', 'RoleDefinitionBindings')();

          const sharedWith: { name: string; type: string; permission: string }[] = [];

          (assignments as any[]).forEach((assignment) => {
            const member = assignment.Member;
            const bindings = assignment.RoleDefinitionBindings || [];
            const permissionNames = bindings
              .filter((b: any) => b.Hidden === false)
              .map((b: any) => b.Name)
              .join(', ');

            if (!permissionNames) {
              return;
            }

            sharedWith.push({
              name: member.Title || member.LoginName,
              type: member.PrincipalType === 8 ? 'Group' : 'User',
              permission: permissionNames
            });
          });

          if (sharedWith.length > 0) {
            sharedFiles.push({ fileName: item.FileLeafRef, sharedWith });
          }
        } catch {
          // skip items we can't read
        }
      }

      this.setState({ sharedFiles, scanningLibrary: false });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      this.setState({ scanError: message, scanningLibrary: false });
    }
  };

  private _toggleListExpand = (index: number): void => {
    const updated = [...this.state.uniquePermissionLists];
    updated[index].expanded = !updated[index].expanded;
    this.setState({ uniquePermissionLists: updated });
  };

  private _permissionClass(permission: string): string {
    if (permission.indexOf('Full Control') !== -1) return styles.fullControl;
    if (permission.indexOf('Edit') !== -1) return styles.edit;
    return styles.read;
  }

  private _onSearch = (): void => {
    const term = this.state.searchTerm.trim().toLowerCase();
    if (!term) {
      return;
    }

    const accessVia: { groupName: string; permission: string }[] = [];
    let matchedName = '';

    this.state.groupDetails.forEach((group) => {
      group.members.forEach((member) => {
        const nameMatch = member.name && member.name.toLowerCase().indexOf(term) !== -1;
        const emailMatch = member.email && member.email.toLowerCase().indexOf(term) !== -1;

        if (nameMatch || emailMatch) {
          matchedName = member.name;
          accessVia.push({ groupName: group.groupName, permission: group.permission });
        }
      });
    });

    this.state.sharedFiles.forEach((file) => {
      file.sharedWith.forEach((entry) => {
        if (entry.name.toLowerCase().indexOf(term) !== -1) {
          matchedName = entry.name;
          accessVia.push({ groupName: `File: ${file.fileName}`, permission: entry.permission });
        }
      });
    });

    if (accessVia.length === 0) {
      this.setState({ searchResult: null, searchNotFound: true });
    } else {
      this.setState({ searchResult: { name: matchedName, accessVia }, searchNotFound: false });
    }
  };

  public render(): React.ReactElement<ISiteAccessAuditorProps> {
    const {
      rows, loading, error, searchTerm, searchResult, searchNotFound,
      uniquePermissionLists, loadingUnique
    } = this.state;

    if (loading) {
      return <div className={styles.siteAccessAuditor}>Loading site access...</div>;
    }

    if (error) {
      return <div className={styles.siteAccessAuditor}>Error loading access: {error}</div>;
    }

    return (
      <section className={styles.siteAccessAuditor}>
        <h3 className={styles.title}>Site Access Auditor</h3>

        <div className={styles.searchBox}>
          <input
            type="text"
            placeholder="Search by name or email..."
            value={searchTerm}
            onChange={(e) => this.setState({ searchTerm: e.target.value })}
            onKeyPress={(e) => { if (e.key === 'Enter') this._onSearch(); }}
            className={styles.searchInput}
          />
          <button onClick={this._onSearch} className={styles.searchButton}>Check Access</button>
        </div>

        {searchResult && (
          <div className={styles.searchResultBox}>
            <strong>{searchResult.name}</strong> has access via:
            <ul>
              {searchResult.accessVia.map((entry, idx) => (
                <li key={idx}>
                  <span className={`${styles.permissionBadge} ${this._permissionClass(entry.permission)}`}>
                    {entry.permission}
                  </span>{' '}
                  (via <em>{entry.groupName}</em>)
                </li>
              ))}
            </ul>
          </div>
        )}

        {searchNotFound && (
          <div className={styles.searchResultBox}>No access found for this user on this site.</div>
        )}

        <h4 className={styles.subTitle}>All Groups & Permissions (Site-Level)</h4>
        <table className={styles.accessTable}>
          <thead>
            <tr><th>Name</th><th>Type</th><th>Permission Level</th></tr>
          </thead>
          <tbody>
            {rows.map((row) => (
              <tr key={row.id}>
                <td>{row.name}</td>
                <td>{row.type}</td>
                <td>
                  <span className={`${styles.permissionBadge} ${this._permissionClass(row.permission)}`}>
                    {row.permission}
                  </span>
                </td>
              </tr>
            ))}
          </tbody>
        </table>

        <h4 className={styles.subTitle}>Lists/Libraries with Unique Permissions</h4>
        {loadingUnique ? (
          <div>Checking for unique permissions...</div>
        ) : uniquePermissionLists.length === 0 ? (
          <div className={styles.searchResultBox}>No lists or libraries with unique permissions found.</div>
        ) : (
          uniquePermissionLists.map((list, index) => (
            <div key={list.listTitle} className={styles.uniqueListCard}>
              <div
                className={styles.uniqueListHeader}
                onClick={() => this._toggleListExpand(index)}
              >
                <span className={styles.warningIcon}>⚠</span>
                <strong>{list.listTitle}</strong>
                <span className={styles.expandArrow}>{list.expanded ? '▲' : '▼'}</span>
              </div>
              {list.expanded && (
                <table className={styles.accessTable}>
                  <thead>
                    <tr><th>Name</th><th>Type</th><th>Permission Level</th></tr>
                  </thead>
                  <tbody>
                    {list.rows.map((row) => (
                      <tr key={row.id}>
                        <td>{row.name}</td>
                        <td>{row.type}</td>
                        <td>
                          <span className={`${styles.permissionBadge} ${this._permissionClass(row.permission)}`}>
                            {row.permission}
                          </span>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
          ))
        )}

        <h4 className={styles.subTitle}>Check Individually Shared Files</h4>
        <div className={styles.searchBox}>
          <input
            type="text"
            placeholder="Library or list name (e.g. Documents)"
            value={this.state.libraryNameInput}
            onChange={(e) => this.setState({ libraryNameInput: e.target.value })}
            className={styles.searchInput}
          />
          <button onClick={this._scanLibraryForSharedFiles} className={styles.searchButton}>
            Scan
          </button>
        </div>

        {this.state.scanningLibrary && <div>Scanning library...</div>}
        {this.state.scanError && (
          <div className={styles.searchResultBox}>Error: {this.state.scanError}</div>
        )}
        {!this.state.scanningLibrary && this.state.sharedFiles.length > 0 && (
          this.state.sharedFiles.map((file) => (
            <div key={file.fileName} className={styles.uniqueListCard}>
              <div className={styles.uniqueListHeader}>
                <span className={styles.warningIcon}>📄</span>
                <strong>{file.fileName}</strong>
              </div>
              <table className={styles.accessTable}>
                <thead>
                  <tr><th>Shared With</th><th>Type</th><th>Permission</th></tr>
                </thead>
                <tbody>
                  {file.sharedWith.map((entry, idx) => (
                    <tr key={idx}>
                      <td>{entry.name}</td>
                      <td>{entry.type}</td>
                      <td>
                        <span className={`${styles.permissionBadge} ${this._permissionClass(entry.permission)}`}>
                          {entry.permission}
                        </span>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          ))
        )}
      </section>
    );
  }
}