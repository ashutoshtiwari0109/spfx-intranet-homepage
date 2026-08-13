import * as React from 'react';
import styles from './SiteAccessAuditor.module.scss';
import type { ISiteAccessAuditorProps } from './ISiteAccessAuditorProps';
import { spfi, SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/security';

interface IAccessRow {
  id: number;
  name: string;
  type: string; // 'Group' or 'User'
  permission: string;
}

interface ISiteAccessAuditorState {
  rows: IAccessRow[];
  loading: boolean;
  error: string;
}

// Hide internal/system SharePoint groups that aren't relevant for a real access review
const HIDDEN_GROUP_KEYWORDS = ['Limited Access', 'OrgLinks', 'Style Resource Readers', 'Excel Services Viewers'];

export default class SiteAccessAuditor extends React.Component<ISiteAccessAuditorProps, ISiteAccessAuditorState> {
  constructor(props: ISiteAccessAuditorProps) {
    super(props);
    this.state = {
      rows: [],
      loading: true,
      error: ''
    };
  }

  public componentDidMount(): void {
    this._loadAccess();
  }

  private _loadAccess = async (): Promise<void> => {
    try {
      const sp = spfi().using(SPFx(this.props.context));

      const assignments = await sp.web.roleAssignments
        .expand('Member', 'RoleDefinitionBindings')();

      const rows: IAccessRow[] = [];

      assignments.forEach((assignment: any) => {
        const member = assignment.Member;
        const bindings = assignment.RoleDefinitionBindings || [];

        // PrincipalType: 1 = User, 8 = SharePoint Group
        const type = member.PrincipalType === 8 ? 'Group' : 'User';
        const name = member.Title || member.LoginName;

        const isHidden = HIDDEN_GROUP_KEYWORDS.some((keyword) => name.indexOf(keyword) !== -1);
        if (isHidden) {
          return;
        }

        const permissionNames = bindings
          .filter((binding: any) => binding.Hidden === false)
          .map((binding: any) => binding.Name)
          .join(', ');

        if (!permissionNames) {
          return;
        }

        rows.push({
          id: assignment.PrincipalId,
          name,
          type,
          permission: permissionNames
        });
      });

      this.setState({ rows, loading: false });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      this.setState({ error: message, loading: false });
    }
  };

  private _permissionClass(permission: string): string {
    if (permission.indexOf('Full Control') !== -1) return styles.fullControl;
    if (permission.indexOf('Edit') !== -1) return styles.edit;
    return styles.read;
  }

  public render(): React.ReactElement<ISiteAccessAuditorProps> {
    const { rows, loading, error } = this.state;

    if (loading) {
      return <div className={styles.siteAccessAuditor}>Loading site access...</div>;
    }

    if (error) {
      return <div className={styles.siteAccessAuditor}>Error loading access: {error}</div>;
    }

    return (
      <section className={styles.siteAccessAuditor}>
        <h3 className={styles.title}>Site Access Auditor</h3>
        <table className={styles.accessTable}>
          <thead>
            <tr>
              <th>Name</th>
              <th>Type</th>
              <th>Permission Level</th>
            </tr>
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
      </section>
    );
  }
}