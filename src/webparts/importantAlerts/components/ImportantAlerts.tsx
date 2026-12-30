import * as React from 'react';
import styles from './ImportantAlerts.module.scss';
import type { IImportantAlertsProps } from './IImportantAlertsProps';
import { Icon } from '@fluentui/react/lib/Icon';
import { spfi, SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';

interface IAlertItem {
  Id: number;
  Title: string;
  AlertType: string;
  Description: string;
  ExpiryDate: string;
}

interface IImportantAlertsState {
  alerts: IAlertItem[];
  loading: boolean;
  error: string;
}

export default class ImportantAlerts extends React.Component<IImportantAlertsProps, IImportantAlertsState> {
  constructor(props: IImportantAlertsProps) {
    super(props);
    this.state = {
      alerts: [],
      loading: true,
      error: ''
    };
  }

  public componentDidMount(): void {
    void this._loadAlerts();
  }

  public componentDidUpdate(prevProps: IImportantAlertsProps): void {
    if (prevProps.listName !== this.props.listName) {
      this.setState({ loading: true, error: '' });
      void this._loadAlerts();
    }
  }

  private _loadAlerts = async (): Promise<void> => {
    try {
      const sp = spfi().using(SPFx(this.props.context));
      const items: IAlertItem[] = await sp.web.lists
        .getByTitle(this.props.listName)
        .items.select('Id', 'Title', 'AlertType', 'Description', 'ExpiryDate')();

      // Filter out alerts whose ExpiryDate has already passed
      const now = new Date();
      const activeAlerts = items.filter((alert) => {
        if (!alert.ExpiryDate) {
          return true; // no expiry set — always show
        }
        return new Date(alert.ExpiryDate) >= now;
      });

      this.setState({ alerts: activeAlerts, loading: false });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      this.setState({ error: message, loading: false });
    }
  };

  private _typeClass(alertType: string): string {
    if (alertType === 'Critical') return styles.critical;
    if (alertType === 'Warning') return styles.warning;
    return '';
  }

  private _typeIcon(alertType: string): string {
    if (alertType === 'Critical') return 'ErrorBadge';
    if (alertType === 'Warning') return 'Warning';
    return 'Info';
  }

  public render(): React.ReactElement<IImportantAlertsProps> {
    const { alerts, loading, error } = this.state;

    if (loading) {
      return <div className={styles.state}>Loading alerts...</div>;
    }

    if (error) {
      return <div className={styles.state}>Error loading alerts: {error}</div>;
    }

    if (alerts.length === 0) {
      return <div className={styles.state}>No active alerts.</div>;
    }

    return (
      <section className={styles.importantAlerts}>
        <h3 className={styles.title}>Important Alerts</h3>
        <div className={styles.alertList}>
          {alerts.map((alert) => (
            <div className={`${styles.alertCard} ${this._typeClass(alert.AlertType)}`} key={alert.Id}>
              <Icon iconName={this._typeIcon(alert.AlertType)} className={styles.alertIcon} />
              <div className={styles.alertBody}>
                <div className={styles.alertHeader}>
                  <span className={styles.alertTypeBadge}>{alert.AlertType}</span>
                  <span className={styles.alertTitle}>{alert.Title}</span>
                </div>
                <p className={styles.alertDescription}>{alert.Description}</p>
              </div>
            </div>
          ))}
        </div>
      </section>
    );
  }
}