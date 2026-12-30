import * as React from 'react';
import styles from './QucickAccess.module.scss';
import type { IQucickAccessProps } from './IQucickAccessProps';
import { Icon } from '@fluentui/react/lib/Icon';
import { spfi, SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';

interface ITileItem {
  Id: number;
  Title: string;
  IconName: string;
  LinkUrl?: string;
}

interface IQucickAccessState {
  tiles: ITileItem[];
  loading: boolean;
  error: string;
}

export default class QucickAccess extends React.Component<IQucickAccessProps, IQucickAccessState> {
  constructor(props: IQucickAccessProps) {
    super(props);
    this.state = {
      tiles: [],
      loading: true,
      error: ''
    };
  }

  public componentDidMount(): void {
    void this._loadTiles();
  }

  public componentDidUpdate(prevProps: IQucickAccessProps): void {
    if (prevProps.listName !== this.props.listName) {
      this.setState({ loading: true, error: '' });
      void this._loadTiles();
    }
  }

  private _loadTiles = async (): Promise<void> => {
    try {
      const sp = spfi().using(SPFx(this.props.context));
      const items: ITileItem[] = await sp.web.lists
        .getByTitle(this.props.listName)
        .items.select('Id', 'Title', 'IconName', 'LinkUrl')();

      this.setState({ tiles: items, loading: false });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      this.setState({ error: message, loading: false });
    }
  };

  public render(): React.ReactElement<IQucickAccessProps> {
    const { tiles, loading, error } = this.state;

    if (loading) {
      return <div className={styles.state}>Loading tiles...</div>;
    }

    if (error) {
      return <div className={styles.state}>Error loading tiles: {error}</div>;
    }

    return (
      <section className={styles.qucickAccess}>
        <div className={styles.header}>
          <h3 className={styles.title}>Quick Access</h3>
        </div>
        <div className={styles.tileGrid}>
          {tiles.map((tile) => {
            const content = (
              <>
                <span className={styles.tileIconWrap}>
                  <Icon iconName={tile.IconName} className={styles.tileIcon} />
                </span>
                <span className={styles.tileLabel}>{tile.Title}</span>
              </>
            );

            return tile.LinkUrl ? (
              <a
                href={tile.LinkUrl}
                target="_blank"
                rel="noreferrer"
                className={styles.tile}
                key={tile.Id}
              >
                {content}
              </a>
            ) : (
              <div className={styles.tile} key={tile.Id}>
                {content}
              </div>
            );
          })}
        </div>
      </section>
    );
  }
}