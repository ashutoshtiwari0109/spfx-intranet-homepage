import * as React from 'react';
import styles from './MyTasks.module.scss';
import type { IMyTasksProps } from './IMyTasksProps';
import { spfi, SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';

interface ITaskItem {
  Id: number;
  Title: string;
  DueDate: string;
  Priority: string;
}

interface IMyTasksState {
  tasks: ITaskItem[];
  loading: boolean;
  error: string;
}

export default class MyTasks extends React.Component<IMyTasksProps, IMyTasksState> {
  constructor(props: IMyTasksProps) {
    super(props);
    this.state = {
      tasks: [],
      loading: true,
      error: ''
    };
  }

  public componentDidMount(): void {
    void this._loadTasks();
  }

  public componentDidUpdate(prevProps: IMyTasksProps): void {
    if (prevProps.listName !== this.props.listName) {
      this.setState({ loading: true, error: '' });
        void this._loadTasks();
    }
  }

  private _loadTasks = async (): Promise<void> => {
    try {
      const sp = spfi().using(SPFx(this.props.context));
      const items: ITaskItem[] = await sp.web.lists
        .getByTitle(this.props.listName)
        .items.select('Id', 'Title', 'DueDate', 'Priority')();

      this.setState({ tasks: items, loading: false });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      this.setState({ error: message, loading: false });
    }
  };

  private _priorityClass(priority: string): string {
    if (priority === 'High') return styles.high;
    if (priority === 'Medium') return styles.medium;
    return styles.low;
  }

  private _dueText(dueDate: string): { text: string; overdue: boolean } {
    if (!dueDate) return { text: 'No due date', overdue: false };
    const startOfDay = (d: Date): number => new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
    const days = Math.round((startOfDay(new Date(dueDate)) - startOfDay(new Date())) / 86400000);
    if (days < 0) return { text: `Overdue by ${-days} day${days === -1 ? '' : 's'}`, overdue: true };
    if (days === 0) return { text: 'Due today', overdue: false };
    return { text: `Due in ${days} day${days === 1 ? '' : 's'}`, overdue: false };
  }

  public render(): React.ReactElement<IMyTasksProps> {
    const { tasks, loading, error } = this.state;

    if (loading) {
      return <div className={styles.state}>Loading tasks...</div>;
    }

    if (error) {
      return <div className={styles.state}>Error loading tasks: {error}</div>;
    }

    return (
      <section className={styles.myTasks}>
        <div className={styles.header}>
          <h3 className={styles.title}>My Tasks</h3>
        </div>
        {tasks.length === 0 ? (
          <div className={styles.empty}>No tasks to show.</div>
        ) : (
          <ul className={styles.taskList}>
            {tasks.map((task) => {
              const due = this._dueText(task.DueDate);
              return (
                <li key={task.Id} className={styles.taskItem}>
                  <span className={styles.checkCircle} aria-hidden="true" />
                  <span className={styles.taskText}>
                    <span className={styles.taskName}>{task.Title}</span>
                    <span className={`${styles.dueDate} ${due.overdue ? styles.overdue : ''}`}>{due.text}</span>
                  </span>
                  <span className={this._priorityClass(task.Priority)}>{task.Priority}</span>
                </li>
              );
            })}
          </ul>
        )}
      </section>
    );
  }
}