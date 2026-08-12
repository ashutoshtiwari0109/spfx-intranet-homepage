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
    this._loadTasks();
  }

  public componentDidUpdate(prevProps: IMyTasksProps): void {
    if (prevProps.listName !== this.props.listName) {
      this.setState({ loading: true, error: '' });
        this._loadTasks();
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

  public render(): React.ReactElement<IMyTasksProps> {
    const { tasks, loading, error } = this.state;
    console.log('Current listName prop:', this.props.listName);

    if (loading) {
      return <div className={styles.myTasks}>Loading tasks...</div>;
    }

    if (error) {
      return <div className={styles.myTasks}>Error loading tasks: {error}</div>;
    }

    return (
      <section className={styles.myTasks}>
        <h3 className={styles.title}>My Tasks</h3>
        <ul className={styles.taskList}>
          {tasks.map((task) => (
            <li key={task.Id} className={styles.taskItem}>
              <span className={styles.taskName}>{task.Title}</span>
              <span className={styles.dueDate}>
                Due: {new Date(task.DueDate).toLocaleDateString()}
              </span>
              <span className={`${styles.priorityBadge} ${this._priorityClass(task.Priority)}`}>
                {task.Priority}
              </span>
            </li>
          ))}
        </ul>
      </section>
    );
  }
}