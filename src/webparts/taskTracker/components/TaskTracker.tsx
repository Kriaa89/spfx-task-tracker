import { MSGraphClientV3 } from '@microsoft/sp-http';
import { escape } from '@microsoft/sp-lodash-subset';
import { spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/fields";
import "@pnp/sp/items";
import "@pnp/sp/lists";
import "@pnp/sp/webs";
import * as React from 'react';
import { ICalendarEvent, ITask, ITaskTrackerState } from './ITask';
import type { ITaskTrackerProps } from './ITaskTrackerProps';
import styles from './TaskTracker.module.scss';

export default class TaskTracker extends React.Component<ITaskTrackerProps, ITaskTrackerState> {
  private readonly LIST_NAME = "Tasks";
  private readonly sp: ReturnType<typeof spfi>;
  private graphClient: MSGraphClientV3 | undefined;

  constructor(props: ITaskTrackerProps) {
    super(props);

    // Initialize PnPjs with SPFx context
    this.sp = spfi().using(SPFx(this.props.context));

    this.state = {
      tasks: [],
      loading: false,
      error: undefined,
      showAddForm: false,
      editingTask: undefined,
      listNotFound: false,
      calendarSyncEnabled: false,
      syncingToCalendar: false,
      formData: {
        Title: '',
        Status: 'To Do',
        DueDate: '',
        SyncToCalendar: false
      }
    };

    // Bind methods
    this.createTask = this.createTask.bind(this);
    this.updateTask = this.updateTask.bind(this);
    this.deleteTask = this.deleteTask.bind(this);
    this.handleInputChange = this.handleInputChange.bind(this);
    this.handleAddTask = this.handleAddTask.bind(this);
    this.handleEditTask = this.handleEditTask.bind(this);
    this.handleCancelEdit = this.handleCancelEdit.bind(this);
    this.handleSaveTask = this.handleSaveTask.bind(this);
    this.createTasksList = this.createTasksList.bind(this);
    this.initializeGraphClient = this.initializeGraphClient.bind(this);
    this.createCalendarEvent = this.createCalendarEvent.bind(this);
    this.updateCalendarEvent = this.updateCalendarEvent.bind(this);
    this.deleteCalendarEvent = this.deleteCalendarEvent.bind(this);
    this.syncTaskToCalendar = this.syncTaskToCalendar.bind(this);
  }

  public componentDidMount(): void {
    void this.loadTasks();
    void this.initializeGraphClient();
  }

  private async initializeGraphClient(): Promise<void> {
    try {
      this.graphClient = await this.props.context.msGraphClientFactory.getClient('3');
      this.setState({ calendarSyncEnabled: true });
    } catch (error) {
      console.error('Failed to initialize Microsoft Graph client:', error);
      this.setState({
        calendarSyncEnabled: false,
        error: 'Calendar sync is not available. Please ensure permissions are granted.'
      });
    }
  }

  private async loadTasks(): Promise<void> {
    this.setState({ loading: true, error: undefined });

    try {
      const items = await this.sp.web.lists.getByTitle(this.LIST_NAME).items
        .select("Id", "Title", "Status", "DueDate", "Created", "Modified", "CalendarEventId", "SyncToCalendar")
        .orderBy("Created", false)();

      const tasks: ITask[] = items.map((item: any) => ({
        Id: item.Id,
        Title: item.Title,
        Status: item.Status || 'To Do',
        DueDate: item.DueDate ? new Date(item.DueDate) : undefined,
        Created: new Date(item.Created),
        Modified: new Date(item.Modified),
        CalendarEventId: item.CalendarEventId,
        SyncToCalendar: item.SyncToCalendar || false
      }));

      this.setState({ tasks, loading: false, listNotFound: false });
    } catch (error: any) {
      console.error('Error loading tasks:', error);

      // Check if the error is because the list doesn't exist
      if (error.message.includes('does not exist') || error.status === 404) {
        this.setState({
          error: `Tasks list not found. Click 'Create Tasks List' to create it automatically.`,
          loading: false,
          listNotFound: true
        });
      } else if (error.message.includes('Invalid column name') || error.message.includes('does not exist')) {
        // List exists but missing required columns
        this.setState({
          error: `Tasks list exists but is missing required columns. Click 'Update Tasks List' to add Calendar sync support.`,
          loading: false,
          listNotFound: true
        });
      } else {
        this.setState({
          error: `Error loading tasks: ${error.message}. Make sure you have a 'Tasks' list with 'Status' choice column.`,
          loading: false,
          listNotFound: false
        });
      }
    }
  }

  private async createTasksList(): Promise<void> {
    this.setState({ loading: true, error: undefined });

    try {
      console.log('Creating or updating Tasks list...');

      let list;
      let listExists = false;

      // Check if list already exists
      try {
        list = this.sp.web.lists.getByTitle(this.LIST_NAME);
        await list.select("Title")(); // Test if list exists
        listExists = true;
        console.log('Tasks list already exists, checking columns...');
      } catch {
        console.log('Tasks list does not exist, creating...');
        // Create the list
        await this.sp.web.lists.add(this.LIST_NAME, 'A list to track tasks with status and due dates', 100);
        list = this.sp.web.lists.getByTitle(this.LIST_NAME);
        console.log('Tasks list created successfully');
      }

      // Add or update columns
      const fields = list.fields;

      try {
        // Check if Status column exists
        await fields.getByInternalNameOrTitle('Status').select("Title")();
        console.log('Status column already exists');
      } catch {
        console.log('Adding Status column...');
        await fields.addChoice('Status', {
          Choices: ['To Do', 'In Progress', 'Done']
        });
      }

      try {
        // Check if DueDate column exists
        await fields.getByInternalNameOrTitle('DueDate').select("Title")();
        console.log('DueDate column already exists');
      } catch {
        console.log('Adding DueDate column...');
        await fields.addDateTime('DueDate', {
          DisplayFormat: 1 // Date only
        });
      }

      try {
        // Check if CalendarEventId column exists
        await fields.getByInternalNameOrTitle('CalendarEventId').select("Title")();
        console.log('CalendarEventId column already exists');
      } catch {
        console.log('Adding CalendarEventId column...');
        await fields.addText('CalendarEventId', {
          MaxLength: 255
        });
      }

      try {
        // Check if SyncToCalendar column exists
        await fields.getByInternalNameOrTitle('SyncToCalendar').select("Title")();
        console.log('SyncToCalendar column already exists');
      } catch {
        console.log('Adding SyncToCalendar column...');
        await fields.addBoolean('SyncToCalendar');
      }

      console.log('Tasks list setup completed successfully!');

      this.setState({
        error: listExists
          ? 'Tasks list updated successfully with Calendar sync support! You can now add tasks.'
          : 'Tasks list created successfully! You can now add tasks.',
        loading: false,
        listNotFound: false
      });

      // Try to load tasks again
      setTimeout(() => {
        void this.loadTasks();
      }, 1000);

    } catch (error: any) {
      console.error('Error setting up Tasks list:', error);
      this.setState({
        error: `Error setting up Tasks list: ${error.message}. Please check your permissions or create the list manually.`,
        loading: false
      });
    }
  }  private async createTask(): Promise<void> {
    const { formData } = this.state;

    if (!formData.Title.trim()) {
      this.setState({ error: 'Title is required' });
      return;
    }

    this.setState({ loading: true, error: undefined });

    try {
      const taskData: any = {
        Title: formData.Title.trim(),
        Status: formData.Status,
        SyncToCalendar: formData.SyncToCalendar || false
      };

      if (formData.DueDate) {
        taskData.DueDate = new Date(formData.DueDate).toISOString();
      }

      const newItem = await this.sp.web.lists.getByTitle(this.LIST_NAME).items.add(taskData);

      // Sync to calendar if requested and due date is set
      if (formData.SyncToCalendar && formData.DueDate && this.state.calendarSyncEnabled) {
        const newTask: ITask = {
          Id: newItem.data.Id,
          Title: formData.Title.trim(),
          Status: formData.Status,
          DueDate: new Date(formData.DueDate),
          SyncToCalendar: true
        };

        await this.syncTaskToCalendar(newTask);
      }

      this.setState({
        showAddForm: false,
        formData: { Title: '', Status: 'To Do', DueDate: '', SyncToCalendar: false }
      });

      await this.loadTasks();
    } catch (error: any) {
      console.error('Error creating task:', error);
      this.setState({ error: `Error creating task: ${error.message}`, loading: false });
    }
  }

  private async updateTask(taskId: number, updates: Partial<ITask>): Promise<void> {
    this.setState({ loading: true, error: undefined });

    try {
      const updateData: any = {};

      if (updates.Title !== undefined) {
        updateData.Title = updates.Title;
      }
      if (updates.Status !== undefined) {
        updateData.Status = updates.Status;
      }
      if (updates.DueDate !== undefined) {
        updateData.DueDate = updates.DueDate ? updates.DueDate.toISOString() : undefined;
      }
      if (updates.SyncToCalendar !== undefined) {
        updateData.SyncToCalendar = updates.SyncToCalendar;
      }

      await this.sp.web.lists.getByTitle(this.LIST_NAME).items.getById(taskId).update(updateData);

      // If calendar sync is enabled and task has relevant changes, sync to calendar
      if (this.state.calendarSyncEnabled && (updates.Title || updates.Status || updates.DueDate)) {
        const currentTask = this.state.tasks.filter((t: ITask) => t.Id === taskId)[0];
        if (currentTask) {
          const updatedTask = { ...currentTask, ...updates };
          await this.syncTaskToCalendar(updatedTask);
        }
      }

      await this.loadTasks();
    } catch (error: any) {
      console.error('Error updating task:', error);
      this.setState({ error: `Error updating task: ${error.message}`, loading: false });
    }
  }

  private async deleteTask(taskId: number): Promise<void> {
    if (!confirm('Are you sure you want to delete this task?')) {
      return;
    }

    this.setState({ loading: true, error: undefined });

    try {
      // Find the task to get calendar event ID
      const task = this.state.tasks.filter((t: ITask) => t.Id === taskId)[0];

      // Delete from SharePoint
      await this.sp.web.lists.getByTitle(this.LIST_NAME).items.getById(taskId).delete();

      // Delete from Calendar if synced
      if (task?.CalendarEventId && this.state.calendarSyncEnabled) {
        await this.deleteCalendarEvent(task.CalendarEventId);
      }

      await this.loadTasks();
    } catch (error: any) {
      console.error('Error deleting task:', error);
      this.setState({ error: `Error deleting task: ${error.message}`, loading: false });
    }
  }

  // Microsoft Graph Calendar Sync Methods
  private async createCalendarEvent(task: ITask): Promise<string | undefined> {
    if (!this.graphClient || !task.DueDate) {
      return undefined;
    }

    try {
      this.setState({ syncingToCalendar: true });

      const startDate = new Date(task.DueDate.toISOString());
      const endDate = new Date(startDate.getTime() + 60 * 60 * 1000); // 1 hour duration

      const calendarEvent: ICalendarEvent = {
        subject: `📋 Task: ${task.Title}`,
        start: {
          dateTime: startDate.toISOString(),
          timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone
        },
        end: {
          dateTime: endDate.toISOString(),
          timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone
        },
        body: {
          contentType: 'Text',
          content: `Task Status: ${task.Status}\nCreated from SPFx Task Tracker`
        },
        categories: ['Task Tracker', task.Status]
      };

      const response = await this.graphClient.api('/me/events').post(calendarEvent);
      return response.id;
    } catch (error: any) {
      console.error('Error creating calendar event:', error);
      this.setState({
        error: `Failed to sync to calendar: ${error.message}`,
        syncingToCalendar: false
      });
      return undefined;
    } finally {
      this.setState({ syncingToCalendar: false });
    }
  }

  private async updateCalendarEvent(eventId: string, task: ITask): Promise<void> {
    if (!this.graphClient || !task.DueDate) {
      return;
    }

    try {
      this.setState({ syncingToCalendar: true });

      const startDate = new Date(task.DueDate.toISOString());
      const endDate = new Date(startDate.getTime() + 60 * 60 * 1000);

      const updateData = {
        subject: `📋 Task: ${task.Title}`,
        start: {
          dateTime: startDate.toISOString(),
          timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone
        },
        end: {
          dateTime: endDate.toISOString(),
          timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone
        },
        body: {
          contentType: 'Text',
          content: `Task Status: ${task.Status}\nUpdated from SPFx Task Tracker`
        },
        categories: ['Task Tracker', task.Status]
      };

      await this.graphClient.api(`/me/events/${eventId}`).patch(updateData);
    } catch (error: any) {
      console.error('Error updating calendar event:', error);
      this.setState({ error: `Failed to update calendar event: ${error.message}` });
    } finally {
      this.setState({ syncingToCalendar: false });
    }
  }

  private async deleteCalendarEvent(eventId: string): Promise<void> {
    if (!this.graphClient) {
      return;
    }

    try {
      await this.graphClient.api(`/me/events/${eventId}`).delete();
    } catch (error: any) {
      console.error('Error deleting calendar event:', error);
      // Don't show error to user for calendar deletion failures
    }
  }

  private async syncTaskToCalendar(task: ITask): Promise<void> {
    if (!this.state.calendarSyncEnabled || !task.Id) {
      return;
    }

    try {
      let calendarEventId = task.CalendarEventId;

      if (!calendarEventId && task.DueDate) {
        // Create new calendar event
        calendarEventId = await this.createCalendarEvent(task);

        if (calendarEventId) {
          // Update SharePoint task with calendar event ID
          await this.sp.web.lists.getByTitle(this.LIST_NAME)
            .items.getById(task.Id)
            .update({ CalendarEventId: calendarEventId });
        }
      } else if (calendarEventId && task.DueDate) {
        // Update existing calendar event
        await this.updateCalendarEvent(calendarEventId, task);
      } else if (calendarEventId && !task.DueDate) {
        // Delete calendar event if no due date
        await this.deleteCalendarEvent(calendarEventId);
        await this.sp.web.lists.getByTitle(this.LIST_NAME)
          .items.getById(task.Id)
          .update({ CalendarEventId: undefined });
      }

      await this.loadTasks();
    } catch (error: any) {
      console.error('Error syncing task to calendar:', error);
      this.setState({ error: `Calendar sync failed: ${error.message}` });
    }
  }

  private handleInputChange(field: string, value: string | boolean): void {
    this.setState(prevState => ({
      formData: {
        ...prevState.formData,
        [field]: value
      }
    }));
  }

  private handleAddTask(): void {
    this.setState({
      showAddForm: true,
      editingTask: undefined,
      formData: { Title: '', Status: 'To Do', DueDate: '', SyncToCalendar: false }
    });
  }

  private handleEditTask(task: ITask): void {
    this.setState({
      editingTask: task,
      showAddForm: true,
      formData: {
        Title: task.Title,
        Status: task.Status,
        DueDate: task.DueDate ? task.DueDate.toISOString().split('T')[0] : '',
        SyncToCalendar: task.SyncToCalendar || false
      }
    });
  }

  private handleCancelEdit(): void {
    this.setState({
      showAddForm: false,
      editingTask: undefined,
      formData: { Title: '', Status: 'To Do', DueDate: '', SyncToCalendar: false }
    });
  }

  private async handleSaveTask(): Promise<void> {
    const { editingTask, formData } = this.state;

    if (editingTask) {
      // Update existing task
      const updates: Partial<ITask> = {
        Title: formData.Title.trim(),
        Status: formData.Status,
        DueDate: formData.DueDate ? new Date(formData.DueDate) : undefined,
        SyncToCalendar: formData.SyncToCalendar
      };
      await this.updateTask(editingTask.Id!, updates);
      this.setState({
        showAddForm: false,
        editingTask: undefined,
        formData: { Title: '', Status: 'To Do', DueDate: '', SyncToCalendar: false }
      });
    } else {
      // Create new task
      await this.createTask();
    }
  }

  private renderTaskForm(): React.ReactElement | null {
    if (!this.state.showAddForm) {
      return null;
    }

    const { formData, editingTask, loading } = this.state;

    return (
      <div className={styles.taskForm}>
        <h3>{editingTask ? 'Edit Task' : 'Add New Task'}</h3>
        <div className={styles.formGroup}>
          <label htmlFor="taskTitle">Title:</label>
          <input
            id="taskTitle"
            type="text"
            value={formData.Title}
            onChange={(e) => this.handleInputChange('Title', e.target.value)}
            placeholder="Enter task title"
            disabled={loading}
            aria-required="true"
          />
        </div>
        <div className={styles.formGroup}>
          <label htmlFor="taskStatus">Status:</label>
          <select
            id="taskStatus"
            value={formData.Status}
            onChange={(e) => this.handleInputChange('Status', e.target.value)}
            disabled={loading}
            aria-label="Task status"
          >
            <option value="To Do">To Do</option>
            <option value="In Progress">In Progress</option>
            <option value="Done">Done</option>
          </select>
        </div>
        <div className={styles.formGroup}>
          <label htmlFor="taskDueDate">Due Date:</label>
          <input
            id="taskDueDate"
            type="date"
            value={formData.DueDate}
            onChange={(e) => this.handleInputChange('DueDate', e.target.value)}
            disabled={loading}
            aria-label="Task due date"
          />
        </div>
        {this.state.calendarSyncEnabled && (
          <div className={styles.formGroup}>
            <label className={styles.checkboxLabel}>
              <input
                type="checkbox"
                checked={formData.SyncToCalendar || false}
                onChange={(e) => this.handleInputChange('SyncToCalendar', e.target.checked)}
                disabled={loading || !formData.DueDate}
                aria-label="Sync task to Outlook Calendar"
              />
              📅 Sync to Outlook Calendar
              {!formData.DueDate && <span className={styles.helpText}> (requires due date)</span>}
            </label>
          </div>
        )}
        <div className={styles.formActions}>
          <button
            onClick={() => void this.handleSaveTask()}
            disabled={loading || !formData.Title.trim()}
            className={styles.saveButton}
            aria-label={editingTask ? 'Update task' : 'Add new task'}
          >
            {loading ? 'Saving...' : `${editingTask ? 'Update' : 'Add'} Task`}
          </button>
          <button
            onClick={this.handleCancelEdit}
            disabled={loading}
            className={styles.cancelButton}
            aria-label="Cancel editing"
          >
            Cancel
          </button>
        </div>
      </div>
    );
  }

  private renderTaskList(): React.ReactElement {
    const { tasks, loading } = this.state;

    if (loading) {
      return <div className={styles.loading}>Loading tasks...</div>;
    }

    if (tasks.length === 0) {
      return (
        <div className={styles.emptyState}>
          <p>No tasks found. Create your first task!</p>
        </div>
      );
    }

    return (
      <div className={styles.taskList}>
        {tasks.map(task => {
          const statusClass = task.Status.replace(' ', '').toLowerCase();
          const statusStyle = (styles as any)[statusClass] || '';

          return (
            <div key={task.Id} className={`${styles.taskItem} ${statusStyle}`}>
              <div className={styles.taskContent}>
                <h4>{escape(task.Title)}</h4>
                <div className={styles.taskMeta}>
                  <span className={styles.status}>Status: {task.Status}</span>
                  {task.DueDate && (
                    <span className={styles.dueDate}>
                      Due: {task.DueDate.toLocaleDateString()}
                    </span>
                  )}
                  {this.state.calendarSyncEnabled && task.CalendarEventId && (
                    <span className={`${styles.syncStatus} ${styles.synced}`}>
                      📅 Synced to Calendar
                    </span>
                  )}
                  {this.state.syncingToCalendar && (
                    <span className={`${styles.syncStatus} ${styles.syncing}`}>
                      📅 Syncing...
                    </span>
                  )}
                </div>
              </div>
              <div className={styles.taskActions}>
                <button
                  onClick={() => this.handleEditTask(task)}
                  className={styles.editButton}
                  title="Edit task"
                >
                  ✏️
                </button>
                <button
                  onClick={() => void this.deleteTask(task.Id!)}
                  className={styles.deleteButton}
                  title="Delete task"
                >
                  🗑️
                </button>
              </div>
            </div>
          );
        })}
      </div>
    );
  }

  public render(): React.ReactElement<ITaskTrackerProps> {
    const { error, loading, listNotFound } = this.state;
    const { userDisplayName, hasTeamsContext } = this.props;

    return (
      <section className={`${styles.taskTracker} ${hasTeamsContext ? styles.teams : ''}`}>
        <div className={styles.header}>
          <h2>Task Tracker</h2>
          <p>Welcome, {escape(userDisplayName)}! Manage your tasks here.</p>
          <div className={styles.buttonContainer}>
            {!this.state.showAddForm && !listNotFound && (
              <button
                onClick={this.handleAddTask}
                className={styles.addButton}
                disabled={loading}
              >
                + Add Task
              </button>
            )}
            {listNotFound && (
              <button
                onClick={() => void this.createTasksList()}
                className={styles.addButton}
                disabled={loading}
              >
                {loading ? 'Setting up...' : '📋 Setup Tasks List'}
              </button>
            )}
          </div>
        </div>

        {error && (
          <div className={styles.error}>
            <p>{error}</p>
            <button onClick={() => this.setState({ error: undefined })}>Dismiss</button>
          </div>
        )}

        {this.renderTaskForm()}
        {this.renderTaskList()}
      </section>
    );
  }
}
