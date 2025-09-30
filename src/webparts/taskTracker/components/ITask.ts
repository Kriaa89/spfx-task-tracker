export interface ITask {
  Id?: number;
  Title: string;
  Status: 'To Do' | 'In Progress' | 'Done';
  DueDate?: Date;
  Created?: Date;
  Modified?: Date;
  CalendarEventId?: string; // Microsoft Graph Calendar Event ID
  SyncToCalendar?: boolean; // Whether this task should sync to calendar
  // Analytics and Time Tracking fields
  EstimatedHours?: number; // Estimated time to complete (in hours)
  ActualHours?: number; // Actual time spent (in hours)
  Priority?: 'Low' | 'Medium' | 'High' | 'Critical';
  Category?: string; // Task category/tag
  CompletedDate?: Date; // When the task was marked as completed
  AssignedTo?: string; // User assigned to the task
}

export interface ITaskFormData {
  Title: string;
  Status: 'To Do' | 'In Progress' | 'Done';
  DueDate?: string; // Using string for form input
  SyncToCalendar?: boolean;
  EstimatedHours?: number;
  Priority?: 'Low' | 'Medium' | 'High' | 'Critical';
  Category?: string;
}

// Analytics Data Models
export interface ITaskMetrics {
  totalTasks: number;
  completedTasks: number;
  inProgressTasks: number;
  todoTasks: number;
  overdueTasks: number;
  completionRate: number;
  averageCompletionTime: number; // in days
  totalEstimatedHours: number;
  totalActualHours: number;
  efficiencyRate: number; // actual vs estimated time
}

export interface IChartData {
  labels: string[];
  datasets: Array<{
    label: string;
    data: number[];
    backgroundColor?: string | string[];
    borderColor?: string | string[];
    borderWidth?: number;
  }>;
}

export interface IAnalyticsFilter {
  dateRange: {
    start: Date;
    end: Date;
  };
  status?: 'To Do' | 'In Progress' | 'Done' | 'All';
  priority?: 'Low' | 'Medium' | 'High' | 'Critical' | 'All';
  category?: string;
  assignedTo?: string;
}

export interface IProductivityTrend {
  date: string;
  completedTasks: number;
  createdTasks: number;
  hoursWorked: number;
  efficiency: number;
}

export interface ICalendarEvent {
  id?: string;
  subject: string;
  start: {
    dateTime: string;
    timeZone: string;
  };
  end: {
    dateTime: string;
    timeZone: string;
  };
  body?: {
    contentType: string;
    content: string;
  };
  categories?: string[];
}

export interface ITaskTrackerState {
  tasks: ITask[];
  loading: boolean;
  error: string | undefined;
  showAddForm: boolean;
  editingTask: ITask | undefined;
  formData: ITaskFormData;
  listNotFound: boolean;
  calendarSyncEnabled: boolean;
  syncingToCalendar: boolean;
}
