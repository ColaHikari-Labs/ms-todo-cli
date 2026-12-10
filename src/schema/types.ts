export interface ChecklistItem {
  id: string;
  displayName: string;
  isChecked: boolean;
  checkedDateTime?: string;
}

export interface RecurrencePattern {
  type: string;
  interval?: number;
  dayOfMonth?: number;
  daysOfWeek?: string[];
  firstDayOfWeek?: string;
  month?: number;
  index?: string;
}

export interface RecurrenceRange {
  type: string;
  startDate: string;
  endDate?: string;
  numberOfOccurrences?: number;
  recurrenceTimeZone?: string;
}

export interface PatternedRecurrence {
  pattern: RecurrencePattern;
  range: RecurrenceRange;
}

export interface TodoTask {
  id: string;
  title?: string;
  list?: string;
  listId?: string;
  status?: string;
  notes?: string;
  dueDateTime?: string;
  priority?: string;
  completedDateTime?: string;
  recurrence?: PatternedRecurrence;
  steps?: ChecklistItem[];
}

export interface TodoList {
  id: string;
  displayName: string;
}

export interface TodoListGroup {
  id: string;
  displayName: string;
}

export interface AuthAccount {
  username: string;
  name: string;
  tenantId: string;
}

export interface TaskAttachment {
  id: string;
  name: string;
  size?: number;
  contentType?: string;
}
