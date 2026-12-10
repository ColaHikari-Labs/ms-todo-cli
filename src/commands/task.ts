import * as readline from 'readline';
import * as graph from '../graph/client';
import { sanitizeSearchTerm } from '../utils/search';
import { printSuccess, printError } from '../output';
import { ErrorCodes, AppError } from '../errors';
import { buildRecurrence, RecurrenceKind } from '../recurrence';

interface TaskCreateOptions {
  list?: string;
  listId?: string;
  title?: string;
  notes?: string;
  due?: string;
  priority?: string;
  stdin?: boolean;
  recurrence?: RecurrenceKind;
  interval?: string;
  days?: string;
  dayOfMonth?: string;
  recurrenceStart?: string;
  recurrenceEnd?: string;
  recurrenceCount?: string;
}

interface TaskUpdateOptions {
  taskId?: string;
  listId?: string;
  title?: string;
  notes?: string;
  due?: string;
  priority?: string;
  completed?: string | boolean;
  stdin?: boolean;
  recurrence?: RecurrenceKind;
  recurrenceNone?: boolean;
  interval?: string;
  days?: string;
  dayOfMonth?: string;
  recurrenceStart?: string;
  recurrenceEnd?: string;
  recurrenceCount?: string;
}

async function readStdin(): Promise<object> {
  return new Promise((resolve, reject) => {
    let data = '';
    const rl = readline.createInterface({ input: process.stdin });
    rl.on('line', (line) => { data += line; });
    rl.on('close', () => {
      try {
        resolve(JSON.parse(data));
      } catch {
        reject(new AppError(ErrorCodes.VALIDATION_ERROR, 'Invalid JSON from stdin'));
      }
    });
    rl.on('error', reject);
  });
}

function priorityToImportance(priority?: string): string | undefined {
  switch (priority?.toLowerCase()) {
    case 'low': return 'low';
    case 'high': return 'high';
    case 'normal': return 'normal';
    default: return undefined;
  }
}

function toInt(value: string | undefined, field: string): number | undefined {
  if (value === undefined) return undefined;
  const n = Number(value);
  if (!Number.isInteger(n)) {
    throw new AppError(ErrorCodes.VALIDATION_ERROR, `${field} must be an integer`);
  }
  return n;
}

function recurrenceBodyFromOptions(opts: {
  recurrence?: RecurrenceKind;
  interval?: string;
  days?: string;
  dayOfMonth?: string;
  recurrenceStart?: string;
  recurrenceEnd?: string;
  recurrenceCount?: string;
}): { pattern: unknown; range: unknown } | null {
  if (!opts.recurrence) return null;
  return buildRecurrence({
    kind: opts.recurrence,
    interval: toInt(opts.interval, 'interval'),
    days: opts.days ? opts.days.split(',') : undefined,
    dayOfMonth: toInt(opts.dayOfMonth, 'day-of-month'),
    startDate: opts.recurrenceStart,
    endDate: opts.recurrenceEnd,
    count: toInt(opts.recurrenceCount, 'recurrence-count'),
  });
}

export function validateTaskCreate(opts: { title?: string; due?: string }): string | null {
  if (!opts.title) return 'title is required';
  if (opts.due && isNaN(new Date(opts.due).getTime())) return 'dueDateTime must be a valid ISO 8601 date';
  return null;
}

export function validateTaskUpdate(opts: { taskId?: string; due?: string }): string | null {
  if (!opts.taskId) return 'task-id is required';
  if (opts.due && isNaN(new Date(opts.due).getTime())) return 'dueDateTime must be a valid ISO 8601 date';
  return null;
}

export async function handleTaskCreate(options: TaskCreateOptions): Promise<void> {
  try {
    let merged: TaskCreateOptions = { ...options };
    if (options.stdin) {
      const stdinData = await readStdin() as TaskCreateOptions;
      merged = { ...stdinData, ...options };
    }

    if (!merged.title) {
      printError(ErrorCodes.VALIDATION_ERROR, 'title is required');
      return;
    }

    let listId = merged.listId;
    let listName: string | undefined;
    const requestedListName = merged.list;

    if (!listId && requestedListName) {
      const list = await graph.getListByName(requestedListName);
      if (!list) {
        printError(ErrorCodes.LIST_NOT_FOUND, `List not found: ${requestedListName}`);
        return;
      }
      listId = list.id;
      listName = list.displayName;
    }

    if (!listId) {
      // Fetch lists once and reuse to find the default list without a second network call.
      // Microsoft To Do creates a list named 'Tasks' by default for new accounts.
      const lists = await graph.getLists();
      if (lists.length === 0) {
        printError(ErrorCodes.LIST_NOT_FOUND, 'No lists found. Create a list first.');
        return;
      }
      const defaultList = lists.find((l) => l.displayName.toLowerCase() === 'tasks') || lists[0];
      listId = defaultList.id;
      listName = defaultList.displayName;
    }

    if (merged.due) {
      const d = new Date(merged.due);
      if (isNaN(d.getTime())) {
        printError(ErrorCodes.VALIDATION_ERROR, 'dueDateTime must be a valid ISO 8601 date');
        return;
      }
    }

    const taskBody: Record<string, unknown> = {
      title: merged.title,
    };
    if (merged.notes) {
      taskBody['body'] = { content: merged.notes, contentType: 'text' };
    }
    if (merged.due) {
      taskBody['dueDateTime'] = { dateTime: merged.due, timeZone: 'UTC' };
    }
    const importance = priorityToImportance(merged.priority);
    if (importance) {
      taskBody['importance'] = importance;
    }
    const recurrence = recurrenceBodyFromOptions(merged);
    if (recurrence) {
      taskBody['recurrence'] = recurrence;
    }

    const task = await graph.createTask(listId, taskBody, listName);
    printSuccess({ task });
  } catch (err: unknown) {
    const e = err as { code?: string; message?: string };
    printError(e.code || ErrorCodes.GRAPH_ERROR, e.message || 'Unknown error');
  }
}

export async function handleTaskUpdate(options: TaskUpdateOptions): Promise<void> {
  try {
    let merged: TaskUpdateOptions = { ...options };
    if (options.stdin) {
      const stdinData = await readStdin() as TaskUpdateOptions;
      merged = { ...stdinData, ...options };
    }

    if (!merged.taskId) {
      printError(ErrorCodes.VALIDATION_ERROR, 'task-id is required');
      return;
    }

    const updates: Record<string, unknown> = {};
    if (merged.title) updates['title'] = merged.title;
    if (merged.notes) updates['body'] = { content: merged.notes, contentType: 'text' };
    if (merged.due) {
      const d = new Date(merged.due);
      if (isNaN(d.getTime())) {
        printError(ErrorCodes.VALIDATION_ERROR, 'dueDateTime must be a valid ISO 8601 date');
        return;
      }
      updates['dueDateTime'] = { dateTime: merged.due, timeZone: 'UTC' };
    }
    const importance = priorityToImportance(merged.priority);
    if (importance) updates['importance'] = importance;
    const completedValue = merged.completed;
    if (completedValue === 'true' || completedValue === true) {
      updates['status'] = 'completed';
    } else if (completedValue === 'false' || completedValue === false) {
      updates['status'] = 'notStarted';
    }

    if (merged.recurrenceNone) {
      updates['recurrence'] = null;
    } else if (merged.recurrence) {
      const recurrence = recurrenceBodyFromOptions(merged);
      if (recurrence) updates['recurrence'] = recurrence;
    }

    if (Object.keys(updates).length === 0) {
      printError(
        ErrorCodes.VALIDATION_ERROR,
        'At least one updatable field must be provided: title, notes, due, priority, completed, or recurrence',
      );
      return;
    }

    const found = await graph.findTaskById(merged.taskId, merged.listId);
    if (!found) {
      printError(ErrorCodes.TASK_NOT_FOUND, `Task not found: ${merged.taskId}`);
      return;
    }

    const task = await graph.updateTask(found.listId, merged.taskId, updates, found.task.list);
    printSuccess({ task });
  } catch (err: unknown) {
    const e = err as { code?: string; message?: string };
    printError(e.code || ErrorCodes.GRAPH_ERROR, e.message || 'Unknown error');
  }
}

export async function handleTaskComplete(taskId: string, listId?: string): Promise<void> {
  try {
    if (!taskId) {
      printError(ErrorCodes.VALIDATION_ERROR, 'task-id is required');
      return;
    }
    const found = await graph.findTaskById(taskId, listId);
    if (!found) {
      printError(ErrorCodes.TASK_NOT_FOUND, `Task not found: ${taskId}`);
      return;
    }
    const task = await graph.updateTask(found.listId, taskId, { status: 'completed' }, found.task.list);
    printSuccess({ task });
  } catch (err: unknown) {
    const e = err as { code?: string; message?: string };
    printError(e.code || ErrorCodes.GRAPH_ERROR, e.message || 'Unknown error');
  }
}

export async function handleTaskList(
  listName: string | undefined,
  options: { listId?: string; allLists?: boolean },
): Promise<void> {
  try {
    if (options.allLists && (listName || options.listId)) {
      printError(ErrorCodes.VALIDATION_ERROR, 'cannot combine --all-lists with --list or --list-id');
      return;
    }
    if (options.allLists) {
      const tasks = await graph.getTasksAcrossLists();
      printSuccess({ tasks });
      return;
    }

    let listId = options.listId;
    let resolvedListName: string | undefined;
    if (!listId && listName) {
      const list = await graph.getListByName(listName);
      if (!list) {
        printError(ErrorCodes.LIST_NOT_FOUND, `List not found: ${listName}`);
        return;
      }
      listId = list.id;
      resolvedListName = list.displayName;
    }
    if (!listId) {
      printError(ErrorCodes.VALIDATION_ERROR, 'list name or list-id is required');
      return;
    }
    const tasks = await graph.getTasks(listId, resolvedListName);
    printSuccess({ tasks });
  } catch (err: unknown) {
    const e = err as { code?: string; message?: string };
    printError(e.code || ErrorCodes.GRAPH_ERROR, e.message || 'Unknown error');
  }
}

export async function handleTaskGet(taskId: string, listId?: string): Promise<void> {
  try {
    if (!taskId) {
      printError(ErrorCodes.VALIDATION_ERROR, 'task-id is required');
      return;
    }
    const found = await graph.findTaskById(taskId, listId);
    if (!found) {
      printError(ErrorCodes.TASK_NOT_FOUND, `Task not found: ${taskId}`);
      return;
    }
    printSuccess({ task: found.task });
  } catch (err: unknown) {
    const e = err as { code?: string; message?: string };
    printError(e.code || ErrorCodes.GRAPH_ERROR, e.message || 'Unknown error');
  }
}

export async function handleTaskSearch(keyword?: string): Promise<void> {
  try {
    if (keyword === undefined || keyword.trim() === '') {
      printError(ErrorCodes.VALIDATION_ERROR, 'keyword is required');
      return;
    }

    const normalized = sanitizeSearchTerm(keyword);
    if (!normalized) {
      printError(ErrorCodes.VALIDATION_ERROR, 'keyword is required');
      return;
    }

    const tasks = await graph.searchTasks(normalized);
    if (tasks.length === 0) {
      printError(ErrorCodes.TASK_NOT_FOUND, `No tasks matched "${normalized}"`);
      return;
    }
    printSuccess({ tasks });
  } catch (err: unknown) {
    const e = err as { code?: string; message?: string };
    printError(e.code || ErrorCodes.GRAPH_ERROR, e.message || 'Unknown error');
  }
}

export async function handleTaskMove(taskId: string, toList: string, sourceListId?: string): Promise<void> {
  try {
    if (!taskId) {
      printError(ErrorCodes.VALIDATION_ERROR, 'task-id is required');
      return;
    }
    if (!toList) {
      printError(ErrorCodes.VALIDATION_ERROR, 'to-list is required');
      return;
    }

    const found = await graph.findTaskById(taskId, sourceListId);
    if (!found) {
      printError(ErrorCodes.TASK_NOT_FOUND, `Task not found: ${taskId}`);
      return;
    }

    const destination = await graph.getListByName(toList);
    if (!destination) {
      printError(ErrorCodes.LIST_NOT_FOUND, `List not found: ${toList}`);
      return;
    }

    const task = await graph.moveTask(
      found.listId,
      taskId,
      destination.id,
      found.task.list,
      destination.displayName,
    );
    printSuccess({ task });
  } catch (err: unknown) {
    const e = err as { code?: string; message?: string };
    printError(e.code || ErrorCodes.GRAPH_ERROR, e.message || 'Unknown error');
  }
}
