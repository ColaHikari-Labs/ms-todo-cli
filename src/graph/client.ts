import axios, { AxiosInstance, AxiosResponse } from 'axios';
import { getAccessToken } from '../auth/authManager';
import { ErrorCodes, AppError } from '../errors';
import { sanitizeSearchTerm } from '../utils/search';
import { TodoTask, TodoList, ChecklistItem, TaskAttachment, TodoListGroup } from '../schema/types';

const BASE_URL = 'https://graph.microsoft.com/v1.0';
const BETA_BASE_URL = 'https://graph.microsoft.com/beta';
// Small batch size balances latency while reducing Graph API throttling risk.
const TASK_FETCH_BATCH_SIZE = 3;

function createGraphClient(baseURL: string): AxiosInstance {
  const client = axios.create({ baseURL });
  client.interceptors.request.use(async (config) => {
    const token = await getAccessToken();
    config.headers = config.headers || {};
    config.headers['Authorization'] = `Bearer ${token}`;
    config.headers['Content-Type'] = 'application/json';
    return config;
  });
  client.interceptors.response.use(
    (res) => res,
    (err) => {
      const status = err.response?.status;
      if (status === 429) throw new AppError(ErrorCodes.RATE_LIMITED, 'Rate limited by Microsoft Graph API');
      if (status === 401 || status === 403) throw new AppError(ErrorCodes.AUTH_EXPIRED, 'Authentication expired or invalid');
      if (status === 404) {
        const url = normalizeGraphUrl(err.config?.url || '', baseURL);
        throw mapNotFoundError(url);
      }
      // The To Do API returns 400 "ParentFolderDoesNotContainTaskWithGivenId"
      // when a task ID is looked up in the wrong list, which is semantically a
      // "not found" for the task. Map it so cross-list scans can skip and continue.
      const innerCode = err.response?.data?.error?.innerError?.code;
      if (innerCode === 'ParentFolderDoesNotContainTaskWithGivenId') {
        throw new AppError(ErrorCodes.TASK_NOT_FOUND, 'Task not found');
      }
      throw new AppError(ErrorCodes.GRAPH_ERROR, err.response?.data?.error?.message || err.message);
    }
  );
  return client;
}

function normalizeGraphUrl(rawUrl: string, baseUrl: string = BASE_URL): string {
  if (!rawUrl) return '';
  try {
    const parsed = new URL(rawUrl, baseUrl);
    return parsed.pathname;
  } catch {
    const withoutFragment = rawUrl.split('#')[0];
    return withoutFragment.split('?')[0];
  }
}

function mapNotFoundError(url: string): AppError {
  if (/\/taskGroups\/[^/]+/.test(url)) {
    return new AppError(ErrorCodes.LIST_GROUP_NOT_FOUND, 'List group not found');
  }
  if (/\/lists\/[^/]+(?:\/tasks)?$/.test(url)) {
    return new AppError(ErrorCodes.LIST_NOT_FOUND, 'List not found');
  }
  return new AppError(ErrorCodes.TASK_NOT_FOUND, 'Resource not found');
}

function createBetaClient(): AxiosInstance {
  return createGraphClient(BETA_BASE_URL);
}

function createClient(): AxiosInstance {
  return createGraphClient(BASE_URL);
}

type GraphTask = {
  id: string;
  title: string;
  status?: string;
  body?: { content?: string };
  dueDateTime?: { dateTime?: string };
  importance?: string;
  completedDateTime?: { dateTime?: string };
  recurrence?: import('../schema/types').PatternedRecurrence;
};

const MAX_CONCURRENT_SEARCH_REQUESTS = 5;

function mapTask(item: GraphTask, listName?: string, listId?: string): TodoTask {
  return {
    id: item.id,
    title: item.title,
    list: listName,
    listId: listId,
    status: item.status,
    notes: item.body?.content,
    dueDateTime: item.dueDateTime?.dateTime,
    priority: item.importance,
    completedDateTime: item.completedDateTime?.dateTime,
    recurrence: item.recurrence,
  };
}

type ODataPage<T> = { value?: T[]; '@odata.nextLink'?: string };
type PageItemMapper<TInput, TOutput> = (item: TInput) => TOutput;

async function mapConcurrent<TInput, TOutput>(
  items: TInput[],
  concurrency: number,
  worker: (item: TInput) => Promise<TOutput>,
): Promise<TOutput[]> {
  if (items.length === 0) {
    return [];
  }

  const results: TOutput[] = new Array(items.length);
  const workQueue: Array<{ index: number; item: TInput }> = items.map((item, index) => ({ index, item }));

  async function runWorker(): Promise<void> {
    while (workQueue.length > 0) {
      const nextWorkItem = workQueue.pop();
      if (!nextWorkItem) {
        return;
      }

      results[nextWorkItem.index] = await worker(nextWorkItem.item);
    }
  }

  const workerCount = Math.min(Math.max(1, concurrency), items.length);
  await Promise.all(Array.from({ length: workerCount }, () => runWorker()));
  return results;
}

async function fetchPaged<TInput, TOutput>(
  client: AxiosInstance,
  url: string,
  mapItem: PageItemMapper<TInput, TOutput>,
): Promise<TOutput[]> {
  const results: TOutput[] = [];
  let nextUrl: string | undefined = url;
  while (nextUrl) {
    const res: AxiosResponse<ODataPage<TInput>> = await client.get(nextUrl);
    for (const item of res.data.value || []) {
      results.push(mapItem(item));
    }
    nextUrl = res.data['@odata.nextLink'];
  }
  return results;
}

interface OutlookTaskGroup {
  id: string;
  name: string;
  isDefaultGroup: boolean;
  groupKey: string;
  changeKey: string;
}

function mapOutlookGroup(g: OutlookTaskGroup): TodoListGroup {
  return { id: g.id, displayName: g.name };
}

export async function getListGroups(): Promise<TodoListGroup[]> {
  const client = createBetaClient();
  return fetchPaged<OutlookTaskGroup, TodoListGroup>(client, '/me/outlook/taskGroups', mapOutlookGroup);
}

export async function getListGroupByName(name: string): Promise<TodoListGroup | null> {
  const groups = await getListGroups();
  return groups.find((g) => g.displayName.toLowerCase() === name.toLowerCase()) || null;
}

export async function createListGroup(displayName: string): Promise<TodoListGroup> {
  const client = createBetaClient();
  const res = await client.post('/me/outlook/taskGroups', { name: displayName });
  return mapOutlookGroup(res.data);
}

export async function updateListGroup(listGroupId: string, updates: { displayName?: string }): Promise<TodoListGroup> {
  if (!updates.displayName?.trim()) {
    throw new AppError(ErrorCodes.VALIDATION_ERROR, 'displayName is required');
  }
  const client = createBetaClient();
  const res = await client.patch(`/me/outlook/taskGroups/${listGroupId}`, { name: updates.displayName.trim() });
  return mapOutlookGroup(res.data);
}

export async function deleteListGroup(listGroupId: string): Promise<void> {
  const client = createBetaClient();
  await client.delete(`/me/outlook/taskGroups/${listGroupId}`);
}

export async function getLists(client?: AxiosInstance): Promise<TodoList[]> {
  const activeClient = client ?? createClient();
  const res = await activeClient.get('/me/todo/lists');
  return res.data.value;
}

export async function getListByName(name: string): Promise<TodoList | null> {
  const lists = await getLists();
  return lists.find((l) => l.displayName.toLowerCase() === name.toLowerCase()) || null;
}

export async function createList(displayName: string): Promise<TodoList> {
  const client = createClient();
  const res = await client.post('/me/todo/lists', { displayName });
  return res.data;
}

export async function getTasks(listId: string, listName?: string): Promise<TodoTask[]> {
  const client = createClient();
  if (listName === undefined) {
    const lists = await getLists();
    const list = lists.find((l) => l.id === listId);
    listName = list?.displayName;
  }
  const res = await client.get(`/me/todo/lists/${listId}/tasks`);
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  return (res.data.value || []).map((t: any) => mapTask(t, listName, listId));
}

export async function searchTasks(keyword: string): Promise<TodoTask[]> {
  const client = createClient();
  const normalized = sanitizeSearchTerm(keyword);
  if (!normalized) {
    return [];
  }
  const lists = await getLists(client);
  const term = normalized.toLowerCase();

  // The To Do API rejects contains()/tolower() in $filter ("Filter not supported"),
  // so fetch each list's tasks and filter client-side for a case-insensitive
  // substring match on title or notes.
  const results = await mapConcurrent(lists, MAX_CONCURRENT_SEARCH_REQUESTS, async (list) => {
    const tasks = await getTasks(list.id, list.displayName);
    return tasks.filter((t) => {
      const title = (t.title ?? '').toLowerCase();
      const notes = (t.notes ?? '').toLowerCase();
      return title.includes(term) || notes.includes(term);
    });
  });

  return results.flat();
}

/** Internal helper: fetch a single task without calling getLists(). */
async function fetchTaskRaw(
  client: AxiosInstance,
  listId: string,
  taskId: string,
  listName?: string,
): Promise<TodoTask> {
  const res = await client.get(`/me/todo/lists/${listId}/tasks/${taskId}`);
  return mapTask(res.data, listName, listId);
}

export async function getTask(listId: string, taskId: string, listName?: string): Promise<TodoTask> {
  const client = createClient();
  if (listName === undefined) {
    const lists = await getLists();
    const list = lists.find((l) => l.id === listId);
    listName = list?.displayName;
  }
  return fetchTaskRaw(client, listId, taskId, listName);
}

export async function createTask(listId: string, task: object, listName?: string): Promise<TodoTask> {
  const client = createClient();
  if (listName === undefined) {
    const lists = await getLists();
    const list = lists.find((l) => l.id === listId);
    listName = list?.displayName;
  }
  const res = await client.post(`/me/todo/lists/${listId}/tasks`, task);
  return mapTask(res.data, listName, listId);
}

export async function updateTask(listId: string, taskId: string, updates: object, listName?: string): Promise<TodoTask> {
  const client = createClient();
  if (listName === undefined) {
    const lists = await getLists();
    const list = lists.find((l) => l.id === listId);
    listName = list?.displayName;
  }
  const res = await client.patch(`/me/todo/lists/${listId}/tasks/${taskId}`, updates);
  return mapTask(res.data, listName, listId);
}

export async function deleteTask(listId: string, taskId: string): Promise<void> {
  const client = createClient();
  await client.delete(`/me/todo/lists/${listId}/tasks/${taskId}`);
}

/**
 * Move a task from one list to another. The To Do API has no native move action,
 * so this recreates the task in the destination list (preserving title, notes,
 * due date, importance, and recurrence) then deletes the source task.
 */
export async function moveTask(
  sourceListId: string,
  taskId: string,
  destinationListId: string,
  sourceListName?: string,
  destinationListName?: string,
): Promise<TodoTask> {
  const client = createClient();
  const source = await fetchTaskRaw(client, sourceListId, taskId, sourceListName);

  const taskBody: Record<string, unknown> = { title: source.title ?? '' };
  if (source.notes) {
    taskBody['body'] = { content: source.notes, contentType: 'text' };
  }
  if (source.dueDateTime) {
    taskBody['dueDateTime'] = { dateTime: source.dueDateTime, timeZone: 'UTC' };
  }
  if (source.priority) {
    taskBody['importance'] = source.priority;
  }
  if (source.recurrence) {
    taskBody['recurrence'] = source.recurrence;
  }

  const res = await client.post(`/me/todo/lists/${destinationListId}/tasks`, taskBody);
  await client.delete(`/me/todo/lists/${sourceListId}/tasks/${taskId}`);
  return mapTask(res.data, destinationListName, destinationListId);
}

/**
 * Find a task by its ID across all lists.
 * If listId is provided, only that list is checked (O(1) network calls).
 * Otherwise, getLists() is called ONCE and each list is probed with a single client.
 */
export async function findTaskById(taskId: string, listId?: string): Promise<{ task: TodoTask; listId: string } | null> {
  const client = createClient();
  if (listId) {
    try {
      const task = await fetchTaskRaw(client, listId, taskId);
      return { task, listId };
    } catch (err) {
      if (err instanceof AppError && err.code === ErrorCodes.TASK_NOT_FOUND) return null;
      throw err;
    }
  }
  const lists = await getLists();
  for (const list of lists) {
    try {
      const task = await fetchTaskRaw(client, list.id, taskId, list.displayName);
      return { task, listId: list.id };
    } catch (err) {
      if (err instanceof AppError && err.code === ErrorCodes.TASK_NOT_FOUND) continue;
      throw err;
    }
  }
  return null;
}

// eslint-disable-next-line @typescript-eslint/no-explicit-any
function mapChecklistItem(item: any): ChecklistItem {
  return {
    id: item.id,
    displayName: item.displayName,
    isChecked: item.isChecked ?? false,
    checkedDateTime: item.checkedDateTime,
  };
}

export async function getChecklistItems(listId: string, taskId: string): Promise<ChecklistItem[]> {
  const client = createClient();
  const res = await client.get(`/me/todo/lists/${listId}/tasks/${taskId}/checklistItems`);
  return (res.data.value || []).map(mapChecklistItem);
}

export async function createChecklistItem(listId: string, taskId: string, displayName: string): Promise<ChecklistItem> {
  const client = createClient();
  const res = await client.post(`/me/todo/lists/${listId}/tasks/${taskId}/checklistItems`, { displayName });
  return mapChecklistItem(res.data);
}

export async function updateChecklistItem(
  listId: string,
  taskId: string,
  checklistItemId: string,
  updates: { displayName?: string; isChecked?: boolean },
): Promise<ChecklistItem> {
  const client = createClient();
  const res = await client.patch(
    `/me/todo/lists/${listId}/tasks/${taskId}/checklistItems/${checklistItemId}`,
    updates,
  );
  return mapChecklistItem(res.data);
}

export async function deleteChecklistItem(listId: string, taskId: string, checklistItemId: string): Promise<void> {
  const client = createClient();
  await client.delete(`/me/todo/lists/${listId}/tasks/${taskId}/checklistItems/${checklistItemId}`);
}

export async function uploadAttachment(
  listId: string,
  taskId: string,
  attachment: { name: string; contentBytes: string; contentType?: string },
): Promise<TaskAttachment> {
  const betaClient = createBetaClient();
  const contentBytes = Buffer.from(attachment.contentBytes, 'base64');
  const fileSize = contentBytes.length;

  const sessionRes = await betaClient.post(
    `/me/todo/lists/${listId}/tasks/${taskId}/attachments/createUploadSession`,
    {
      attachmentInfo: {
        attachmentType: 'file',
        name: attachment.name,
        size: fileSize,
      },
    }
  );

  const uploadUrl = sessionRes.data.uploadUrl;

  const CHUNK_SIZE = 4 * 1024 * 1024;
  let offset = 0;

  while (offset < fileSize) {
    const chunkEnd = Math.min(offset + CHUNK_SIZE, fileSize);
    const chunk = contentBytes.slice(offset, chunkEnd);

    const uploadRes = await axios.put(
      `${uploadUrl}/content`,
      chunk,
      {
        headers: {
          Authorization: `Bearer ${await getAccessToken()}`,
          'Content-Type': 'application/octet-stream',
          'Content-Length': chunk.length,
          'Content-Range': `bytes ${offset}-${chunkEnd - 1}/${fileSize}`,
        },
      }
    );

    if (uploadRes.status === 201 && uploadRes.headers.location) {
      const attachmentId = uploadRes.headers.location.split('/').pop();
      return {
        id: attachmentId || '',
        name: attachment.name,
        size: fileSize,
        contentType: attachment.contentType,
      };
    }

    offset = chunkEnd;
  }

  throw new AppError(ErrorCodes.GRAPH_ERROR, 'Failed to upload attachment');
}

export async function getTasksAcrossLists(): Promise<TodoTask[]> {
  const client = createClient();
  const lists = await fetchPaged<TodoList, TodoList>(client, '/me/todo/lists', (list) => list);
  if (lists.length === 0) return [];

  const results = await mapConcurrent(lists, TASK_FETCH_BATCH_SIZE, (list) => {
    return fetchPaged<GraphTask, TodoTask>(client, `/me/todo/lists/${list.id}/tasks`, (task) =>
      mapTask(task, list.displayName, list.id),
    );
  });

  return results.flat();
}
