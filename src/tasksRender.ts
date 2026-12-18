/**
 * Human renderers for `outlook tasks`. Kept out of output.ts (which is near the
 * 350-line gate) so this group's formatting lives with the rest of the tasks
 * code. --json paths emit Graph objects directly via emit(); these are only the
 * text rendering.
 */

import type { TodoTask, TodoTaskList } from './tasksShared.js';

/** Compact one-line-per-list rendering of `tasks lists`. */
export function renderTaskList(lists: TodoTaskList[]): string {
  if (lists.length === 0) return 'No task lists.';
  const lines = lists.map((l) => {
    const wellknown = l.wellknownListName && l.wellknownListName !== 'none' ? ` [${l.wellknownListName}]` : '';
    const shared = l.isShared ? ' (shared)' : '';
    return `${l.id}  ${l.displayName}${wellknown}${shared}`;
  });
  return lines.join('\n');
}

/** One-line-per-task rendering of `tasks list`. */
export function renderTasks(tasks: TodoTask[]): string {
  if (tasks.length === 0) return 'No tasks.';
  const lines = tasks.map((t) => {
    const title = t.title && t.title.length > 0 ? t.title : '(untitled)';
    const status = t.status ? ` ${t.status}` : '';
    const due = t.dueDateTime ? ` due ${t.dueDateTime.dateTime}` : '';
    const imp = t.importance && t.importance !== 'normal' ? ` !${t.importance}` : '';
    return `${t.id}  ${title}${status}${due}${imp}`;
  });
  return lines.join('\n');
}

/** Detail view of a single task. */
export function renderTask(task: TodoTask): string {
  const title = task.title && task.title.length > 0 ? task.title : '(untitled)';
  const lines = [`${title}`, `  id:       ${task.id}`];
  if (task.status !== undefined) lines.push(`  status:   ${task.status}`);
  if (task.importance !== undefined) lines.push(`  importance: ${task.importance}`);
  if (task.dueDateTime !== undefined) {
    lines.push(`  due:      ${task.dueDateTime.dateTime} (${task.dueDateTime.timeZone})`);
  }
  if (task.isReminderOn) {
    lines.push(`  reminder: ${task.reminderDateTime?.dateTime ?? '?'} (${task.reminderDateTime?.timeZone ?? '?'})`);
  }
  if (task.completedDateTime !== undefined) {
    lines.push(`  completed: ${task.completedDateTime.dateTime}`);
  }
  if (task.categories !== undefined && task.categories.length > 0) {
    lines.push(`  categories: ${task.categories.join(', ')}`);
  }
  const body = task.body?.content;
  if (body !== undefined && body.length > 0) {
    lines.push(`  body:`);
    for (const line of body.split('\n')) lines.push(`    ${line}`);
  }
  return lines.join('\n');
}

/** Confirmation line after a mutation that returned the updated/created task. */
export function renderTaskMutated(task: TodoTask, verb: string): string {
  const title = task.title && task.title.length > 0 ? task.title : '(untitled)';
  return `${verb}: "${title}" (${task.id})`;
}