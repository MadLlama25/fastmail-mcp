export interface EmailQueryFilters {
  query?: string;
  from?: string;
  to?: string;
  subject?: string;
  hasAttachment?: boolean;
  isUnread?: boolean;
  isPinned?: boolean;
  mailboxId?: string;
  requiredMailboxIds?: string[];
  excludeMailboxIds?: string[];
  after?: string;
  before?: string;
  limit?: number;
  ascending?: boolean;
  /** Include Trash/Spam in unscoped searches (default: false). */
  includeTrashSpam?: boolean;
}

/**
 * Exact "not a member of any of these mailboxes" condition.
 *
 * RFC 8621 inMailboxOtherThan only matches messages that are in the listed
 * mailbox(es) exclusively, so an email in Inbox + Archive still matches a
 * filter that excludes Archive. A negated OR of inMailbox conditions means
 * what callers expect: any membership in an excluded mailbox drops the row.
 */
export function notInAnyMailbox(ids: string[]): any {
  const mailboxConditions = [...new Set(ids)].map(id => ({ inMailbox: id }));
  return {
    operator: 'NOT',
    conditions: [mailboxConditions.length === 1 ? mailboxConditions[0] : { operator: 'OR', conditions: mailboxConditions }],
  };
}

/**
 * Build a JMAP Email/query filter from the high-level filter parameters used by
 * advancedSearch / advancedSearchMetadata.
 *
 * Output is one of three shapes:
 *  - {} when no fields are set (matches all messages)
 *  - a single FilterCondition object when every field can coexist on one condition
 *  - { operator: 'AND', conditions: [...] } when JMAP's per-FilterCondition limits
 *    require splitting across multiple conditions (multi-mailbox AND, or
 *    hasKeyword/notKeyword conflicts between isUnread and isPinned)
 */
export function buildEmailQueryFilter(filters: EmailQueryFilters): any {
  // Base FilterCondition: fields that always coexist cleanly on a single condition.
  const base: any = {};
  if (filters.query) base.text = filters.query;
  if (filters.from) base.from = filters.from;
  if (filters.to) base.to = filters.to;
  if (filters.subject) base.subject = filters.subject;
  if (filters.hasAttachment !== undefined) base.hasAttachment = filters.hasAttachment;
  if (filters.after) base.after = filters.after;
  if (filters.before) base.before = filters.before;

  // Combine mailboxId + requiredMailboxIds, de-dup, preserve insertion order.
  const seenIds = new Set<string>();
  const requiredMailboxes: string[] = [];
  const candidateIds = [filters.mailboxId, ...(filters.requiredMailboxIds ?? [])];
  for (const id of candidateIds) {
    if (id && !seenIds.has(id)) {
      seenIds.add(id);
      requiredMailboxes.push(id);
    }
  }

  // A single required mailbox folds into the base condition. Multiple
  // memberships have to live in separate FilterConditions because JMAP's
  // inMailbox is singular per condition.
  if (requiredMailboxes.length === 1) {
    base.inMailbox = requiredMailboxes[0];
  }

  // When both isUnread and isPinned are defined, their keyword conditions
  // can collide on hasKeyword or notKeyword (each is singular per
  // FilterCondition), so split them across separate conditions.
  const splitKeywords = filters.isUnread !== undefined && filters.isPinned !== undefined;
  if (!splitKeywords) {
    if (filters.isUnread === true) base.notKeyword = '$seen';
    else if (filters.isUnread === false) base.hasKeyword = '$seen';
    if (filters.isPinned === true) base.hasKeyword = '$flagged';
    else if (filters.isPinned === false) base.notKeyword = '$flagged';
  }

  // Assemble the final shape.
  const conditions: any[] = [];
  if (Object.keys(base).length > 0) conditions.push(base);

  if (requiredMailboxes.length > 1) {
    for (const id of requiredMailboxes) conditions.push({ inMailbox: id });
  }

  if (splitKeywords) {
    conditions.push(filters.isUnread ? { notKeyword: '$seen' } : { hasKeyword: '$seen' });
    conditions.push(filters.isPinned ? { hasKeyword: '$flagged' } : { notKeyword: '$flagged' });
  }

  if (filters.excludeMailboxIds && filters.excludeMailboxIds.length > 0) {
    conditions.push(notInAnyMailbox(filters.excludeMailboxIds));
  }

  if (conditions.length === 0) return {};
  if (conditions.length === 1) return conditions[0];
  return { operator: 'AND', conditions };
}
