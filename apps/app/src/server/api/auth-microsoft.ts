import { apiError } from '@mailysend/contracts'
import { newId } from '@mailysend/core'
import type { Sql } from '@mailysend/platform'
import { dashboardSession } from '../auth.ts'

const LINK_AUTH_TTL_MS = 10 * 60_000
type LinkSession = NonNullable<Awaited<ReturnType<typeof dashboardSession>>>

export async function activeLinkSession(request: Request, sql: Sql) {
  const session = await dashboardSession(request, sql)
  if (!session) throw apiError('not_signed_in')
  const age = Date.now() - Date.parse(session.created_at)
  if (!Number.isFinite(age) || age < 0 || age > LINK_AUTH_TTL_MS) {
    throw apiError('not_signed_in', {
      message: 'Sign in again before linking a Microsoft account.',
    })
  }
  return session
}

export async function microsoftLinkStatus(sql: Sql, userId: string) {
  const link = await sql
    .prepare(
      `SELECT u.email, i.created_at AS linked_at FROM users u
       LEFT JOIN external_identities i ON i.user_id = u.id AND i.provider = 'microsoft'
       WHERE u.id = ?`,
    )
    .bind(userId)
    .first<{ email: string; linked_at: string | null }>()
  return {
    linked: Boolean(link?.linked_at),
    email: link?.email ?? null,
    linked_at: link?.linked_at ?? null,
  }
}

export function linkedMicrosoftMember(sql: Sql, tenantId: string, objectId: string) {
  return sql
    .prepare(
      `SELECT u.id, m.workspace_id
       FROM external_identities i
       JOIN users u ON u.id = i.user_id
       JOIN memberships m ON m.user_id = u.id
       WHERE i.provider = 'microsoft' AND i.tenant_id = ? AND i.object_id = ?
       ORDER BY m.created_at, m.workspace_id LIMIT 1`,
    )
    .bind(tenantId, objectId)
    .first<{ id: string; workspace_id: string }>()
}

export async function bindMicrosoftIdentity(
  sql: Sql,
  session: LinkSession,
  tenantId: string,
  objectId: string,
) {
  const id = newId('event')
  const now = new Date().toISOString()
  // The same batch writes the audit event only if this attempt inserted the link.
  // Both unique constraints arbitrate concurrent attempts without replacing a link.
  await sql.batch([
    sql
      .prepare(
        `INSERT INTO external_identities (id, provider, tenant_id, object_id, user_id, created_at)
         SELECT ?, 'microsoft', ?, ?, s.user_id, ? FROM sessions s
         JOIN memberships m ON m.user_id = s.user_id AND m.workspace_id = s.workspace_id
         JOIN users u ON u.id = s.user_id
         WHERE s.id = ? AND s.user_id = ? AND s.workspace_id = ? AND s.expires_at > ?
           AND s.created_at >= ?
         ON CONFLICT DO NOTHING`,
      )
      .bind(
        id,
        tenantId,
        objectId,
        now,
        session.id,
        session.user_id,
        session.workspace_id,
        now,
        new Date(Date.now() - LINK_AUTH_TTL_MS).toISOString(),
      ),
    sql
      .prepare(
        `INSERT INTO audit_log (id, workspace_id, actor_type, actor_id, action, resource_type, resource_id, created_at)
         SELECT ?, ?, 'user', user_id, 'identity.microsoft.linked', 'external_identity', id, ?
         FROM external_identities WHERE id = ?`,
      )
      .bind(newId('event'), session.workspace_id, now, id),
  ])
  const match = await sql
    .prepare(
      `SELECT 1 AS linked FROM external_identities
       WHERE provider = 'microsoft' AND user_id = ? AND tenant_id = ? AND object_id = ?`,
    )
    .bind(session.user_id, tenantId, objectId)
    .first()
  return Boolean(match)
}

/** D1 runs the batch in one transaction. A competing claim can create no rows. */
export async function createMicrosoftOwner(
  sql: Sql,
  tenantId: string,
  objectId: string,
  email: string,
) {
  const userId = newId('user')
  const now = new Date().toISOString()
  await sql.batch([
    sql
      .prepare(`INSERT INTO users (id, email, created_at)
      SELECT ?, ?, ?
      WHERE NOT EXISTS (SELECT 1 FROM settings WHERE workspace_id = '' AND key = 'instance_claimed_at')
        AND NOT EXISTS (SELECT 1 FROM memberships WHERE role = 'owner')`)
      .bind(userId, email, now),
    sql
      .prepare(`INSERT INTO memberships (workspace_id, user_id, role, created_at)
      SELECT 'ws_default', id, 'owner', ? FROM users WHERE id = ?`)
      .bind(now, userId),
    sql
      .prepare(`INSERT INTO external_identities (id, provider, tenant_id, object_id, user_id, created_at)
      SELECT ?, 'microsoft', ?, ?, id, ? FROM users WHERE id = ?`)
      .bind(newId('event'), tenantId, objectId, now, userId),
    sql
      .prepare(`INSERT INTO settings (workspace_id, key, value, updated_at)
      SELECT '', 'instance_claimed_at', ?, ? FROM users WHERE id = ?`)
      .bind(now, now, userId),
  ])
}
