import { z } from 'zod'

export const Microsoft365Connection = z.object({
  tenant_id: z.uuid(),
  application_id: z.uuid(),
  object_id: z.uuid(),
  account: z.string().nullable(),
  display_name: z.string().nullable(),
  issuer: z.string(),
  directory_roles: z.array(z.object({ id: z.uuid(), name: z.string().nullable() })),
  application_roles: z.array(z.string()),
  granted_scopes: z.array(z.string()),
  verified_at: z.iso.datetime(),
})

export const Microsoft365Status = z.object({
  configured: z.boolean(),
  redirect_uri: z.string(),
  connection: Microsoft365Connection.nullable(),
})

export type Microsoft365ConnectionRecord = z.infer<typeof Microsoft365Connection>
