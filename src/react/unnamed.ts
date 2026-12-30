/** users the viewer made up for a host that named none: they are not written into a file as who saved it */
const made = new WeakSet<object>()

export function unnamedUser(name: string): { name: string } {
  const user = { name }
  made.add(user)
  return user
}

/** `user`'s name, when the host gave it */
export const givenName = (user: { name: string } | undefined): string | undefined => (user && !made.has(user) ? user.name : undefined)
