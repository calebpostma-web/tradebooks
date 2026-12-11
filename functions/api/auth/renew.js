// POST /api/auth/renew — a signed-in phone gets a fresh 90-day token each time the app is opened, so the
// home-screen app ("aibookkeeper.ca/go") never asks to sign in again as long as it is used now and then.
// The phone's own lock (face / fingerprint / PIN) is what protects it.
import { authenticateRequest, createToken, isAllowedEmail, json, options } from '../../_shared.js';

export const onRequestOptions = () => options();

export async function onRequestPost({ request, env }) {
  const auth = await authenticateRequest(request, env);
  if (!auth) return json({ ok: false, error: 'Sign in required' }, 401);
  if (!isAllowedEmail(auth.email, env)) return json({ ok: false, error: 'Not allowed' }, 403);
  const token = await createToken({ userId: auth.userId, email: auth.email, name: auth.name }, env.JWT_SECRET, 24 * 90);
  return json({ ok: true, token });
}
