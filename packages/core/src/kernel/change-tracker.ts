/**
 * Remembers when the user last edited each block and when the agent last saw it,
 * so the agent never overwrites text the user typed after the agent's last read.
 */
export class ChangeTracker {
  private readonly lastUserEdit = new Map<string, number>();
  private readonly lastAgentSaw = new Map<string, number>();
  private lastActivity = 0;

  userEdited(ids: readonly string[], at: number): void {
    for (const id of ids) this.lastUserEdit.set(id, at);
    this.userActivity(at);
  }

  userDeleted(ids: readonly string[], at: number): void {
    this.userEdited(ids, at);
  }

  agentSaw(ids: readonly string[], at: number): void {
    for (const id of ids) this.lastAgentSaw.set(id, at);
  }

  /** The block now has another id (Word gives a paragraph a new one when content is inserted after it). */
  moved(from: string, to: string): void {
    const edited = this.lastUserEdit.get(from);
    const saw = this.lastAgentSaw.get(from);
    this.lastUserEdit.delete(from);
    this.lastAgentSaw.delete(from);
    if (edited !== undefined) this.lastUserEdit.set(to, edited);
    if (saw !== undefined) this.lastAgentSaw.set(to, saw);
  }

  /** When the agent last saw the block, if ever. */
  lastSeen(id: string): number | undefined {
    return this.lastAgentSaw.get(id);
  }

  /** True when the user edited the block after the agent last saw it. */
  isStale(id: string): boolean {
    const edited = this.lastUserEdit.get(id);
    if (edited === undefined) return false;
    const saw = this.lastAgentSaw.get(id);
    return saw === undefined || edited > saw;
  }

  editedSince(id: string, at: number): boolean {
    const edited = this.lastUserEdit.get(id);
    return edited !== undefined && edited > at;
  }

  userActivity(at: number): void {
    if (at > this.lastActivity) this.lastActivity = at;
  }

  lastUserActivity(): number {
    return this.lastActivity;
  }
}
