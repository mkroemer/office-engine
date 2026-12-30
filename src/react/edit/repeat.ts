/**
 * The last command, for Repeat (F4, and Ctrl+Y with nothing to redo), as in Word and Excel. A command is kept as what
 * does it again, to what is selected then: what it gave (bold on, not "the other way round"), never the places it
 * changed, and it is no second history. An editor runs its commands through `command` and tells every edit of its own
 * to `edited`, so that what was typed or pasted since leaves nothing older to repeat.
 */
export class Repeat<On> {
  private last?: Kept<On>
  private running?: (on: On) => void
  /** the command running is being done again */
  repeating = false

  /** runs `fn`, a command; `again` does the same elsewhere. Of commands run one inside another, the outer one is kept */
  command<T>(again: (on: On) => void, fn: () => T): T {
    const outer = this.running
    this.running = outer ?? again
    try {
      return fn()
    } finally {
      this.running = outer
    }
  }

  /**
   * An edit is made (a command that changes nothing makes none): by no command, there is nothing to repeat now.
   * Returns what takes it back where the edit is refused after all: the command before it is the last one again.
   */
  edited(): () => void {
    const before = this.last
    // (edits still waiting for their answer are few: what is older than these is let go)
    for (let k = before, n = 0; k; k = k.before) if (++n === 8) k.before = undefined
    const mine: Kept<On> = { again: this.running, before }
    this.last = mine
    return () => {
      mine.refused = true
      while (this.last?.refused) this.last = this.last.before
    }
  }

  /** something was done that cannot be done again, and is not told as an edit: nothing is left to repeat */
  forget() {
    // (not by the command being done again: a mark set at a caret by F4 leaves the command there to be done again)
    if (!this.repeating) this.last = undefined
  }

  /** the last command, done to what `on` has selected now; where it cannot be done, nothing is */
  repeat(on: On) {
    this.repeating = true
    try {
      this.last?.again?.(on)
    } finally {
      this.repeating = false
    }
  }
}

interface Kept<On> {
  again?: (on: On) => void
  before?: Kept<On>
  refused?: boolean
}

type Method<T, K extends keyof T> = T[K] extends (...a: infer A) => unknown ? A : never

/**
 * Makes methods of `editor` commands of `repeat`: the one list of what F4 does again. `given`: the arguments it is done
 * again with, where those are not the ones it was run with (a selection given is one of that moment). Done on the
 * object, so that what calls the method (a key, a button, a menu, the host's controller) needs to know nothing.
 */
export function repeats<T extends object>(repeat: Repeat<T>, editor: T) {
  return <K extends keyof T>(name: K, given: (...a: Method<T, K>) => unknown[] = (...a) => a) => {
    const run = editor[name] as (...a: unknown[]) => unknown
    editor[name] = ((...a: Method<T, K>) => repeat.command((on) => (on[name] as (...a: unknown[]) => unknown)(...given(...a)), () => run.apply(editor, a))) as T[K]
  }
}
