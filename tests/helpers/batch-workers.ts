import { readFileSync, readdirSync } from "node:fs"

/** 일부 Linux 환경은 /proc/<pid>/task/<pid>/children 을 제공하지 않는다.
 * 부모 PID와 내부 명령이 모두 맞는 변환 작업 프로세스만 고른다. */
export function batchWorkers(parent: number): number[] {
  const workers: number[] = []
  for (const name of readdirSync("/proc")) {
    if (!/^\d+$/.test(name)) continue
    try {
      const stat = readFileSync(`/proc/${name}/stat`, "utf8")
      // 명령 이름 안에도 공백이나 닫는 괄호가 있을 수 있다. 뒤의 두 필드는 상태와 부모 PID다.
      const [, ppid] = stat.slice(stat.lastIndexOf(") ") + 2).split(" ", 2)
      if (Number(ppid) !== parent) continue
      const args = readFileSync(`/proc/${name}/cmdline`, "utf8").split("\0")
      if (args.includes("__convert-worker")) workers.push(Number(name))
    } catch { /* 검사 중 종료된 프로세스 */ }
  }
  return workers
}
