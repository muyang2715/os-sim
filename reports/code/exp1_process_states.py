"""实验一：包含挂起状态的进程状态转换模拟"""

MEM_LIMIT = 512

# 7种进程状态
NEW = "创建"
READY_ACT = "活动就绪"
READY_SUSP = "静止就绪"
RUNNING = "执行"
BLOCK_ACT = "活动阻塞"
BLOCK_SUSP = "静止阻塞"
DONE = "终止"

ALL_STATES = [NEW, READY_ACT, READY_SUSP, RUNNING, BLOCK_ACT, BLOCK_SUSP, DONE]

# 合法状态转换及触发条件
RULES = {
    (NEW, READY_ACT): "内存充足",
    (NEW, READY_SUSP): "内存不足，直接挂起",
    (READY_ACT, RUNNING): "调度选中",
    (RUNNING, READY_ACT): "时间片用完/被抢占",
    (RUNNING, BLOCK_ACT): "请求 I/O",
    (RUNNING, READY_SUSP): "运行态被挂起",
    (RUNNING, DONE): "运行结束",
    (BLOCK_ACT, READY_ACT): "I/O 完成",
    (READY_ACT, READY_SUSP): "内存紧张，挂起换出",
    (READY_SUSP, READY_ACT): "内存充足，激活换入",
    (BLOCK_ACT, BLOCK_SUSP): "内存紧张，挂起换出",
    (BLOCK_SUSP, BLOCK_ACT): "内存充足，激活换入",
    (BLOCK_SUSP, READY_SUSP): "外存等待事件完成",
}


class PCB:
    def __init__(self, pid, name, mem, prio=5):
        self.pid = pid
        self.name = name
        self.mem = mem
        self.prio = prio
        self.state = NEW


procs = []
next_pid = 1


def mem_used():
    in_mem = (READY_ACT, RUNNING, BLOCK_ACT)
    return sum(p.mem for p in procs if p.state in in_mem)


def find_proc(pid):
    for p in procs:
        if p.pid == pid:
            return p
    return None


def create_proc(name, mem=128, prio=5):
    global next_pid
    p = PCB(next_pid, name, mem, prio)
    next_pid += 1
    procs.append(p)
    print(f"新建 {p.name}(PID={p.pid}, {p.mem}MB)")
    if mem_used() + p.mem <= MEM_LIMIT:
        change_state(p.pid, READY_ACT)
    else:
        change_state(p.pid, READY_SUSP)
    return p


def show_all():
    print(f"\n当前主存占用: {mem_used()}/{MEM_LIMIT} MB")
    print(f"{'PID':<4} {'名称':<8} {'优先级':<6} {'内存':<8} {'状态'}")
    print("-" * 42)
    for p in procs:
        print(f"{p.pid:<4} {p.name:<8} {p.prio:<6} {p.mem:<6}MB {p.state}")
    print()


def change_state(pid, target):
    p = find_proc(pid)
    if not p:
        print(f"找不到 PID={pid}")
        return False
    key = (p.state, target)
    if key not in RULES:
        print(f"[非法] {p.name} 不能从 {p.state} 直接变成 {target}")
        return False
    # 同一时间只允许一个进程在执行态
    if target == RUNNING:
        for other in procs:
            if other.state == RUNNING and other.pid != pid:
                other.state = READY_ACT
                print(f"  {other.name} 被抢占 -> 活动就绪")
    old = p.state
    p.state = target
    print(f"  {p.name}: {old} -> {target} ({RULES[key]})")
    return True


def on_mem_low():
    print(f"\n-- 模拟内存紧张 ({mem_used()}/{MEM_LIMIT}MB) --")
    # 优先把活动阻塞换出，不够再把低优先级的活动就绪换出
    for p in procs:
        if p.state == BLOCK_ACT:
            change_state(p.pid, BLOCK_SUSP)
    for p in sorted(procs, key=lambda x: x.prio):
        if p.state == READY_ACT and mem_used() > MEM_LIMIT // 2:
            change_state(p.pid, READY_SUSP)


def on_mem_ok():
    print(f"\n-- 模拟内存充足 ({mem_used()}/{MEM_LIMIT}MB) --")
    # 优先把静止就绪换回内存，再考虑静止阻塞
    for p in sorted(procs, key=lambda x: -x.prio):
        if p.state == READY_SUSP and mem_used() + p.mem <= MEM_LIMIT:
            change_state(p.pid, READY_ACT)
    for p in sorted(procs, key=lambda x: -x.prio):
        if p.state == BLOCK_SUSP and mem_used() + p.mem <= MEM_LIMIT:
            change_state(p.pid, BLOCK_ACT)


def auto_demo():
    global procs, next_pid
    procs = []
    next_pid = 1

    p1 = create_proc("p1", 192, prio=8)
    p2 = create_proc("p2", 192, prio=6)
    p3 = create_proc("p3", 192, prio=3)  # 前两个占了384MB，p3塞不进512MB，直接进静止就绪
    show_all()

    change_state(p1.pid, RUNNING)
    change_state(p1.pid, BLOCK_ACT)      # p1 等 I/O
    change_state(p2.pid, RUNNING)
    on_mem_low()                         # p1 活动阻塞 -> 静止阻塞
    change_state(p1.pid, READY_SUSP)     # 挂起期间 I/O 好了 -> 静止就绪
    change_state(p2.pid, DONE)           # p2 跑完释放 192MB
    on_mem_ok()                          # p1、p3 依次激活回内存
    change_state(p1.pid, RUNNING)
    change_state(p1.pid, DONE)
    show_all()


def menu():
    while True:
        print("1.新建进程  2.查看状态  3.手动转换  4.内存紧张  5.内存充足  6.自动演示  0.退出")
        try:
            op = input("> ").strip()
        except EOFError:
            break
        if op == "0":
            break
        elif op == "1":
            name = input("进程名: ").strip() or f"p{next_pid}"
            mem = int(input("内存(MB, 默认128): ").strip() or "128")
            prio = int(input("优先级(默认5): ").strip() or "5")
            create_proc(name, mem, prio)
        elif op == "2":
            show_all()
        elif op == "3":
            show_all()
            pid = int(input("PID: ").strip())
            for i, s in enumerate(ALL_STATES, 1):
                print(f"{i}.{s}", end="  ")
            print()
            idx = int(input("目标状态编号: ").strip())
            if 1 <= idx <= len(ALL_STATES):
                change_state(pid, ALL_STATES[idx - 1])
        elif op == "4":
            on_mem_low()
        elif op == "5":
            on_mem_ok()
        elif op == "6":
            auto_demo()


if __name__ == "__main__":
    import sys
    if "--auto" in sys.argv:
        auto_demo()
    else:
        menu()
