"""
实验 3：经典进程同步问题的解决
任务 1：生产者-消费者问题
任务 2：哲学家就餐问题（奇偶破环避免死锁）
任务 3：读者-写者问题（读写公平，防止写者饥饿）
"""
from __future__ import annotations

import threading
import time
from collections import deque


def task1_producer_consumer() -> None:
    print("=== 任务 1：生产者-消费者问题 (容量=4) ===")
    buf = deque()
    empty = threading.Semaphore(4)
    full = threading.Semaphore(0)
    mutex = threading.Semaphore(1)

    def producer(pid: int) -> None:
        for i in range(3):
            item = f"P{pid}-Item{i+1}"
            empty.acquire()   # P(empty) 必须在 P(mutex) 之前
            mutex.acquire()   # P(mutex)
            buf.append(item)
            print(f"  [生产] 生产者{pid} 放入 {item} | 缓冲={len(buf)}/4")
            mutex.release()
            full.release()
            time.sleep(0.02)

    def consumer(cid: int) -> None:
        for _ in range(3):
            full.acquire()
            mutex.acquire()
            item = buf.popleft()
            print(f"  [消费] 消费者{cid} 取出 {item} | 缓冲={len(buf)}/4")
            mutex.release()
            empty.release()
            time.sleep(0.03)

    ts = [threading.Thread(target=producer, args=(1,)), threading.Thread(target=producer, args=(2,)),
          threading.Thread(target=consumer, args=(1,)), threading.Thread(target=consumer, args=(2,))]
    for t in ts:
        t.start()
    for t in ts:
        t.join()
    print("生产者-消费者同步完成，无死锁、无缓冲溢出。\n")


def task2_dining_philosophers() -> None:
    print("=== 任务 2：哲学家就餐问题 (5位哲学家，奇偶破环防死锁) ===")
    chopsticks = [threading.Semaphore(1) for _ in range(5)]
    meals = [0] * 5

    def philosopher(i: int) -> None:
        left, right = i, (i + 1) % 5
        first, second = (left, right) if i % 2 == 1 else (right, left)
        for _ in range(2):
            chopsticks[first].acquire()
            chopsticks[second].acquire()
            meals[i] += 1
            print(f"  [就餐] 哲学家 P{i} 持有筷子 C{first}, C{second} (第 {meals[i]} 餐)")
            time.sleep(0.02)
            chopsticks[second].release()
            chopsticks[first].release()

    ts = [threading.Thread(target=philosopher, args=(i,)) for i in range(5)]
    for t in ts:
        t.start()
    for t in ts:
        t.join()
    print(f"所有哲学家安全就餐完毕，各人进餐次数: {meals}\n")


def task3_readers_writers() -> None:
    print("=== 任务 3：读者-写者问题 (读写公平策略 w=1，消除写者饥饿) ===")
    rw = threading.Semaphore(1)
    mutex = threading.Semaphore(1)
    w = threading.Semaphore(1)  # 公平队列锁
    read_count = 0
    doc_version = 0

    def reader(rid: int) -> None:
        nonlocal read_count
        w.acquire()
        mutex.acquire()
        if read_count == 0:
            rw.acquire()
        read_count += 1
        mutex.release()
        w.release()

        print(f"  [读] 读者 R{rid} 读取文档 v{doc_version} (当前并发读者={read_count})")
        time.sleep(0.03)

        mutex.acquire()
        read_count -= 1
        if read_count == 0:
            rw.release()
        mutex.release()

    def writer(wid: int) -> None:
        nonlocal doc_version
        w.acquire()
        rw.acquire()
        doc_version += 1
        print(f"  [写] 写者 W{wid} 独占写入文档 -> 更新为 v{doc_version}")
        time.sleep(0.03)
        rw.release()
        w.release()

    ts = [
        threading.Thread(target=reader, args=(1,)),
        threading.Thread(target=reader, args=(2,)),
        threading.Thread(target=writer, args=(1,)),
        threading.Thread(target=reader, args=(3,)),
        threading.Thread(target=writer, args=(2,)),
    ]
    for t in ts:
        t.start()
        time.sleep(0.005)
    for t in ts:
        t.join()
    print(f"读者-写者全部完成，最终文档版本 v{doc_version}，写者无饥饿。")


if __name__ == "__main__":
    task1_producer_consumer()
    task2_dining_philosophers()
    task3_readers_writers()
