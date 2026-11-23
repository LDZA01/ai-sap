"""Import completed and uncertain MIRO posting attempts into a stopped queue."""

import argparse
from pathlib import Path

from app.task_queue import TaskQueue


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('test_database', type=Path)
    args = parser.parse_args()
    queue = TaskQueue(Path(__file__).resolve().parents[2])
    queue.root.mkdir(exist_ok=True)
    queue.owner.acquire()
    try:
        queue.store.initialize()
        count = queue.store.import_miro_post_history(args.test_database)
    finally:
        queue.owner.release()
    print(f'Imported {count} MIRO posting records.')


if __name__ == '__main__':
    main()
