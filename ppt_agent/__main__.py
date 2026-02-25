"""PPTAgent CLI entry point."""

import argparse
import asyncio
import sys


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="pptagent",
        description="PPTAgent — CLI-driven PPT agent powered by Claude",
    )
    parser.add_argument(
        "--print", "-p",
        dest="one_shot",
        type=str,
        default=None,
        help="One-shot mode: execute a single instruction and exit",
    )
    parser.add_argument(
        "-o", "--output",
        type=str,
        default=None,
        help="Output file path (used with --print)",
    )
    parser.add_argument(
        "--model",
        type=str,
        default="claude-sonnet-4-20250514",
        help="Claude model to use",
    )
    return parser.parse_args()


def main():
    args = parse_args()

    if args.one_shot:
        from ppt_agent.core.agent import PPTAgent

        agent = PPTAgent(model=args.model)
        asyncio.run(agent.run_oneshot(args.one_shot, output_path=args.output))
    else:
        from ppt_agent.cli.repl import start_repl

        asyncio.run(start_repl(model=args.model))


if __name__ == "__main__":
    main()
