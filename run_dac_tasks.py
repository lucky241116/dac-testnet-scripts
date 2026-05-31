from __future__ import annotations

import argparse
import csv
import json
from pathlib import Path
from typing import Callable

from eth_account import Account

from dac_service import (
    DacEntry,
    run_batch_dac_bind_twitter,
    run_batch_dac_burn,
    run_batch_dac_claim_badge,
    run_batch_dac_claim_faucet,
    run_batch_dac_claim_flash_badge,
    run_batch_dac_login,
    run_batch_dac_mint_rank_badges,
    run_batch_dac_one_time_social,
    run_batch_dac_open_crate,
    run_batch_dac_qe_pool,
)


TASKS: dict[str, Callable[..., object]] = {
    "login": run_batch_dac_login,
    "claim-badge": run_batch_dac_claim_badge,
    "claim-flash-badge": run_batch_dac_claim_flash_badge,
    "mint-rank-badges": run_batch_dac_mint_rank_badges,
    "bind-twitter": run_batch_dac_bind_twitter,
    "claim-faucet": run_batch_dac_claim_faucet,
    "open-crate": run_batch_dac_open_crate,
    "one-time-social": run_batch_dac_one_time_social,
    "burn-dacc": run_batch_dac_burn,
    "qe-pool": run_batch_dac_qe_pool,
}


def normalize_private_key(value: str) -> str:
    private_key = value.strip()
    if not private_key:
        raise ValueError("evmPrivateKey 不能为空")
    return private_key if private_key.startswith("0x") else f"0x{private_key}"


def make_entry(row: dict[str, object], row_number: int) -> DacEntry:
    index = str(row.get("index") or row_number).strip()
    address = str(row.get("evmAddress") or row.get("address") or "").strip()
    private_key = normalize_private_key(str(row.get("evmPrivateKey") or row.get("privateKey") or ""))
    twitter_token = str(row.get("twitterToken") or "").strip()

    if not address:
        raise ValueError(f"第 {row_number} 行缺少 evmAddress")
    derived = Account.from_key(private_key).address
    if derived.lower() != address.lower():
        raise ValueError(f"第 {row_number} 行私钥和地址不匹配: {address} != {derived}")
    return DacEntry(index=index, address=address, private_key=private_key, twitter_token=twitter_token)


def load_wallets(path: Path) -> list[DacEntry]:
    suffix = path.suffix.lower()
    if suffix == ".json":
        payload = json.loads(path.read_text(encoding="utf-8"))
        if not isinstance(payload, list):
            raise ValueError("JSON 钱包文件必须是数组")
        return [make_entry(item, i) for i, item in enumerate(payload, start=1)]
    if suffix == ".csv":
        with path.open("r", encoding="utf-8-sig", newline="") as file:
            reader = csv.DictReader(file)
            return [make_entry(row, i) for i, row in enumerate(reader, start=1)]
    raise ValueError("钱包文件只支持 .json 或 .csv")


def parse_tasks(text: str) -> list[str]:
    tasks = [item.strip() for item in text.split(",") if item.strip()]
    unknown = [task for task in tasks if task not in TASKS]
    if unknown:
        raise ValueError(f"未知任务: {', '.join(unknown)}")
    return tasks


def log(message: str) -> None:
    print(message, flush=True)


def main() -> None:
    parser = argparse.ArgumentParser(description="DAC 测试网任务脚本")
    parser.add_argument("--wallets", required=True, help="钱包文件，支持 JSON/CSV")
    parser.add_argument("--tasks", required=True, help=f"任务列表，逗号分隔: {', '.join(TASKS)}")
    parser.add_argument("--indexes", default="", help="指定序号，例如 1,3,10-20；不填则全部")
    parser.add_argument("--threads", type=int, default=5)
    parser.add_argument("--retry", type=int, default=3)
    parser.add_argument("--timeout", type=int, default=60)
    parser.add_argument("--loop", type=int, default=1)
    parser.add_argument("--invite-code", default="", help="登录邀请码")
    parser.add_argument("--burn-amount", default="", help="烧毁 DACC 数量")
    parser.add_argument("--burn", action="store_true", help="执行烧毁 DACC")
    parser.add_argument("--recover-missing-qe", action="store_true", help="检查并补领缺失 QE")
    parser.add_argument("--qe-action", default="deposit", choices=["deposit", "withdraw", "claim"])
    parser.add_argument("--qe-amount", default="", help="QE 池存入或撤回数量")
    args = parser.parse_args()

    entries = load_wallets(Path(args.wallets))
    selected_tasks = parse_tasks(args.tasks)
    mode = "specified" if args.indexes else "all"

    for task in selected_tasks:
        log(f"开始任务: {task}")
        runner = TASKS[task]
        common_args = [
            entries,
            mode,
            args.indexes,
            args.threads,
            args.retry,
            args.timeout,
            args.loop,
        ]
        if task == "login":
            runner(*common_args, log_callback=log, invite_code=args.invite_code)
        elif task == "burn-dacc":
            runner(
                *common_args,
                burn_amount_text=args.burn_amount,
                perform_burn=args.burn,
                perform_recover_missing_qe=args.recover_missing_qe,
                log_callback=log,
            )
        elif task == "qe-pool":
            runner(
                *common_args,
                exchange_action=args.qe_action,
                exchange_amount_text=args.qe_amount,
                log_callback=log,
            )
        else:
            runner(*common_args, log_callback=log)


if __name__ == "__main__":
    main()
