from __future__ import annotations

import random
import re
import time
from decimal import Decimal, InvalidOperation, ROUND_DOWN
from urllib.parse import parse_qs, urlparse
from concurrent.futures import FIRST_COMPLETED, Future, ThreadPoolExecutor, wait
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

import requests
from eth_account import Account
from openpyxl import Workbook, load_workbook
from web3 import Web3
from web3.middleware import ExtraDataToPOAMiddleware
from xauth_helper import XAuth


BASE_URL = "https://inception.dachain.io"
CSRF_URL = f"{BASE_URL}/csrf/"
LOGIN_URL = f"{BASE_URL}/api/auth/wallet/"
PROFILE_URL = f"{BASE_URL}/api/inception/profile/"
CLAIM_BADGE_URL = f"{BASE_URL}/api/inception/claim-badge/"
CLAIM_FLASH_BADGE_URL = f"{BASE_URL}/api/inception/flash-badge/claim/"
NFT_CLAIM_SIGNATURE_URL = f"{BASE_URL}/api/inception/nft/claim-signature/"
NFT_CONFIRM_MINT_URL = f"{BASE_URL}/api/inception/nft/confirm-mint/"
CLAIM_FAUCET_URL = f"{BASE_URL}/api/inception/faucet/"
CRATE_OPEN_URL = f"{BASE_URL}/api/inception/crate/open/"
COMPLETE_TASK_URL = f"{BASE_URL}/api/inception/task/"
VISIT_FAUCET_URL = f"{BASE_URL}/api/inception/visit/faucet/"
VISIT_LEADERBOARD_URL = f"{BASE_URL}/api/inception/visit/leaderboard/"
VISIT_EXPLORER_URL = f"{BASE_URL}/api/inception/visit/explorer/"
X_START_URL = f"{BASE_URL}/api/inception/x/start/"
X_CALLBACK_URL = f"{BASE_URL}/api/inception/x/callback/"
EXCHANGE_CONFIRM_BURN_URL = f"{BASE_URL}/api/inception/exchange/confirm-burn/"
EXCHANGE_CONFIRM_STAKE_URL = f"{BASE_URL}/api/inception/exchange/confirm-stake/"
EXCHANGE_RECOVER_BURNS_URL = f"{BASE_URL}/api/inception/exchange/recover-burns/"
ADDRESS_RE = re.compile(r"^0x[a-fA-F0-9]{40}$")

DAC_RPC_URL = "https://rpctest.dachain.tech"
DAC_CHAIN_ID = 21894
DAC_EXCHANGE_CONTRACT = "0x3691A78bE270dB1f3b1a86177A8f23F89A8Cef24"
DAC_RANK_NFT_CONTRACT = "0xB36ab4c2Bd6aCfC36e9D6c53F39F4301901Bd647"
QE_PER_DACC = Decimal("1000")
WEI_PER_ETHER = Decimal("1000000000000000000")
EXCHANGE_CONFIRM_TIMEOUT_SECONDS = 90
CONFIRM_RETRY_INTERVAL_SECONDS = 3
GAS_PRICE_MULTIPLIER = Decimal("1.2")
GAS_LIMIT_MULTIPLIER = Decimal("1.2")
DAC_EXCHANGE_ABI = [
    {
        "type": "function",
        "name": "burnForQE",
        "stateMutability": "payable",
        "inputs": [],
        "outputs": [],
    },
    {
        "type": "function",
        "name": "stake",
        "stateMutability": "payable",
        "inputs": [],
        "outputs": [],
    },
    {
        "type": "function",
        "name": "unstake",
        "stateMutability": "nonpayable",
        "inputs": [{"name": "amount", "type": "uint256"}],
        "outputs": [],
    },
    {
        "type": "function",
        "name": "claimFees",
        "stateMutability": "nonpayable",
        "inputs": [],
        "outputs": [],
    },
    {
        "type": "function",
        "name": "pendingFees",
        "stateMutability": "view",
        "inputs": [{"name": "user", "type": "address"}],
        "outputs": [{"name": "", "type": "uint256"}],
    },
    {
        "type": "function",
        "name": "lps",
        "stateMutability": "view",
        "inputs": [{"name": "", "type": "address"}],
        "outputs": [
            {"name": "staked", "type": "uint256"},
            {"name": "rewardDebt", "type": "uint256"},
        ],
    },
]

DAC_RANK_NFT_ABI = [
    {
        "name": "claimRank",
        "type": "function",
        "stateMutability": "nonpayable",
        "inputs": [
            {"name": "rankId", "type": "uint8"},
            {"name": "signature", "type": "bytes"},
        ],
        "outputs": [],
    },
    {
        "name": "hasMinted",
        "type": "function",
        "stateMutability": "view",
        "inputs": [
            {"name": "", "type": "address"},
            {"name": "", "type": "uint8"},
        ],
        "outputs": [{"name": "", "type": "bool"}],
    },
]

RANK_BADGE_ORDER = [
    "rank_cadet",
    "rank_commando",
    "rank_seal",
    "rank_shadow",
    "rank_vanguard",
    "rank_sentinel",
    "rank_sovereign",
    "rank_warrior",
    "rank_architect",
    "rank_interceptor",
    "rank_phantom",
    "rank_cipher",
    "rank_crown",
]

RANK_BADGE_NAMES = {
    "rank_cadet": "Cadet",
    "rank_commando": "Commando",
    "rank_seal": "Seal",
    "rank_shadow": "Shadow Unit",
    "rank_vanguard": "Vanguard",
    "rank_sentinel": "Sentinel",
    "rank_sovereign": "Sovereign",
    "rank_warrior": "Warrior",
    "rank_architect": "Architect",
    "rank_interceptor": "Interceptor",
    "rank_phantom": "Phantom",
    "rank_cipher": "Cipher",
    "rank_crown": "Crown",
}

ONE_TIME_SOCIAL_TASKS = [
    {
        "label": "关注X",
        "reward": 200,
        "kind": "trust",
        "task_key": "x_follow",
        "badge_key": "sys_x_follow",
        "profile_flag": "x_followed",
    },
    {
        "label": "加入Telegram",
        "reward": 100,
        "kind": "trust",
        "task_key": "telegram",
        "badge_key": "",
        "profile_flag": "telegram_joined",
    },
    {
        "label": "水分检查",
        "reward": 25,
        "kind": "visit",
        "visit_url": VISIT_FAUCET_URL,
        "badge_key": "exp_faucet",
        "profile_flag": "",
    },
    {
        "label": "球探",
        "reward": 25,
        "kind": "visit",
        "visit_url": VISIT_LEADERBOARD_URL,
        "badge_key": "exp_leaderboard",
        "profile_flag": "",
    },
    {
        "label": "街区侦探",
        "reward": 50,
        "kind": "visit_external",
        "visit_url": VISIT_EXPLORER_URL,
        "badge_key": "exp_explorer",
        "profile_flag": "",
    },
]

DEFAULT_HEADERS = {
    "accept": "application/json, text/plain, */*",
    "accept-language": "zh-CN,zh;q=0.9,en;q=0.8,en-GB;q=0.7,en-US;q=0.6",
    "content-type": "application/json",
    "origin": BASE_URL,
    "referer": f"{BASE_URL}/",
    "sec-ch-ua": '"Microsoft Edge";v="147", "Not.A/Brand";v="8", "Chromium";v="147"',
    "sec-ch-ua-mobile": "?0",
    "sec-ch-ua-platform": '"Windows"',
    "sec-fetch-dest": "empty",
    "sec-fetch-mode": "cors",
    "sec-fetch-site": "same-origin",
    "user-agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/147.0.0.0 Safari/537.36 Edg/147.0.0.0"
    ),
}

PER_PROXY_TIMEOUT_SECONDS = 12
RETRY_SLEEP_SECONDS = 1


@dataclass
class DacEntry:
    index: str
    address: str
    private_key: str
    twitter_token: str


@dataclass
class DacTaskResult:
    index: str
    address: str
    success: bool
    message: str
    attempts: int = 0
    created: bool | None = None
    qe_balance: int | float | None = None
    username: str | None = None
    profile: dict | None = None
    proxy: str | None = None


def _flash_badge_status_message(flash_badge: dict | None) -> str:
    state = str((flash_badge or {}).get("state") or "").strip().lower()
    messages = {
        "live": "可领取",
        "claimed_active": "已领取 30 DAYS OF INCEPTION 徽章",
        "claimed_expired": "已领取 30 DAYS OF INCEPTION 徽章（倍率已过期）",
        "missed": "30 DAYS OF INCEPTION 徽章领取窗口已错过",
        "inactive": "没有可领取的 30 DAYS OF INCEPTION 徽章",
    }
    return messages.get(state, "没有可领取的 30 DAYS OF INCEPTION 徽章")


def _error_text_from_payload(payload: object, fallback: str = "") -> str:
    if isinstance(payload, dict):
        for key in ("error", "message", "detail"):
            value = payload.get(key)
            if value not in (None, ""):
                return str(value).strip()
        return str(payload).strip() or fallback
    return str(payload).strip() or fallback


def _rank_badge_label(rank_key: str) -> str:
    return RANK_BADGE_NAMES.get(rank_key, rank_key)


def _collect_unminted_rank_badges(profile_data: dict) -> list[tuple[str, str]]:
    earned_badges = profile_data.get("badges") or []
    earned_by_key: dict[str, dict] = {}
    for badge in earned_badges:
        key = str(badge.get("badge__key") or "").strip()
        if key:
            earned_by_key[key] = badge

    unminted: list[tuple[str, str]] = []
    for rank_key in RANK_BADGE_ORDER:
        badge = earned_by_key.get(rank_key)
        if not badge:
            continue
        nft_tx_hash = str(badge.get("nft_tx_hash") or "").strip()
        if nft_tx_hash:
            continue
        label = str(badge.get("badge__name") or "").strip() or _rank_badge_label(rank_key)
        unminted.append((rank_key, label))
    return unminted


def _collect_badge_keys(profile_data: dict) -> set[str]:
    earned_badges = profile_data.get("badges") or []
    badge_keys: set[str] = set()
    for badge in earned_badges:
        key = str(badge.get("badge__key") or badge.get("key") or "").strip()
        if key:
            badge_keys.add(key)
    return badge_keys


def _is_truthy_flag(value: object) -> bool:
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value != 0
    if isinstance(value, str):
        return value.strip().lower() in {"1", "true", "yes", "ok"}
    return False


def format_seconds_left(seconds_left: int | float) -> str:
    total = max(0, int(seconds_left))
    hours = total // 3600
    minutes = (total % 3600) // 60
    seconds = total % 60
    return f"{hours:02d}:{minutes:02d}:{seconds:02d}"


def create_dac_template(output_path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "wallets"
    sheet.append(["index", "evmAddress", "evmPrivateKey", "twitterToken"])
    workbook.save(output_path)


def normalize_address(value: str) -> str:
    address = value.strip()
    if not ADDRESS_RE.fullmatch(address):
        raise ValueError(f"钱包地址格式不正确: {value}")
    return address


def normalize_private_key(value: str) -> str:
    key = value.strip()
    if not key:
        raise ValueError("私钥为空")
    if not key.startswith("0x"):
        key = "0x" + key
    return key


def load_dac_wallets_from_xlsx(file_path: Path) -> list[DacEntry]:
    workbook = load_workbook(file_path, read_only=True, data_only=True)
    sheet = workbook.active
    rows = list(sheet.iter_rows(values_only=True))
    workbook.close()

    if not rows:
        raise ValueError("Excel 文件为空")

    headers = [str(cell).strip() if cell is not None else "" for cell in rows[0]]
    if headers[:4] != ["index", "evmAddress", "evmPrivateKey", "twitterToken"]:
        raise ValueError("表头必须为 index, evmAddress, evmPrivateKey, twitterToken")

    entries: list[DacEntry] = []
    for row_no, row in enumerate(rows[1:], start=2):
        if not row or all(cell in (None, "") for cell in row[:4]):
            continue

        index = "" if row[0] is None else str(row[0]).strip()
        address = "" if row[1] is None else str(row[1]).strip()
        private_key = "" if len(row) < 3 or row[2] is None else str(row[2]).strip()
        twitter_token = "" if len(row) < 4 or row[3] is None else str(row[3]).strip()
        if not index or not address or not private_key:
            raise ValueError(f"第 {row_no} 行缺少 index、evmAddress 或 evmPrivateKey")

        normalized_address = normalize_address(address)
        normalized_key = normalize_private_key(private_key)
        derived_address = Account.from_key(normalized_key).address
        if derived_address.lower() != normalized_address.lower():
            raise ValueError(
                f"第 {row_no} 行地址与私钥不匹配，Excel 地址: {normalized_address}，推导地址: {derived_address}"
            )
        entries.append(
            DacEntry(
                index=index,
                address=derived_address,
                private_key=normalized_key,
                twitter_token=twitter_token,
            )
        )

    if not entries:
        raise ValueError("Excel 中没有可用钱包记录")

    return entries


def _expand_index_items(index_text: str) -> set[str]:
    wanted: set[str] = set()
    normalized = str(index_text or "").replace("，", ",").replace("、", ",")
    for raw_part in normalized.split(","):
        part = raw_part.strip().replace("－", "-").replace("–", "-").replace("—", "-").replace("~", "-").replace("～", "-")
        if not part:
            continue
        if "-" in part:
            start_text, end_text = [item.strip() for item in part.split("-", 1)]
            if not start_text.isdigit() or not end_text.isdigit():
                raise ValueError(f"指定序号范围格式错误: {part}")
            start, end = int(start_text), int(end_text)
            if start <= 0 or end <= 0 or start > end:
                raise ValueError(f"指定序号范围格式错误: {part}")
            wanted.update(str(index) for index in range(start, end + 1))
        else:
            wanted.add(part)
    return wanted


def _sort_index_text(items: set[str]) -> list[str]:
    return sorted(items, key=lambda value: (0, int(value)) if value.isdigit() else (1, value))


def filter_dac_entries(entries: list[DacEntry], mode: str, index_text: str = "") -> list[DacEntry]:
    if mode != "index":
        return entries

    wanted = _expand_index_items(index_text)
    if not wanted:
        raise ValueError("已选择指定序号，请输入要执行的钱包序号")

    filtered = [entry for entry in entries if entry.index in wanted]
    if not filtered:
        raise ValueError("指定序号未匹配到任何钱包")

    missing = wanted - {entry.index for entry in filtered}
    if missing:
        raise ValueError(f"以下序号未在 Excel 中找到: {', '.join(_sort_index_text(missing))}")

    return filtered


def _per_proxy_timeout(total_timeout: int, started_at: float) -> float | None:
    remaining = float(total_timeout) - (time.monotonic() - started_at)
    if remaining <= 0:
        return None
    return max(1.0, min(float(PER_PROXY_TIMEOUT_SECONDS), remaining))


def _exchange_timeout(total_timeout: int, started_at: float) -> float | None:
    remaining = float(total_timeout) - (time.monotonic() - started_at)
    if remaining <= 0:
        return None
    return max(20.0, min(180.0, remaining))


def _timed_out_message(total_timeout: int) -> str:
    return f"任务超时: {total_timeout} 秒内切换多个代理后仍未完成"


def login_dac_wallet(
    entry: DacEntry,
    retry_count: int,
    timeout: int,
    proxies: list[tuple[str, dict[str, str]]],
    proxy_offset: int = 0,
    invite_code: str = "",
) -> DacTaskResult:
    attempts = max(1, retry_count + 1)
    last_error = "未知错误"
    started_at = time.monotonic()
    last_proxy_label: str | None = None

    for attempt in range(1, attempts + 1):
        request_timeout = _exchange_timeout(timeout, started_at)
        if request_timeout is None:
            last_error = _timed_out_message(timeout)
            break

        proxy_config: dict[str, str] | None = None
        if proxies:
            last_proxy_label, proxy_config = proxies[(proxy_offset + attempt - 1) % len(proxies)]

        try:
            _session, login_data, profile_data = create_authenticated_session(
                entry.address,
                request_timeout,
                proxy_config,
                invite_code,
            )
            qe_balance = profile_data.get("qe_balance")
            username = profile_data.get("username") or profile_data.get("wallet_address")
            created = bool(login_data.get("created"))
            created_text = "新建用户" if created else "已存在用户"
            return DacTaskResult(
                index=entry.index,
                address=entry.address,
                success=True,
                message=f"登录成功 | {created_text} | QE {qe_balance}",
                attempts=attempt,
                created=created,
                qe_balance=qe_balance,
                username=username,
                profile=profile_data,
                proxy=last_proxy_label,
            )
        except Exception as exc:
            last_error = str(exc)

        if attempt < attempts:
            sleep_seconds = min(RETRY_SLEEP_SECONDS, max(0.0, float(timeout) - (time.monotonic() - started_at)))
            if sleep_seconds > 0:
                time.sleep(sleep_seconds)

    return DacTaskResult(
        index=entry.index,
        address=entry.address,
        success=False,
        message=(f"已切换代理尝试 {attempts} 次后仍失败 | {last_error}" if proxies else last_error),
        attempts=min(attempts, retry_count + 1),
        proxy=last_proxy_label,
    )


def create_authenticated_session(
    address: str,
    timeout: float,
    proxy_config: dict[str, str] | None = None,
    invite_code: str = "",
) -> tuple[requests.Session, dict, dict]:
    session = requests.Session()
    session.trust_env = False
    session.headers.update(DEFAULT_HEADERS)
    if invite_code:
        session.cookies.set("ref_code", invite_code, domain="inception.dachain.io", path="/")

    csrf_resp = session.get(
        CSRF_URL,
        headers={"accept": "application/json"},
        proxies=proxy_config,
        timeout=timeout,
    )
    csrf_resp.raise_for_status()
    csrf_token = session.cookies.get("csrftoken", "")
    if not csrf_token:
        raise RuntimeError("未获取到 csrftoken")

    login_resp = session.post(
        LOGIN_URL,
        json={"wallet_address": address},
        headers={"X-CSRFToken": csrf_token},
        proxies=proxy_config,
        timeout=timeout,
    )
    login_data = login_resp.json()
    if not login_resp.ok or not login_data.get("success"):
        raise RuntimeError(f"登录失败: {login_data}")

    profile_resp = session.get(PROFILE_URL, proxies=proxy_config, timeout=timeout)
    profile_data = profile_resp.json()
    if not profile_resp.ok:
        raise RuntimeError(f"资料获取失败: {profile_data}")
    return session, login_data, profile_data


def parse_positive_decimal(amount_text: str, field_name: str) -> Decimal:
    raw = str(amount_text or "").strip()
    if not raw:
        raise ValueError(f"{field_name}不能为空")
    try:
        value = Decimal(raw)
    except InvalidOperation as exc:
        raise ValueError(f"{field_name}格式不正确: {amount_text}") from exc
    if value <= 0:
        raise ValueError(f"{field_name}必须大于 0")
    return value


def decimal_to_wei(amount: Decimal) -> int:
    return int((amount * WEI_PER_ETHER).to_integral_value(rounding=ROUND_DOWN))


def wei_to_decimal(value_wei: int | str | Decimal, places: int = 6) -> str:
    decimal_value = (Decimal(int(value_wei)) / WEI_PER_ETHER).quantize(
        Decimal(1).scaleb(-places),
        rounding=ROUND_DOWN,
    )
    text = format(decimal_value, "f")
    return text.rstrip("0").rstrip(".") or "0"


def qe_for_burn(amount: Decimal) -> int:
    return int((amount * QE_PER_DACC).to_integral_value(rounding=ROUND_DOWN))


def response_json_or_text(response: requests.Response) -> dict | str:
    try:
        return response.json()
    except Exception:
        text = response.text.strip()
        return text or f"HTTP {response.status_code}"


def build_exchange_web3() -> Web3:
    web3 = Web3(
        Web3.HTTPProvider(
            DAC_RPC_URL,
            request_kwargs={"timeout": 30, "proxies": {"http": None, "https": None}},
        )
    )
    web3.middleware_onion.inject(ExtraDataToPOAMiddleware, layer=0)
    return web3


def build_exchange_contract(web3: Web3):
    return web3.eth.contract(address=Web3.to_checksum_address(DAC_EXCHANGE_CONTRACT), abi=DAC_EXCHANGE_ABI)


def build_rank_nft_contract(web3: Web3):
    return web3.eth.contract(address=Web3.to_checksum_address(DAC_RANK_NFT_CONTRACT), abi=DAC_RANK_NFT_ABI)


def current_gas_price_wei(web3: Web3) -> int:
    gas_price = int(web3.eth.gas_price)
    scaled = int((Decimal(gas_price) * GAS_PRICE_MULTIPLIER).to_integral_value(rounding=ROUND_DOWN))
    return max(scaled, gas_price)


def estimate_gas_limit(estimate: int) -> int:
    return max(estimate, int((Decimal(estimate) * GAS_LIMIT_MULTIPLIER).to_integral_value(rounding=ROUND_DOWN)))


def _retry_rpc_operation(operation_name: str, callback: Callable[[], object], attempts: int = 4) -> object:
    last_error = "未知错误"
    for attempt in range(1, max(1, attempts) + 1):
        try:
            return callback()
        except Exception as exc:
            last_error = str(exc)
            if attempt < attempts:
                time.sleep(RETRY_SLEEP_SECONDS)
    raise RuntimeError(f"{operation_name}失败: {last_error}")


def _wait_for_receipt_resilient(tx_hash: str, timeout: int) -> dict:
    deadline = time.monotonic() + max(10, int(timeout))
    last_error = ""
    while time.monotonic() < deadline:
        try:
            web3 = build_exchange_web3()
            receipt = web3.eth.get_transaction_receipt(tx_hash)
            if receipt:
                return receipt
        except Exception as exc:
            last_error = str(exc)
        time.sleep(1)
    if last_error:
        raise RuntimeError(f"Mint 链上确认超时: {timeout} 秒 | {last_error} | tx {tx_hash}")
    raise RuntimeError(f"Mint 链上确认超时: {timeout} 秒 | tx {tx_hash}")


def send_exchange_transaction(
    entry: DacEntry,
    timeout: int,
    tx_builder: Callable[[Web3, object, str], dict],
) -> tuple[str, dict, Web3, object]:
    web3 = build_exchange_web3()
    contract = build_exchange_contract(web3)
    sender = Web3.to_checksum_address(entry.address)
    tx = tx_builder(web3, contract, sender)
    tx.pop("maxFeePerGas", None)
    tx.pop("maxPriorityFeePerGas", None)
    tx.pop("accessList", None)
    tx.pop("type", None)
    tx.setdefault("chainId", DAC_CHAIN_ID)
    tx.setdefault("from", sender)
    tx.setdefault("nonce", web3.eth.get_transaction_count(sender))
    tx["gasPrice"] = current_gas_price_wei(web3)
    if "gas" not in tx:
        raise RuntimeError("交易缺少 gas 估算")
    signed = web3.eth.account.sign_transaction(tx, private_key=entry.private_key)
    tx_hash = web3.eth.send_raw_transaction(signed.raw_transaction).hex()
    receipt = web3.eth.wait_for_transaction_receipt(tx_hash, timeout=timeout, poll_latency=1)
    if int(receipt.status) != 1:
        raise RuntimeError(f"链上交易失败 | tx {tx_hash}")
    return tx_hash, receipt, web3, contract


def send_rank_nft_transaction(
    entry: DacEntry,
    timeout: int,
    rank_id: int,
    signature_hex: str,
) -> tuple[str, dict]:
    sender = Web3.to_checksum_address(entry.address)
    signature_text = str(signature_hex or "").strip()
    if not signature_text:
        raise RuntimeError("Mint 签名为空")
    if not signature_text.startswith("0x"):
        signature_text = "0x" + signature_text

    try:
        def estimate_call() -> tuple[Web3, object, object]:
            web3 = build_exchange_web3()
            contract = build_rank_nft_contract(web3)
            call = contract.functions.claimRank(int(rank_id), signature_text)
            estimate = call.estimate_gas({"from": sender})
            return web3, contract, call, int(estimate)

        web3, _contract, call, estimate = _retry_rpc_operation("Mint 预估 gas", estimate_call, attempts=4)
    except Exception as exc:
        raise RuntimeError(f"Mint 预估 gas 失败: {exc}") from exc

    try:
        def send_call() -> str:
            current_nonce = web3.eth.get_transaction_count(sender)
            tx = call.build_transaction(
                {
                    "chainId": DAC_CHAIN_ID,
                    "from": sender,
                    "nonce": current_nonce,
                    "gasPrice": current_gas_price_wei(web3),
                    "gas": estimate_gas_limit(int(estimate)),
                }
            )
            signed = web3.eth.account.sign_transaction(tx, private_key=entry.private_key)
            return web3.eth.send_raw_transaction(signed.raw_transaction).hex()

        tx_hash = _retry_rpc_operation("Mint 发送交易", send_call, attempts=4)
    except Exception as exc:
        raise RuntimeError(f"Mint 发送交易失败: {exc}") from exc

    try:
        receipt = _wait_for_receipt_resilient(tx_hash, timeout)
    except Exception as exc:
        raise RuntimeError(f"Mint 链上确认超时: {timeout} 秒 | tx {tx_hash}") from exc

    if int(receipt.status) != 1:
        raise RuntimeError(f"Mint 链上交易失败 | tx {tx_hash}")
    return tx_hash, receipt


def post_exchange_confirm_with_retry(
    session: requests.Session,
    url: str,
    tx_hash: str,
    proxy_config: dict[str, str] | None,
    total_timeout: float,
) -> dict | None:
    deadline = time.monotonic() + max(6.0, total_timeout)
    last_error = ""
    while time.monotonic() < deadline:
        request_timeout = max(3.0, min(12.0, deadline - time.monotonic()))
        try:
            csrf_token = session.cookies.get("csrftoken", "")
            headers = {"X-CSRFToken": csrf_token} if csrf_token else None
            response = session.post(
                url,
                json={"tx_hash": tx_hash},
                headers=headers,
                proxies=proxy_config,
                timeout=request_timeout,
            )
            raw_data = response_json_or_text(response)
            data = raw_data if isinstance(raw_data, dict) else {"error": raw_data}
        except Exception as exc:
            last_error = str(exc)
            time.sleep(CONFIRM_RETRY_INTERVAL_SECONDS)
            continue

        if response.ok:
            return data

        error_text = str(data.get("error") or data.get("message") or data).strip()
        last_error = error_text
        lowered = error_text.lower()
        if "receipt not found" not in lowered and "not found" not in lowered and "processing" not in lowered:
            raise RuntimeError(error_text)
        time.sleep(CONFIRM_RETRY_INTERVAL_SECONDS)

    if last_error:
        raise RuntimeError(last_error)
    return None


def recover_missing_qe(
    entry: DacEntry,
    timeout: int,
    proxy_config: dict[str, str] | None = None,
) -> dict:
    request_timeout = max(20.0, min(float(timeout), 180.0))
    session, _login_data, _profile_data = create_authenticated_session(
        entry.address,
        request_timeout,
        proxy_config,
    )
    response = session.post(
        EXCHANGE_RECOVER_BURNS_URL,
        json={},
        headers={"X-CSRFToken": session.cookies.get("csrftoken", "")},
        proxies=proxy_config,
        timeout=request_timeout,
    )
    raw_data = response_json_or_text(response)
    data = raw_data if isinstance(raw_data, dict) else {"error": raw_data}
    if not response.ok:
        error_text = str(data.get("error") or data.get("message") or data).strip()
        raise RuntimeError(error_text)
    return data


def fetch_lp_snapshot(contract: object, address: str) -> tuple[int, int]:
    lp_data = contract.functions.lps(Web3.to_checksum_address(address)).call()
    staked = int(lp_data[0] if isinstance(lp_data, (list, tuple)) else lp_data.get("staked", 0))
    pending = int(contract.functions.pendingFees(Web3.to_checksum_address(address)).call())
    return staked, pending


def burn_dac_exchange(
    entry: DacEntry,
    burn_amount_text: str,
    timeout: int,
    proxy_config: dict[str, str] | None = None,
    should_recover_missing_qe: bool = False,
) -> DacTaskResult:
    burn_amount = parse_positive_decimal(burn_amount_text, "烧毁数量")

    def tx_builder(web3: Web3, contract: object, sender: str) -> dict:
        call = contract.functions.burnForQE()
        estimate = call.estimate_gas({"from": sender, "value": decimal_to_wei(burn_amount)})
        return call.build_transaction(
            {
                "from": sender,
                "value": decimal_to_wei(burn_amount),
                "gas": estimate_gas_limit(int(estimate)),
            }
        )

    tx_hash, _receipt, _web3, _contract = send_exchange_transaction(entry, timeout, tx_builder)
    confirm_data: dict | None = None
    recover_data: dict | None = None
    profile_data: dict = {}
    sync_note = "链上已成功，站内待同步"
    try:
        request_timeout = max(20.0, min(float(timeout), 180.0))
        session, _login_data, profile_data = create_authenticated_session(
            entry.address,
            request_timeout,
            proxy_config,
        )
        try:
            confirm_data = post_exchange_confirm_with_retry(
                session,
                EXCHANGE_CONFIRM_BURN_URL,
                tx_hash,
                proxy_config,
                EXCHANGE_CONFIRM_TIMEOUT_SECONDS,
            )
            if confirm_data:
                sync_note = "站内已同步"
        except Exception:
            confirm_data = None
        if should_recover_missing_qe:
            try:
                recover_data = recover_missing_qe(entry, timeout, proxy_config)
                if recover_data.get("status") == "nothing_to_recover":
                    sync_note = "已检查缺失QE，无需补发"
                elif recover_data.get("qe_credited"):
                    sync_note = f"已补发 {int(recover_data.get('qe_credited') or 0)} QE"
            except Exception as exc:
                if sync_note == "链上已成功，站内待同步":
                    sync_note = f"链上已成功，补查QE失败: {exc}"
    except Exception:
        profile_data = {}

    qe_credited = int((confirm_data or {}).get("qe_credited") or qe_for_burn(burn_amount))
    return DacTaskResult(
        index=entry.index,
        address=entry.address,
        success=True,
        message=(
            f"烧毁成功 | {burn_amount.normalize()} DACC -> {qe_credited} QE | "
            f"{sync_note} | tx {tx_hash[:10]}...{tx_hash[-6:]}"
        ),
        qe_balance=(confirm_data or {}).get("new_total") or profile_data.get("qe_balance"),
        username=profile_data.get("username") or profile_data.get("wallet_address"),
        profile={"confirm": confirm_data, "recover": recover_data, "tx_hash": tx_hash},
    )


def run_dac_qe_pool_action(
    entry: DacEntry,
    action: str,
    amount_text: str,
    timeout: int,
    proxy_config: dict[str, str] | None = None,
    pre_log_callback: Callable[[str], None] | None = None,
) -> DacTaskResult:
    normalized_action = str(action or "deposit").strip().lower()
    if normalized_action not in {"deposit", "withdraw", "claim"}:
        raise ValueError(f"未知 QE 池操作: {action}")

    amount = None
    if normalized_action in {"deposit", "withdraw"}:
        amount = parse_positive_decimal(amount_text, "数量")

    web3 = build_exchange_web3()
    contract = build_exchange_contract(web3)
    staked_before, pending_before = fetch_lp_snapshot(contract, entry.address)
    profile_data: dict = {}

    if normalized_action == "claim" and pre_log_callback:
        pre_log_callback(
            f"序号 {entry.index} | 领取前状态 | 已存款 {wei_to_decimal(staked_before)} DACC | 待领取 {wei_to_decimal(pending_before)} DACC"
        )

    def tx_builder(tx_web3: Web3, tx_contract: object, sender: str) -> dict:
        if normalized_action == "deposit":
            call = tx_contract.functions.stake()
            estimate = call.estimate_gas({"from": sender, "value": decimal_to_wei(amount)})
            return call.build_transaction(
                {
                    "from": sender,
                    "value": decimal_to_wei(amount),
                    "gas": estimate_gas_limit(int(estimate)),
                }
            )
        if normalized_action == "withdraw":
            amount_wei = decimal_to_wei(amount)
            call = tx_contract.functions.unstake(amount_wei)
            estimate = call.estimate_gas({"from": sender})
            return call.build_transaction({"from": sender, "gas": estimate_gas_limit(int(estimate))})
        call = tx_contract.functions.claimFees()
        estimate = call.estimate_gas({"from": sender})
        return call.build_transaction({"from": sender, "gas": estimate_gas_limit(int(estimate))})

    tx_hash, _receipt, _web3, _contract = send_exchange_transaction(entry, timeout, tx_builder)

    if normalized_action == "deposit":
        confirm_data = None
        try:
            request_timeout = max(20.0, min(float(timeout), 180.0))
            session, _login_data, profile_data = create_authenticated_session(
                entry.address,
                request_timeout,
                proxy_config,
            )
            try:
                confirm_data = post_exchange_confirm_with_retry(
                    session,
                    EXCHANGE_CONFIRM_STAKE_URL,
                    tx_hash,
                    proxy_config,
                    EXCHANGE_CONFIRM_TIMEOUT_SECONDS,
                )
            except Exception:
                confirm_data = None
        except Exception:
            confirm_data = None
        synced_text = "站内已同步" if confirm_data else "站内同步稍后刷新"
        return DacTaskResult(
            index=entry.index,
            address=entry.address,
            success=True,
            message=f"存款成功 | {amount.normalize()} DACC | {synced_text} | tx {tx_hash[:10]}...{tx_hash[-6:]}",
            qe_balance=profile_data.get("qe_balance"),
            username=profile_data.get("username") or profile_data.get("wallet_address"),
            profile=confirm_data or {},
        )

    if normalized_action == "withdraw":
        return DacTaskResult(
            index=entry.index,
            address=entry.address,
            success=True,
            message=f"撤回成功 | {amount.normalize()} DACC | tx {tx_hash[:10]}...{tx_hash[-6:]}",
            qe_balance=profile_data.get("qe_balance"),
            username=profile_data.get("username") or profile_data.get("wallet_address"),
            profile={"tx_hash": tx_hash},
        )

    return DacTaskResult(
        index=entry.index,
        address=entry.address,
        success=True,
        message=(
            f"领取成功 | 已存款 {wei_to_decimal(staked_before)} DACC | "
            f"待领取 {wei_to_decimal(pending_before)} DACC | tx {tx_hash[:10]}...{tx_hash[-6:]}"
        ),
        qe_balance=profile_data.get("qe_balance"),
        username=profile_data.get("username") or profile_data.get("wallet_address"),
        profile={"tx_hash": tx_hash, "stake_before": staked_before, "pending_before": pending_before},
    )


def burn_dac_exchange_with_retries(
    entry: DacEntry,
    burn_amount_text: str,
    retry_count: int,
    timeout: int,
    proxies: list[tuple[str, dict[str, str]]],
    proxy_offset: int = 0,
    should_recover_missing_qe: bool = False,
) -> DacTaskResult:
    attempts = max(1, retry_count + 1)
    last_error = "未知错误"
    started_at = time.monotonic()
    last_proxy_label: str | None = None
    for attempt in range(1, attempts + 1):
        request_timeout = _exchange_timeout(timeout, started_at)
        if request_timeout is None:
            last_error = _timed_out_message(timeout)
            break
        proxy_config: dict[str, str] | None = None
        if proxies:
            last_proxy_label, proxy_config = proxies[(proxy_offset + attempt - 1) % len(proxies)]
        try:
            result = burn_dac_exchange(
                entry,
                burn_amount_text,
                int(request_timeout),
                proxy_config,
                should_recover_missing_qe=should_recover_missing_qe,
            )
            result.attempts = attempt
            result.proxy = last_proxy_label
            return result
        except Exception as exc:
            last_error = str(exc)
        if attempt < attempts:
            time.sleep(RETRY_SLEEP_SECONDS)
    return DacTaskResult(
        index=entry.index,
        address=entry.address,
        success=False,
        message=last_error,
        attempts=min(attempts, retry_count + 1),
        proxy=last_proxy_label,
    )


def recover_missing_qe_with_retries(
    entry: DacEntry,
    retry_count: int,
    timeout: int,
    proxies: list[tuple[str, dict[str, str]]],
    proxy_offset: int = 0,
) -> DacTaskResult:
    attempts = max(1, retry_count + 1)
    last_error = "未知错误"
    started_at = time.monotonic()
    last_proxy_label: str | None = None
    for attempt in range(1, attempts + 1):
        request_timeout = _exchange_timeout(timeout, started_at)
        if request_timeout is None:
            last_error = _timed_out_message(timeout)
            break
        proxy_config: dict[str, str] | None = None
        if proxies:
            last_proxy_label, proxy_config = proxies[(proxy_offset + attempt - 1) % len(proxies)]
        try:
            data = recover_missing_qe(entry, int(request_timeout), proxy_config)
            if data.get("status") == "nothing_to_recover":
                message = "检查完成 | 当前没有缺失的QE需要补发"
            else:
                message = f"检查完成 | 已补发 {int(data.get('qe_credited') or 0)} QE"
            return DacTaskResult(
                index=entry.index,
                address=entry.address,
                success=True,
                message=message,
                attempts=attempt,
                proxy=last_proxy_label,
                profile=data,
            )
        except Exception as exc:
            last_error = str(exc)
        if attempt < attempts:
            time.sleep(RETRY_SLEEP_SECONDS)
    return DacTaskResult(
        index=entry.index,
        address=entry.address,
        success=False,
        message=last_error,
        attempts=min(attempts, retry_count + 1),
        proxy=last_proxy_label,
    )


def run_dac_qe_pool_action_with_retries(
    entry: DacEntry,
    action: str,
    amount_text: str,
    retry_count: int,
    timeout: int,
    proxies: list[tuple[str, dict[str, str]]],
    proxy_offset: int = 0,
    pre_log_callback: Callable[[str], None] | None = None,
) -> DacTaskResult:
    attempts = max(1, retry_count + 1)
    last_error = "未知错误"
    started_at = time.monotonic()
    last_proxy_label: str | None = None
    for attempt in range(1, attempts + 1):
        request_timeout = _per_proxy_timeout(timeout, started_at)
        if request_timeout is None:
            last_error = _timed_out_message(timeout)
            break
        proxy_config: dict[str, str] | None = None
        if proxies:
            last_proxy_label, proxy_config = proxies[(proxy_offset + attempt - 1) % len(proxies)]
        try:
            result = run_dac_qe_pool_action(
                entry,
                action,
                amount_text,
                int(request_timeout),
                proxy_config,
                pre_log_callback,
            )
            result.attempts = attempt
            result.proxy = last_proxy_label
            return result
        except Exception as exc:
            last_error = str(exc)
        if attempt < attempts:
            time.sleep(RETRY_SLEEP_SECONDS)
    return DacTaskResult(
        index=entry.index,
        address=entry.address,
        success=False,
        message=last_error,
        attempts=min(attempts, retry_count + 1),
        proxy=last_proxy_label,
    )


def claim_dac_badge(
    entry: DacEntry,
    retry_count: int,
    timeout: int,
    proxies: list[tuple[str, dict[str, str]]],
    proxy_offset: int = 0,
) -> DacTaskResult:
    attempts = max(1, retry_count + 1)
    last_error = "未知错误"
    started_at = time.monotonic()
    last_proxy_label: str | None = None

    for attempt in range(1, attempts + 1):
        request_timeout = _per_proxy_timeout(timeout, started_at)
        if request_timeout is None:
            last_error = _timed_out_message(timeout)
            break

        proxy_config: dict[str, str] | None = None
        if proxies:
            last_proxy_label, proxy_config = proxies[(proxy_offset + attempt - 1) % len(proxies)]

        try:
            session, _login_data, profile_data = create_authenticated_session(
                entry.address,
                request_timeout,
                proxy_config,
            )
            csrf_token = session.cookies.get("csrftoken", "")
            claim_resp = session.post(
                CLAIM_BADGE_URL,
                headers={"X-CSRFToken": csrf_token},
                proxies=proxy_config,
                timeout=request_timeout,
            )
            claim_data = claim_resp.json()
            if not claim_resp.ok or not claim_data.get("success"):
                error_message = claim_data.get("error") or claim_data.get("message") or str(claim_data)
                raise RuntimeError(error_message)

            badge_type = claim_data.get("badge_type", "")
            qe_awarded = claim_data.get("qe_awarded", 0)
            label = claim_data.get("label") or badge_type or "EARLY BADGE"
            return DacTaskResult(
                index=entry.index,
                address=entry.address,
                success=True,
                message=f"领取成功 | {label} | +{qe_awarded} QE",
                attempts=attempt,
                qe_balance=claim_data.get("new_total"),
                username=profile_data.get("username") or profile_data.get("wallet_address"),
                profile=claim_data,
                proxy=last_proxy_label,
            )
        except Exception as exc:
            last_error = str(exc)

        if attempt < attempts:
            sleep_seconds = min(RETRY_SLEEP_SECONDS, max(0.0, float(timeout) - (time.monotonic() - started_at)))
            if sleep_seconds > 0:
                time.sleep(sleep_seconds)

    return DacTaskResult(
        index=entry.index,
        address=entry.address,
        success=False,
        message=last_error,
        attempts=min(attempts, retry_count + 1),
        proxy=last_proxy_label,
    )


def claim_dac_flash_badge(
    entry: DacEntry,
    retry_count: int,
    timeout: int,
    proxies: list[tuple[str, dict[str, str]]],
    proxy_offset: int = 0,
) -> DacTaskResult:
    attempts = max(1, retry_count + 1)
    last_error = "未知错误"
    started_at = time.monotonic()
    last_proxy_label: str | None = None

    for attempt in range(1, attempts + 1):
        request_timeout = _per_proxy_timeout(timeout, started_at)
        if request_timeout is None:
            last_error = _timed_out_message(timeout)
            break

        proxy_config: dict[str, str] | None = None
        if proxies:
            last_proxy_label, proxy_config = proxies[(proxy_offset + attempt - 1) % len(proxies)]

        try:
            session, _login_data, profile_data = create_authenticated_session(
                entry.address,
                request_timeout,
                proxy_config,
            )
            flash_badge = profile_data.get("flash_badge") or {}
            flash_badge_state = str(flash_badge.get("state") or "").strip().lower()
            if flash_badge_state != "live":
                return DacTaskResult(
                    index=entry.index,
                    address=entry.address,
                    success=False,
                    message=_flash_badge_status_message(flash_badge),
                    attempts=attempt,
                    qe_balance=profile_data.get("qe_balance"),
                    username=profile_data.get("username") or profile_data.get("wallet_address"),
                    profile=profile_data,
                    proxy=last_proxy_label,
                )

            csrf_token = session.cookies.get("csrftoken", "")
            claim_resp = session.post(
                CLAIM_FLASH_BADGE_URL,
                headers={"X-CSRFToken": csrf_token},
                proxies=proxy_config,
                timeout=request_timeout,
            )
            try:
                claim_data = claim_resp.json()
            except Exception:
                claim_data = {}
            if not claim_resp.ok:
                error_message = claim_data.get("error") or claim_data.get("message") or str(claim_data or claim_resp.text)
                raise RuntimeError(error_message)

            claimed_flash_badge = claim_data.get("flash_badge") or flash_badge
            multiplier = claimed_flash_badge.get("multiplier")
            multiplier_text = f" | 倍率 {multiplier}x" if multiplier not in (None, "", 0) else ""
            return DacTaskResult(
                index=entry.index,
                address=entry.address,
                success=True,
                message=f"领取成功 | 30 DAYS OF INCEPTION 徽章{multiplier_text}",
                attempts=attempt,
                qe_balance=profile_data.get("qe_balance"),
                username=profile_data.get("username") or profile_data.get("wallet_address"),
                profile=claim_data or profile_data,
                proxy=last_proxy_label,
            )
        except Exception as exc:
            last_error = str(exc)

        if attempt < attempts:
            sleep_seconds = min(RETRY_SLEEP_SECONDS, max(0.0, float(timeout) - (time.monotonic() - started_at)))
            if sleep_seconds > 0:
                time.sleep(sleep_seconds)

    return DacTaskResult(
        index=entry.index,
        address=entry.address,
        success=False,
        message=last_error,
        attempts=min(attempts, retry_count + 1),
        proxy=last_proxy_label,
    )


def mint_dac_rank_badges(
    entry: DacEntry,
    retry_count: int,
    timeout: int,
    proxies: list[tuple[str, dict[str, str]]],
    proxy_offset: int = 0,
) -> DacTaskResult:
    attempts = max(1, retry_count + 1)
    last_error = "未知错误"
    started_at = time.monotonic()
    last_proxy_label: str | None = None

    for attempt in range(1, attempts + 1):
        request_timeout = _per_proxy_timeout(timeout, started_at)
        if request_timeout is None:
            last_error = _timed_out_message(timeout)
            break

        proxy_config: dict[str, str] | None = None
        if proxies:
            last_proxy_label, proxy_config = proxies[(proxy_offset + attempt - 1) % len(proxies)]

        try:
            session, _login_data, profile_data = create_authenticated_session(
                entry.address,
                request_timeout,
                proxy_config,
            )
            csrf_token = session.cookies.get("csrftoken", "")
            if not csrf_token:
                raise RuntimeError("未获取到 csrftoken")

            pending_badges = _collect_unminted_rank_badges(profile_data)
            if not pending_badges:
                return DacTaskResult(
                    index=entry.index,
                    address=entry.address,
                    success=False,
                    message="没有可 Mint 的 rank 徽章",
                    attempts=attempt,
                    qe_balance=profile_data.get("qe_balance"),
                    username=profile_data.get("username") or profile_data.get("wallet_address"),
                    profile=profile_data,
                    proxy=last_proxy_label,
                )

            minted_labels: list[str] = []
            minted_hashes: list[str] = []
            already_onchain_labels: list[str] = []
            for rank_key, label in pending_badges:
                sig_resp = session.post(
                    NFT_CLAIM_SIGNATURE_URL,
                    json={"rank_key": rank_key},
                    headers={"X-CSRFToken": csrf_token},
                    proxies=proxy_config,
                    timeout=request_timeout,
                )
                sig_payload = response_json_or_text(sig_resp)
                if not sig_resp.ok or not isinstance(sig_payload, dict):
                    raise RuntimeError(
                        f"{label} Mint 签名获取失败: {_error_text_from_payload(sig_payload, sig_resp.text)}"
                    )
                signature = str(sig_payload.get("signature") or "").strip()
                rank_id = sig_payload.get("rank_id")
                if not signature or rank_id in (None, ""):
                    raise RuntimeError(f"{label} Mint 签名数据不完整: {sig_payload}")

                try:
                    def check_has_minted() -> bool:
                        rank_web3 = build_exchange_web3()
                        rank_contract = build_rank_nft_contract(rank_web3)
                        return bool(
                            rank_contract.functions.hasMinted(
                                Web3.to_checksum_address(entry.address),
                                int(rank_id),
                            ).call()
                        )

                    if _retry_rpc_operation(f"{label} Mint 链上状态检查", check_has_minted, attempts=4):
                        already_onchain_labels.append(label)
                        continue
                except Exception as exc:
                    raise RuntimeError(f"{label} Mint 链上状态检查失败: {exc}") from exc

                chain_timeout = _exchange_timeout(timeout, started_at)
                if chain_timeout is None:
                    raise RuntimeError(_timed_out_message(timeout))
                tx_hash, _receipt = send_rank_nft_transaction(
                    entry=entry,
                    timeout=int(chain_timeout),
                    rank_id=int(rank_id),
                    signature_hex=signature,
                )

                confirm_timeout = _per_proxy_timeout(timeout, started_at)
                if confirm_timeout is None:
                    raise RuntimeError(_timed_out_message(timeout))
                confirm_resp = session.post(
                    NFT_CONFIRM_MINT_URL,
                    json={"rank_key": rank_key, "tx_hash": tx_hash},
                    headers={"X-CSRFToken": csrf_token},
                    proxies=proxy_config,
                    timeout=confirm_timeout,
                )
                confirm_payload = response_json_or_text(confirm_resp)
                if not confirm_resp.ok:
                    raise RuntimeError(
                        f"{label} Mint 落库失败: {_error_text_from_payload(confirm_payload, confirm_resp.text)}"
                    )

                minted_labels.append(label)
                minted_hashes.append(tx_hash)

            if not minted_labels and already_onchain_labels:
                return DacTaskResult(
                    index=entry.index,
                    address=entry.address,
                    success=False,
                    message=f"没有可 Mint 的 rank 徽章 | 链上已 Mint 但站内未同步: {' / '.join(already_onchain_labels)}",
                    attempts=attempt,
                    qe_balance=profile_data.get("qe_balance"),
                    username=profile_data.get("username") or profile_data.get("wallet_address"),
                    profile={"already_onchain": already_onchain_labels},
                    proxy=last_proxy_label,
                )

            label_text = " / ".join(minted_labels)
            tx_text = minted_hashes[-1] if minted_hashes else ""
            tx_suffix = f" | tx {tx_text[:10]}...{tx_text[-6:]}" if tx_text else ""
            sync_note = ""
            if already_onchain_labels:
                sync_note = f" | 站内未同步: {' / '.join(already_onchain_labels)}"
            return DacTaskResult(
                index=entry.index,
                address=entry.address,
                success=True,
                message=f"Mint 成功 | {label_text}{sync_note}{tx_suffix}",
                attempts=attempt,
                qe_balance=profile_data.get("qe_balance"),
                username=profile_data.get("username") or profile_data.get("wallet_address"),
                profile={"minted": minted_labels, "tx_hashes": minted_hashes, "already_onchain": already_onchain_labels},
                proxy=last_proxy_label,
            )
        except Exception as exc:
            last_error = str(exc)

        if attempt < attempts:
            sleep_seconds = min(RETRY_SLEEP_SECONDS, max(0.0, float(timeout) - (time.monotonic() - started_at)))
            if sleep_seconds > 0:
                time.sleep(sleep_seconds)

    return DacTaskResult(
        index=entry.index,
        address=entry.address,
        success=False,
        message=last_error,
        attempts=min(attempts, retry_count + 1),
        proxy=last_proxy_label,
    )


def claim_dac_faucet(
    entry: DacEntry,
    retry_count: int,
    timeout: int,
    proxies: list[tuple[str, dict[str, str]]],
    proxy_offset: int = 0,
) -> DacTaskResult:
    attempts = max(1, retry_count + 1)
    faucet_click_limit = 10
    last_error = "未知错误"
    started_at = time.monotonic()
    last_proxy_label: str | None = None

    for attempt in range(1, attempts + 1):
        request_timeout = _per_proxy_timeout(timeout, started_at)
        if request_timeout is None:
            last_error = _timed_out_message(timeout)
            break

        proxy_config: dict[str, str] | None = None
        if proxies:
            last_proxy_label, proxy_config = proxies[(proxy_offset + attempt - 1) % len(proxies)]

        try:
            session, _login_data, _profile_data = create_authenticated_session(
                entry.address,
                request_timeout,
                proxy_config,
            )
            csrf_token = session.cookies.get("csrftoken", "")
            if not csrf_token:
                raise RuntimeError("未获取到 csrftoken")

            for faucet_attempt in range(1, faucet_click_limit + 1):
                click_timeout = _per_proxy_timeout(timeout, started_at)
                if click_timeout is None:
                    last_error = _timed_out_message(timeout)
                    break

                faucet_resp = session.post(
                    CLAIM_FAUCET_URL,
                    headers={"X-CSRFToken": csrf_token},
                    proxies=proxy_config,
                    timeout=click_timeout,
                )
                faucet_data = faucet_resp.json()
                if faucet_resp.ok and faucet_data.get("success"):
                    dispense_id = faucet_data.get("dispense_id", "")
                    pending_text = f" | dispense_id {dispense_id}" if dispense_id else ""
                    return DacTaskResult(
                        index=entry.index,
                        address=entry.address,
                        success=True,
                        message=f"领取成功 | 已接受领取请求，DACC 正在发送到你的钱包{pending_text}",
                        attempts=faucet_attempt,
                        profile=faucet_data,
                        proxy=last_proxy_label,
                    )

                seconds_left = faucet_data.get("seconds_left")
                if isinstance(seconds_left, (int, float)) and seconds_left > 0:
                    return DacTaskResult(
                        index=entry.index,
                        address=entry.address,
                        success=False,
                        message=f"未到领取时间 | 剩余 {format_seconds_left(seconds_left)}",
                        attempts=faucet_attempt,
                        profile=faucet_data,
                        proxy=last_proxy_label,
                    )

                error_message = str(
                    faucet_data.get("error")
                    or faucet_data.get("message")
                    or str(faucet_data)
                ).strip()
                if error_message == "Previous faucet claim is still being processed.":
                    last_error = (
                        "领取失败 | 之前的水龙头索赔仍在处理中 | "
                        "Previous faucet claim is still being processed. | 可在稍后尝试领取"
                    )
                else:
                    last_error = f"点击 {faucet_attempt}/{faucet_click_limit} 次未成功 | {error_message}"
                if faucet_attempt < faucet_click_limit:
                    time.sleep(0.8)
        except Exception as exc:
            last_error = str(exc)

        if attempt < attempts:
            sleep_seconds = min(RETRY_SLEEP_SECONDS, max(0.0, float(timeout) - (time.monotonic() - started_at)))
            if sleep_seconds > 0:
                time.sleep(sleep_seconds)

    return DacTaskResult(
        index=entry.index,
        address=entry.address,
        success=False,
        message=last_error,
        attempts=min(attempts, retry_count + 1),
        proxy=last_proxy_label,
    )


def open_dac_crate(
    entry: DacEntry,
    retry_count: int,
    timeout: int,
    proxies: list[tuple[str, dict[str, str]]],
    proxy_offset: int = 0,
) -> DacTaskResult:
    attempts = max(1, retry_count + 1)
    last_error = "未知错误"
    started_at = time.monotonic()
    last_proxy_label: str | None = None

    for attempt in range(1, attempts + 1):
        request_timeout = _per_proxy_timeout(timeout, started_at)
        if request_timeout is None:
            last_error = _timed_out_message(timeout)
            break

        proxy_config: dict[str, str] | None = None
        if proxies:
            last_proxy_label, proxy_config = proxies[(proxy_offset + attempt - 1) % len(proxies)]

        try:
            session, _login_data, _profile_data = create_authenticated_session(
                entry.address,
                request_timeout,
                proxy_config,
            )
            csrf_token = session.cookies.get("csrftoken", "")
            if not csrf_token:
                raise RuntimeError("未获取到 csrftoken")

            open_resp = session.post(
                CRATE_OPEN_URL,
                headers={"X-CSRFToken": csrf_token},
                proxies=proxy_config,
                timeout=request_timeout,
            )
            open_data = open_resp.json()
            if not open_resp.ok:
                error_message = open_data.get("error") or open_data.get("message") or str(open_data)
                raise RuntimeError(str(error_message))

            profile_resp = session.get(PROFILE_URL, proxies=proxy_config, timeout=request_timeout)
            profile_data = profile_resp.json()
            if not profile_resp.ok:
                raise RuntimeError(f"资料获取失败: {profile_data}")

            reward = open_data.get("reward") or {}
            reward_type = str(reward.get("type") or "").strip().lower()
            reward_label = str(reward.get("label") or reward.get("name") or reward_type or "未知奖励").strip()
            reward_amount = reward.get("amount", 0)
            try:
                qe_awarded = int(float(reward_amount)) if reward_type == "qe" else 0
            except (TypeError, ValueError):
                qe_awarded = 0
            current_qe = profile_data.get("qe_balance")
            capped_text = " | 已达今日 QE 上限" if open_data.get("qe_capped") else ""
            if reward_type == "qe":
                message = f"开箱成功 | 获得QE {qe_awarded} | 当前QE {current_qe}{capped_text}"
            else:
                message = f"开箱成功 | 获得奖励 {reward_label} | 获得QE {qe_awarded} | 当前QE {current_qe}{capped_text}"

            return DacTaskResult(
                index=entry.index,
                address=entry.address,
                success=True,
                message=message,
                attempts=attempt,
                qe_balance=current_qe,
                username=profile_data.get("username") or profile_data.get("wallet_address"),
                profile=open_data,
                proxy=last_proxy_label,
            )
        except Exception as exc:
            last_error = str(exc)

        if attempt < attempts:
            sleep_seconds = min(RETRY_SLEEP_SECONDS, max(0.0, float(timeout) - (time.monotonic() - started_at)))
            if sleep_seconds > 0:
                time.sleep(sleep_seconds)

    return DacTaskResult(
        index=entry.index,
        address=entry.address,
        success=False,
        message=last_error,
        attempts=min(attempts, retry_count + 1),
        proxy=last_proxy_label,
    )


def start_dac_twitter_binding(
    session: requests.Session,
    timeout: float,
    proxy_config: dict[str, str] | None = None,
) -> tuple[str, dict[str, str]]:
    response = session.get(
        X_START_URL,
        params={"return_to": "/dashboard"},
        allow_redirects=False,
        proxies=proxy_config,
        timeout=timeout,
    )
    if response.status_code not in {301, 302}:
        raise RuntimeError(f"绑定跳转失败: HTTP {response.status_code}")
    location = response.headers.get("Location", "").strip()
    if not location:
        raise RuntimeError("未获取到绑定跳转地址")
    parsed = urlparse(location)
    params = {key: values[0] for key, values in parse_qs(parsed.query).items() if values}
    required = {"client_id", "redirect_uri", "state", "code_challenge", "code_challenge_method"}
    missing = required - set(params)
    if missing:
        raise RuntimeError(f"绑定参数缺失: {', '.join(sorted(missing))}")
    return location, params


def bind_dac_twitter(
    entry: DacEntry,
    retry_count: int,
    timeout: int,
    proxies: list[tuple[str, dict[str, str]]],
    proxy_offset: int = 0,
) -> DacTaskResult:
    attempts = max(1, retry_count + 1)
    last_error = "未知错误"
    started_at = time.monotonic()
    last_proxy_label: str | None = None

    for attempt in range(1, attempts + 1):
        request_timeout = _per_proxy_timeout(timeout, started_at)
        if request_timeout is None:
            last_error = _timed_out_message(timeout)
            break

        proxy_config: dict[str, str] | None = None
        if proxies:
            last_proxy_label, proxy_config = proxies[(proxy_offset + attempt - 1) % len(proxies)]

        try:
            session, _login_data, _profile_data = create_authenticated_session(
                entry.address,
                request_timeout,
                proxy_config,
            )
            _location, params = start_dac_twitter_binding(session, request_timeout, proxy_config)
            auth_code = XAuth(entry.twitter_token, proxies=proxy_config).oauth2(params, timeout=request_timeout)
            callback_resp = session.get(
                X_CALLBACK_URL,
                params={"state": params["state"], "code": auth_code},
                allow_redirects=False,
                proxies=proxy_config,
                timeout=request_timeout,
            )
            callback_location = callback_resp.headers.get("Location", "")
            if "x_linked=1" not in callback_location:
                if "x_error=oauth_failed" in callback_location:
                    raise RuntimeError("X 授权失败")
                raise RuntimeError(f"绑定回调异常: {callback_location or callback_resp.status_code}")
            return DacTaskResult(
                index=entry.index,
                address=entry.address,
                success=True,
                message="绑定成功 | X 已授权",
                attempts=attempt,
                proxy=last_proxy_label,
            )
        except Exception as exc:
            last_error = str(exc)

        if attempt < attempts:
            sleep_seconds = min(RETRY_SLEEP_SECONDS, max(0.0, float(timeout) - (time.monotonic() - started_at)))
            if sleep_seconds > 0:
                time.sleep(sleep_seconds)

    return DacTaskResult(
        index=entry.index,
        address=entry.address,
        success=False,
        message=last_error,
        attempts=min(attempts, retry_count + 1),
        proxy=last_proxy_label,
    )


def _complete_dac_trust_task(
    session: requests.Session,
    task_key: str,
    csrf_token: str,
    proxy_config: dict[str, str] | None,
    timeout: float,
) -> dict | str:
    response = session.post(
        COMPLETE_TASK_URL,
        json={"task": task_key},
        headers={"X-CSRFToken": csrf_token},
        proxies=proxy_config,
        timeout=timeout,
    )
    payload = response_json_or_text(response)
    if not response.ok:
        raise RuntimeError(_error_text_from_payload(payload, response.text))
    return payload


def _visit_dac_page_task(
    session: requests.Session,
    visit_url: str,
    csrf_token: str,
    proxy_config: dict[str, str] | None,
    timeout: float,
) -> dict | str:
    response = session.post(
        visit_url,
        headers={"X-CSRFToken": csrf_token},
        proxies=proxy_config,
        timeout=timeout,
    )
    payload = response_json_or_text(response)
    if not response.ok:
        raise RuntimeError(_error_text_from_payload(payload, response.text))
    return payload


def run_dac_one_time_social(
    entry: DacEntry,
    retry_count: int,
    timeout: int,
    proxies: list[tuple[str, dict[str, str]]],
    proxy_offset: int = 0,
) -> DacTaskResult:
    attempts = max(1, retry_count + 1)
    last_error = "未知错误"
    started_at = time.monotonic()
    last_proxy_label: str | None = None

    for attempt in range(1, attempts + 1):
        request_timeout = _per_proxy_timeout(timeout, started_at)
        if request_timeout is None:
            last_error = _timed_out_message(timeout)
            break

        proxy_config: dict[str, str] | None = None
        if proxies:
            last_proxy_label, proxy_config = proxies[(proxy_offset + attempt - 1) % len(proxies)]

        try:
            session, _login_data, profile_data = create_authenticated_session(
                entry.address,
                request_timeout,
                proxy_config,
            )
            csrf_token = session.cookies.get("csrftoken", "")
            badge_keys = _collect_badge_keys(profile_data)
            message_parts: list[str] = []

            for task in ONE_TIME_SOCIAL_TASKS:
                profile_flag = str(task.get("profile_flag") or "").strip()
                badge_key = str(task.get("badge_key") or "").strip()
                already_done = False
                if profile_flag:
                    already_done = _is_truthy_flag(profile_data.get(profile_flag))
                if not already_done and badge_key:
                    already_done = badge_key in badge_keys

                if already_done:
                    message_parts.append(f"{task['label']}已完成")
                    continue

                if task["kind"] == "trust":
                    _complete_dac_trust_task(
                        session=session,
                        task_key=str(task["task_key"]),
                        csrf_token=csrf_token,
                        proxy_config=proxy_config,
                        timeout=request_timeout,
                    )
                else:
                    _visit_dac_page_task(
                        session=session,
                        visit_url=str(task["visit_url"]),
                        csrf_token=csrf_token,
                        proxy_config=proxy_config,
                        timeout=request_timeout,
                    )
                message_parts.append(f"{task['label']}完成+{task['reward']} QE")

            return DacTaskResult(
                index=entry.index,
                address=entry.address,
                success=True,
                message=" ".join(message_parts) if message_parts else "一次性社交任务已全部完成",
                attempts=attempt,
                qe_balance=profile_data.get("qe_balance"),
                username=profile_data.get("username") or profile_data.get("wallet_address"),
                profile=profile_data,
                proxy=last_proxy_label,
            )
        except Exception as exc:
            last_error = str(exc)

        if attempt < attempts:
            sleep_seconds = min(RETRY_SLEEP_SECONDS, max(0.0, float(timeout) - (time.monotonic() - started_at)))
            if sleep_seconds > 0:
                time.sleep(sleep_seconds)

    return DacTaskResult(
        index=entry.index,
        address=entry.address,
        success=False,
        message=last_error,
        attempts=min(attempts, retry_count + 1),
        proxy=last_proxy_label,
    )


def _run_continuous_executor(
    filtered: list[DacEntry],
    worker_count: int,
    stop_checker: Callable[[], bool],
    submitter: Callable[[ThreadPoolExecutor, int, DacEntry], Future],
    result_handler: Callable[[DacTaskResult], None],
    stop_log_message: str | None = None,
    loop_log_callback: Callable[[str], None] | None = None,
) -> list[DacTaskResult]:
    results: list[DacTaskResult] = []
    with ThreadPoolExecutor(max_workers=worker_count) as executor:
        future_map: dict[Future, DacEntry] = {}
        next_index = 0
        stop_logged = False

        def fill_workers() -> None:
            nonlocal next_index
            while next_index < len(filtered) and len(future_map) < worker_count and not stop_checker():
                entry = filtered[next_index]
                future_map[submitter(executor, next_index, entry)] = entry
                next_index += 1

        fill_workers()
        while future_map:
            done, _pending = wait(tuple(future_map.keys()), return_when=FIRST_COMPLETED)
            for future in done:
                future_map.pop(future, None)
                result = future.result()
                results.append(result)
                result_handler(result)

            if stop_checker() and not stop_logged:
                if loop_log_callback and stop_log_message:
                    loop_log_callback(stop_log_message)
                stop_logged = True

            fill_workers()

    return results


def run_batch_dac_login(
    entries: list[DacEntry],
    mode: str,
    index_text: str,
    max_workers: int,
    retry_count: int,
    timeout: int,
    loop_count: int,
    log_callback: Callable[[str], None] | None = None,
    proxy_mode: str = "none",
    proxy_pool: list[tuple[str, dict[str, str]]] | None = None,
    invite_code: str = "",
    progress_callback: Callable[[object], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
) -> list[DacTaskResult]:
    filtered = filter_dac_entries(entries, mode, index_text)
    worker_count = max(1, min(max_workers, len(filtered)))
    stop_checker = should_stop or (lambda: False)
    effective_loop_count = max(1, loop_count)
    if progress_callback:
        progress_callback({"total": len(filtered) * effective_loop_count})

    proxies: list[tuple[str, dict[str, str]]] = []
    if proxy_mode in {"ordered", "random", "local"}:
        proxies = list(proxy_pool or [])
        if proxy_mode == "random":
            random.shuffle(proxies)

    if log_callback:
        if proxies:
            log_callback(
                f"DAC 已启用代理模式 {proxy_mode}，共 {len(proxies)} 条代理；单代理卡住超过 {PER_PROXY_TIMEOUT_SECONDS} 秒会切换。"
            )
        elif proxy_mode in {"ordered", "random", "local"}:
            log_callback("DAC 已选择代理模式，但代理池为空，将直接请求接口。")
        if invite_code:
            log_callback(f"本次登录邀请码为 {invite_code}")
        else:
            log_callback("本次登录未填写邀请码")

    final_results: dict[str, DacTaskResult] = {}
    attempt_span = max(1, retry_count + 1)
    proxy_cursor = 0
    for current_loop in range(1, effective_loop_count + 1):
        loop_proxy_base_offset = proxy_cursor
        if log_callback:
            log_callback(
                f"开始第 {current_loop}/{effective_loop_count} 轮 DAC 登录任务，共 {len(filtered)} 个钱包，并发线程数 {worker_count}"
            )

        def submitter(executor: ThreadPoolExecutor, offset: int, entry: DacEntry) -> Future:
            proxy_offset = loop_proxy_base_offset + offset * attempt_span
            if log_callback:
                proxy_text = ""
                if proxies:
                    proxy_text = f"，首个代理 {proxies[proxy_offset % len(proxies)][0]}"
                log_callback(f"DAC 正在登录序号 {entry.index} | {entry.address}{proxy_text}")
            return executor.submit(login_dac_wallet, entry, retry_count, timeout, proxies, proxy_offset, invite_code)

        round_results: list[DacTaskResult] = []

        def handle_result(result: DacTaskResult) -> None:
            round_results.append(result)
            if progress_callback:
                progress_callback({"result": result})
            if log_callback:
                status = "成功" if result.success else "失败"
                proxy_text = f" | 代理 {result.proxy}" if result.proxy else ""
                log_callback(
                    f"[{status}] 序号 {result.index} | {result.address} | 尝试 {result.attempts} 次{proxy_text} | {result.message}"
                )

        round_results = _run_continuous_executor(
            filtered=filtered,
            worker_count=worker_count,
            stop_checker=stop_checker,
            submitter=submitter,
            result_handler=handle_result,
            stop_log_message="已收到停止请求，DAC 不再派发新的钱包任务，等待当前线程收尾。",
            loop_log_callback=log_callback,
        )

        final_results = {item.index: item for item in round_results}
        proxy_cursor += len(filtered) * attempt_span
        if stop_checker():
            break

    results = list(final_results.values())
    results.sort(key=lambda item: str(item.index))
    return results


def run_batch_dac_claim_badge(
    entries: list[DacEntry],
    mode: str,
    index_text: str,
    max_workers: int,
    retry_count: int,
    timeout: int,
    loop_count: int,
    log_callback: Callable[[str], None] | None = None,
    proxy_mode: str = "none",
    proxy_pool: list[tuple[str, dict[str, str]]] | None = None,
    progress_callback: Callable[[object], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
) -> list[DacTaskResult]:
    filtered = filter_dac_entries(entries, mode, index_text)
    worker_count = max(1, min(max_workers, len(filtered)))
    stop_checker = should_stop or (lambda: False)
    effective_loop_count = max(1, loop_count)
    if progress_callback:
        progress_callback({"total": len(filtered) * effective_loop_count})

    proxies: list[tuple[str, dict[str, str]]] = []
    if proxy_mode in {"ordered", "random", "local"}:
        proxies = list(proxy_pool or [])
        if proxy_mode == "random":
            random.shuffle(proxies)

    if log_callback:
        if proxies:
            log_callback(
                f"DAC 领取徽章已启用代理模式 {proxy_mode}，共 {len(proxies)} 条代理；单代理卡住超过 {PER_PROXY_TIMEOUT_SECONDS} 秒会切换。"
            )
        elif proxy_mode in {"ordered", "random", "local"}:
            log_callback("DAC 领取徽章已选择代理模式，但代理池为空，将直接请求接口。")

    final_results: dict[str, DacTaskResult] = {}
    attempt_span = max(1, retry_count + 1)
    proxy_cursor = 0
    for current_loop in range(1, effective_loop_count + 1):
        loop_proxy_base_offset = proxy_cursor
        if log_callback:
            log_callback(
                f"开始第 {current_loop}/{effective_loop_count} 轮 DAC 领取徽章任务，共 {len(filtered)} 个钱包，并发线程数 {worker_count}"
            )

        def submitter(executor: ThreadPoolExecutor, offset: int, entry: DacEntry) -> Future:
            proxy_offset = loop_proxy_base_offset + offset * attempt_span
            return executor.submit(claim_dac_badge, entry, retry_count, timeout, proxies, proxy_offset)

        round_results: list[DacTaskResult] = []

        def handle_result(result: DacTaskResult) -> None:
            round_results.append(result)
            if progress_callback:
                progress_callback({"result": result})
            if log_callback:
                status = "成功" if result.success else "失败"
                proxy_text = f" | 代理 {result.proxy}" if result.proxy else ""
                log_callback(f"[{status}] 序号 {result.index} | 尝试 {result.attempts} 次{proxy_text} | {result.message}")

        round_results = _run_continuous_executor(
            filtered=filtered,
            worker_count=worker_count,
            stop_checker=stop_checker,
            submitter=submitter,
            result_handler=handle_result,
            stop_log_message="已收到停止请求，DAC 不再派发新的徽章任务，等待当前线程收尾。",
            loop_log_callback=log_callback,
        )

        final_results = {item.index: item for item in round_results}
        proxy_cursor += len(filtered) * attempt_span
        if stop_checker():
            break

    results = list(final_results.values())
    results.sort(key=lambda item: str(item.index))
    return results


def run_batch_dac_claim_flash_badge(
    entries: list[DacEntry],
    mode: str,
    index_text: str,
    max_workers: int,
    retry_count: int,
    timeout: int,
    loop_count: int,
    log_callback: Callable[[str], None] | None = None,
    proxy_mode: str = "none",
    proxy_pool: list[tuple[str, dict[str, str]]] | None = None,
    progress_callback: Callable[[object], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
) -> list[DacTaskResult]:
    filtered = filter_dac_entries(entries, mode, index_text)
    worker_count = max(1, min(max_workers, len(filtered)))
    stop_checker = should_stop or (lambda: False)
    effective_loop_count = max(1, loop_count)
    if progress_callback:
        progress_callback({"total": len(filtered) * effective_loop_count})

    proxies: list[tuple[str, dict[str, str]]] = []
    if proxy_mode in {"ordered", "random", "local"}:
        proxies = list(proxy_pool or [])
        if proxy_mode == "random":
            random.shuffle(proxies)

    if log_callback:
        if proxies:
            log_callback(
                f"DAC 领取 30 DAYS OF INCEPTION 徽章已启用代理模式 {proxy_mode}，共 {len(proxies)} 条代理；单代理卡住超过 {PER_PROXY_TIMEOUT_SECONDS} 秒会切换。"
            )
        elif proxy_mode in {"ordered", "random", "local"}:
            log_callback("DAC 领取 30 DAYS OF INCEPTION 徽章已选择代理模式，但代理池为空，将直接请求接口。")

    final_results: dict[str, DacTaskResult] = {}
    attempt_span = max(1, retry_count + 1)
    proxy_cursor = 0
    for current_loop in range(1, effective_loop_count + 1):
        loop_proxy_base_offset = proxy_cursor
        if log_callback:
            log_callback(
                f"开始第 {current_loop}/{effective_loop_count} 轮 DAC 领取 30 DAYS OF INCEPTION 徽章任务，共 {len(filtered)} 个钱包，并发线程数 {worker_count}"
            )

        def submitter(executor: ThreadPoolExecutor, offset: int, entry: DacEntry) -> Future:
            proxy_offset = loop_proxy_base_offset + offset * attempt_span
            return executor.submit(claim_dac_flash_badge, entry, retry_count, timeout, proxies, proxy_offset)

        round_results: list[DacTaskResult] = []

        def handle_result(result: DacTaskResult) -> None:
            round_results.append(result)
            if progress_callback:
                progress_callback({"result": result})
            if log_callback:
                status = "成功" if result.success else "失败"
                proxy_text = f" | 代理 {result.proxy}" if result.proxy else ""
                log_callback(f"[{status}] 序号 {result.index} | 尝试 {result.attempts} 次{proxy_text} | {result.message}")

        round_results = _run_continuous_executor(
            filtered=filtered,
            worker_count=worker_count,
            stop_checker=stop_checker,
            submitter=submitter,
            result_handler=handle_result,
            stop_log_message="已收到停止请求，DAC 不再派发新的 30 DAYS OF INCEPTION 徽章任务，等待当前线程收尾。",
            loop_log_callback=log_callback,
        )

        final_results = {item.index: item for item in round_results}
        proxy_cursor += len(filtered) * attempt_span
        if stop_checker():
            break

    results = list(final_results.values())
    results.sort(key=lambda item: str(item.index))
    return results


def run_batch_dac_mint_rank_badges(
    entries: list[DacEntry],
    mode: str,
    index_text: str,
    max_workers: int,
    retry_count: int,
    timeout: int,
    loop_count: int,
    log_callback: Callable[[str], None] | None = None,
    proxy_mode: str = "none",
    proxy_pool: list[tuple[str, dict[str, str]]] | None = None,
    progress_callback: Callable[[object], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
) -> list[DacTaskResult]:
    filtered = filter_dac_entries(entries, mode, index_text)
    worker_count = max(1, min(max_workers, len(filtered)))
    stop_checker = should_stop or (lambda: False)
    effective_loop_count = max(1, loop_count)
    if progress_callback:
        progress_callback({"total": len(filtered) * effective_loop_count})

    proxies: list[tuple[str, dict[str, str]]] = []
    if proxy_mode in {"ordered", "random", "local"}:
        proxies = list(proxy_pool or [])
        if proxy_mode == "random":
            random.shuffle(proxies)

    if log_callback:
        if proxies:
            log_callback(
                f"DAC 徽章 Mint 已启用代理模式 {proxy_mode}，共 {len(proxies)} 条代理；单代理卡住超过 {PER_PROXY_TIMEOUT_SECONDS} 秒会切换。"
            )
        elif proxy_mode in {"ordered", "random", "local"}:
            log_callback("DAC 徽章 Mint 已选择代理模式，但代理池为空，将直接请求接口。")

    final_results: dict[str, DacTaskResult] = {}
    attempt_span = max(1, retry_count + 1)
    proxy_cursor = 0
    for current_loop in range(1, effective_loop_count + 1):
        loop_proxy_base_offset = proxy_cursor
        if log_callback:
            log_callback(
                f"开始第 {current_loop}/{effective_loop_count} 轮 DAC 徽章 Mint 任务，共 {len(filtered)} 个钱包，并发线程数 {worker_count}"
            )

        def submitter(executor: ThreadPoolExecutor, offset: int, entry: DacEntry) -> Future:
            proxy_offset = loop_proxy_base_offset + offset * attempt_span
            return executor.submit(mint_dac_rank_badges, entry, retry_count, timeout, proxies, proxy_offset)

        round_results: list[DacTaskResult] = []

        def handle_result(result: DacTaskResult) -> None:
            round_results.append(result)
            if progress_callback:
                progress_callback({"result": result})
            if log_callback:
                status = "成功" if result.success else "失败"
                proxy_text = f" | 代理 {result.proxy}" if result.proxy else ""
                log_callback(f"[{status}] 序号 {result.index} | 尝试 {result.attempts} 次{proxy_text} | {result.message}")

        round_results = _run_continuous_executor(
            filtered=filtered,
            worker_count=worker_count,
            stop_checker=stop_checker,
            submitter=submitter,
            result_handler=handle_result,
            stop_log_message="已收到停止请求，DAC 不再派发新的徽章 Mint 任务，等待当前线程收尾。",
            loop_log_callback=log_callback,
        )

        final_results = {item.index: item for item in round_results}
        proxy_cursor += len(filtered) * attempt_span
        if stop_checker():
            break

    results = list(final_results.values())
    results.sort(key=lambda item: str(item.index))
    return results


def run_batch_dac_bind_twitter(
    entries: list[DacEntry],
    mode: str,
    index_text: str,
    max_workers: int,
    retry_count: int,
    timeout: int,
    loop_count: int,
    log_callback: Callable[[str], None] | None = None,
    proxy_mode: str = "none",
    proxy_pool: list[tuple[str, dict[str, str]]] | None = None,
    progress_callback: Callable[[object], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
) -> list[DacTaskResult]:
    filtered = filter_dac_entries(entries, mode, index_text)
    missing_token_indexes = [str(entry.index) for entry in filtered if not entry.twitter_token.strip()]
    if missing_token_indexes:
        if log_callback:
            joined_indexes = ", ".join(missing_token_indexes)
            log_callback(f"文档未填写 twitterToken | 序号: {joined_indexes}")
        return []

    worker_count = max(1, min(max_workers, len(filtered)))
    stop_checker = should_stop or (lambda: False)
    effective_loop_count = max(1, loop_count)
    if progress_callback:
        progress_callback({"total": len(filtered) * effective_loop_count})

    proxies: list[tuple[str, dict[str, str]]] = []
    if proxy_mode in {"ordered", "random", "local"}:
        proxies = list(proxy_pool or [])
        if proxy_mode == "random":
            random.shuffle(proxies)

    if log_callback:
        if proxies:
            log_callback(
                f"DAC 绑定推特已启用代理模式 {proxy_mode}，共 {len(proxies)} 条代理；单代理卡住超过 {PER_PROXY_TIMEOUT_SECONDS} 秒会切换。"
            )
        elif proxy_mode in {"ordered", "random", "local"}:
            log_callback("DAC 绑定推特已选择代理模式，但代理池为空，将直接请求接口。")

    final_results: dict[str, DacTaskResult] = {}
    attempt_span = max(1, retry_count + 1)
    proxy_cursor = 0
    for current_loop in range(1, effective_loop_count + 1):
        loop_proxy_base_offset = proxy_cursor
        if log_callback:
            log_callback(
                f"开始第 {current_loop}/{effective_loop_count} 轮 DAC 绑定推特任务，共 {len(filtered)} 个钱包，并发线程数 {worker_count}"
            )

        def submitter(executor: ThreadPoolExecutor, offset: int, entry: DacEntry) -> Future:
            proxy_offset = loop_proxy_base_offset + offset * attempt_span
            return executor.submit(bind_dac_twitter, entry, retry_count, timeout, proxies, proxy_offset)

        round_results: list[DacTaskResult] = []

        def handle_result(result: DacTaskResult) -> None:
            round_results.append(result)
            if progress_callback:
                progress_callback({"result": result})
            if log_callback:
                status = "成功" if result.success else "失败"
                proxy_text = f" | 代理 {result.proxy}" if result.proxy else ""
                log_callback(f"[{status}] 序号 {result.index} | 尝试 {result.attempts} 次{proxy_text} | {result.message}")

        round_results = _run_continuous_executor(
            filtered=filtered,
            worker_count=worker_count,
            stop_checker=stop_checker,
            submitter=submitter,
            result_handler=handle_result,
            stop_log_message="已收到停止请求，DAC 不再派发新的绑定推特任务，等待当前线程收尾。",
            loop_log_callback=log_callback,
        )
        final_results = {item.index: item for item in round_results}
        proxy_cursor += len(filtered) * attempt_span
        if stop_checker():
            break

    results = list(final_results.values())
    results.sort(key=lambda item: str(item.index))
    return results


def run_batch_dac_claim_faucet(
    entries: list[DacEntry],
    mode: str,
    index_text: str,
    max_workers: int,
    retry_count: int,
    timeout: int,
    loop_count: int,
    log_callback: Callable[[str], None] | None = None,
    proxy_mode: str = "none",
    proxy_pool: list[tuple[str, dict[str, str]]] | None = None,
    progress_callback: Callable[[object], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
) -> list[DacTaskResult]:
    filtered = filter_dac_entries(entries, mode, index_text)
    worker_count = max(1, min(max_workers, len(filtered)))
    stop_checker = should_stop or (lambda: False)
    effective_loop_count = max(1, loop_count)
    if progress_callback:
        progress_callback({"total": len(filtered) * effective_loop_count})

    proxies: list[tuple[str, dict[str, str]]] = []
    if proxy_mode in {"ordered", "random", "local"}:
        proxies = list(proxy_pool or [])
        if proxy_mode == "random":
            random.shuffle(proxies)

    if log_callback:
        if proxies:
            log_callback(
                f"DAC 领取测试币已启用代理模式 {proxy_mode}，共 {len(proxies)} 条代理；单代理卡住超过 {PER_PROXY_TIMEOUT_SECONDS} 秒会切换。"
            )
        elif proxy_mode in {"ordered", "random", "local"}:
            log_callback("DAC 领取测试币已选择代理模式，但代理池为空，将直接请求接口。")

    final_results: dict[str, DacTaskResult] = {}
    attempt_span = max(1, retry_count + 1)
    proxy_cursor = 0
    for current_loop in range(1, effective_loop_count + 1):
        loop_proxy_base_offset = proxy_cursor
        if log_callback:
            log_callback(
                f"开始第 {current_loop}/{effective_loop_count} 轮 DAC 领取测试币任务，共 {len(filtered)} 个钱包，并发线程数 {worker_count}"
            )

        def submitter(executor: ThreadPoolExecutor, offset: int, entry: DacEntry) -> Future:
            proxy_offset = loop_proxy_base_offset + offset * attempt_span
            return executor.submit(claim_dac_faucet, entry, retry_count, timeout, proxies, proxy_offset)

        round_results: list[DacTaskResult] = []

        def handle_result(result: DacTaskResult) -> None:
            round_results.append(result)
            if progress_callback:
                progress_callback({"result": result})
            if log_callback:
                status = "成功" if result.success else "失败"
                proxy_text = f" | 代理 {result.proxy}" if result.proxy else ""
                log_callback(f"[{status}] 序号 {result.index} | 尝试 {result.attempts} 次{proxy_text} | {result.message}")

        round_results = _run_continuous_executor(
            filtered=filtered,
            worker_count=worker_count,
            stop_checker=stop_checker,
            submitter=submitter,
            result_handler=handle_result,
            stop_log_message="已收到停止请求，DAC 不再派发新的领取测试币任务，等待当前线程收尾。",
            loop_log_callback=log_callback,
        )
        final_results = {item.index: item for item in round_results}
        proxy_cursor += len(filtered) * attempt_span
        if stop_checker():
            break

    results = list(final_results.values())
    results.sort(key=lambda item: str(item.index))
    return results


def run_batch_dac_open_crate(
    entries: list[DacEntry],
    mode: str,
    index_text: str,
    max_workers: int,
    retry_count: int,
    timeout: int,
    loop_count: int,
    log_callback: Callable[[str], None] | None = None,
    proxy_mode: str = "none",
    proxy_pool: list[tuple[str, dict[str, str]]] | None = None,
    progress_callback: Callable[[object], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
) -> list[DacTaskResult]:
    filtered = filter_dac_entries(entries, mode, index_text)
    worker_count = max(1, min(max_workers, len(filtered)))
    stop_checker = should_stop or (lambda: False)
    effective_loop_count = max(1, loop_count)
    if progress_callback:
        progress_callback({"total": len(filtered) * effective_loop_count})

    proxies: list[tuple[str, dict[str, str]]] = []
    if proxy_mode in {"ordered", "random", "local"}:
        proxies = list(proxy_pool or [])
        if proxy_mode == "random":
            random.shuffle(proxies)

    if log_callback:
        if proxies:
            log_callback(
                f"DAC 开箱子已启用代理模式 {proxy_mode}，共 {len(proxies)} 条代理；单代理卡住超过 {PER_PROXY_TIMEOUT_SECONDS} 秒会切换。"
            )
        elif proxy_mode in {"ordered", "random", "local"}:
            log_callback("DAC 开箱子已选择代理模式，但代理池为空，将直接请求接口。")

    final_results: dict[str, DacTaskResult] = {}
    attempt_span = max(1, retry_count + 1)
    proxy_cursor = 0
    for current_loop in range(1, effective_loop_count + 1):
        loop_proxy_base_offset = proxy_cursor
        if log_callback:
            log_callback(
                f"开始第 {current_loop}/{effective_loop_count} 轮 DAC 开箱子任务，共 {len(filtered)} 个钱包，并发线程数 {worker_count}"
            )

        def submitter(executor: ThreadPoolExecutor, offset: int, entry: DacEntry) -> Future:
            proxy_offset = loop_proxy_base_offset + offset * attempt_span
            return executor.submit(open_dac_crate, entry, retry_count, timeout, proxies, proxy_offset)

        round_results: list[DacTaskResult] = []

        def handle_result(result: DacTaskResult) -> None:
            round_results.append(result)
            if progress_callback:
                progress_callback({"result": result})
            if log_callback:
                status = "成功" if result.success else "失败"
                proxy_text = f" | 代理 {result.proxy}" if result.proxy else ""
                log_callback(f"[{status}] 序号 {result.index} | 尝试 {result.attempts} 次{proxy_text} | {result.message}")

        round_results = _run_continuous_executor(
            filtered=filtered,
            worker_count=worker_count,
            stop_checker=stop_checker,
            submitter=submitter,
            result_handler=handle_result,
            stop_log_message="已收到停止请求，DAC 不再派发新的开箱任务，等待当前线程收尾。",
            loop_log_callback=log_callback,
        )

        final_results = {item.index: item for item in round_results}
        proxy_cursor += len(filtered) * attempt_span
        if stop_checker():
            break

    results = list(final_results.values())
    results.sort(key=lambda item: str(item.index))
    return results


def run_batch_dac_one_time_social(
    entries: list[DacEntry],
    mode: str,
    index_text: str,
    max_workers: int,
    retry_count: int,
    timeout: int,
    loop_count: int,
    log_callback: Callable[[str], None] | None = None,
    proxy_mode: str = "none",
    proxy_pool: list[tuple[str, dict[str, str]]] | None = None,
    progress_callback: Callable[[object], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
) -> list[DacTaskResult]:
    filtered = filter_dac_entries(entries, mode, index_text)
    worker_count = max(1, min(max_workers, len(filtered)))
    stop_checker = should_stop or (lambda: False)
    effective_loop_count = max(1, loop_count)
    if progress_callback:
        progress_callback({"total": len(filtered) * effective_loop_count})

    proxies: list[tuple[str, dict[str, str]]] = []
    if proxy_mode in {"ordered", "random", "local"}:
        proxies = list(proxy_pool or [])
        if proxy_mode == "random":
            random.shuffle(proxies)

    if log_callback:
        if proxies:
            log_callback(
                f"DAC 一次性社交任务已启用代理模式 {proxy_mode}，共 {len(proxies)} 条代理；单代理卡住超过 {PER_PROXY_TIMEOUT_SECONDS} 秒会切换。"
            )
        elif proxy_mode in {"ordered", "random", "local"}:
            log_callback("DAC 一次性社交任务已选择代理模式，但代理池为空，将直接请求接口。")

    final_results: dict[str, DacTaskResult] = {}
    attempt_span = max(1, retry_count + 1)
    proxy_cursor = 0
    for current_loop in range(1, effective_loop_count + 1):
        loop_proxy_base_offset = proxy_cursor
        if log_callback:
            log_callback(
                f"开始第 {current_loop}/{effective_loop_count} 轮 DAC 一次性社交任务，共 {len(filtered)} 个钱包，并发线程数 {worker_count}"
            )

        def submitter(executor: ThreadPoolExecutor, offset: int, entry: DacEntry) -> Future:
            proxy_offset = loop_proxy_base_offset + offset * attempt_span
            return executor.submit(run_dac_one_time_social, entry, retry_count, timeout, proxies, proxy_offset)

        round_results: list[DacTaskResult] = []

        def handle_result(result: DacTaskResult) -> None:
            round_results.append(result)
            if progress_callback:
                progress_callback({"result": result})
            if log_callback:
                status = "成功" if result.success else "失败"
                proxy_text = f" | 代理 {result.proxy}" if result.proxy else ""
                log_callback(f"[{status}] 序号 {result.index} | 尝试 {result.attempts} 次{proxy_text} | {result.message}")

        round_results = _run_continuous_executor(
            filtered=filtered,
            worker_count=worker_count,
            stop_checker=stop_checker,
            submitter=submitter,
            result_handler=handle_result,
            stop_log_message="已收到停止请求，DAC 不再派发新的一次性社交任务，等待当前线程收尾。",
            loop_log_callback=log_callback,
        )

        final_results = {item.index: item for item in round_results}
        proxy_cursor += len(filtered) * attempt_span
        if stop_checker():
            break

    results = list(final_results.values())
    results.sort(key=lambda item: str(item.index))
    return results


def run_batch_dac_burn(
    entries: list[DacEntry],
    mode: str,
    index_text: str,
    max_workers: int,
    retry_count: int,
    timeout: int,
    loop_count: int,
    burn_amount_text: str,
    perform_burn: bool,
    perform_recover_missing_qe: bool,
    log_callback: Callable[[str], None] | None = None,
    progress_callback: Callable[[object], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
) -> list[DacTaskResult]:
    if not perform_burn and not perform_recover_missing_qe:
        raise ValueError("请至少选择烧毁 DACC 或检查缺失的QE")
    filtered = filter_dac_entries(entries, mode, index_text)
    worker_count = max(1, min(max_workers, len(filtered)))
    stop_checker = should_stop or (lambda: False)
    effective_loop_count = max(1, loop_count)
    if progress_callback:
        task_multiplier = (1 if perform_burn else 0) + (1 if perform_recover_missing_qe and not perform_burn else 0)
        progress_callback({"total": len(filtered) * effective_loop_count * max(1, task_multiplier)})

    proxies: list[tuple[str, dict[str, str]]] = []
    final_results: list[DacTaskResult] = []
    attempt_span = max(1, retry_count + 1)
    proxy_cursor = 0
    for current_loop in range(1, effective_loop_count + 1):
        if log_callback:
            log_callback(
                f"开始第 {current_loop}/{effective_loop_count} 轮 DAC 烧毁任务，共 {len(filtered)} 个钱包，并发线程数 {worker_count}"
            )
        if perform_burn:
            loop_proxy_base_offset = proxy_cursor

            def submitter(executor: ThreadPoolExecutor, offset: int, entry: DacEntry) -> Future:
                proxy_offset = loop_proxy_base_offset + offset * attempt_span
                return executor.submit(
                    burn_dac_exchange_with_retries,
                    entry,
                    burn_amount_text,
                    retry_count,
                    timeout,
                    proxies,
                    proxy_offset,
                    perform_recover_missing_qe,
                )

            round_results: list[DacTaskResult] = []

            def handle_result(result: DacTaskResult) -> None:
                round_results.append(result)
                if progress_callback:
                    progress_callback({"result": result})
                if log_callback:
                    status = "成功" if result.success else "失败"
                    proxy_text = f" | 代理 {result.proxy}" if result.proxy else ""
                    log_callback(f"[{status}] 序号 {result.index} | 尝试 {result.attempts} 次{proxy_text} | {result.message}")

            round_results = _run_continuous_executor(
                filtered=filtered,
                worker_count=worker_count,
                stop_checker=stop_checker,
                submitter=submitter,
                result_handler=handle_result,
                stop_log_message="已收到停止请求，DAC 不再派发新的烧毁任务，等待当前线程收尾。",
                loop_log_callback=log_callback,
            )
            final_results.extend(round_results)
            proxy_cursor += len(filtered) * attempt_span
            if stop_checker():
                break
        elif perform_recover_missing_qe:
            loop_proxy_base_offset = proxy_cursor

            def submitter_recover(executor: ThreadPoolExecutor, offset: int, entry: DacEntry) -> Future:
                proxy_offset = loop_proxy_base_offset + offset * attempt_span
                return executor.submit(
                    recover_missing_qe_with_retries,
                    entry,
                    retry_count,
                    timeout,
                    proxies,
                    proxy_offset,
                )

            round_results = []

            def handle_recover(result: DacTaskResult) -> None:
                round_results.append(result)
                if progress_callback:
                    progress_callback({"result": result})
                if log_callback:
                    status = "成功" if result.success else "失败"
                    proxy_text = f" | 代理 {result.proxy}" if result.proxy else ""
                    log_callback(f"[{status}] 序号 {result.index} | 尝试 {result.attempts} 次{proxy_text} | {result.message}")

            round_results = _run_continuous_executor(
                filtered=filtered,
                worker_count=worker_count,
                stop_checker=stop_checker,
                submitter=submitter_recover,
                result_handler=handle_recover,
                stop_log_message="已收到停止请求，DAC 不再派发新的缺失QE检查任务，等待当前线程收尾。",
                loop_log_callback=log_callback,
            )
            final_results.extend(round_results)
            proxy_cursor += len(filtered) * attempt_span
            if stop_checker():
                break

    final_results.sort(key=lambda item: (str(item.index), str(item.message)))
    return final_results


def run_batch_dac_qe_pool(
    entries: list[DacEntry],
    mode: str,
    index_text: str,
    max_workers: int,
    retry_count: int,
    timeout: int,
    loop_count: int,
    exchange_action: str,
    exchange_amount_text: str,
    log_callback: Callable[[str], None] | None = None,
    progress_callback: Callable[[object], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
) -> list[DacTaskResult]:
    filtered = filter_dac_entries(entries, mode, index_text)
    worker_count = max(1, min(max_workers, len(filtered)))
    stop_checker = should_stop or (lambda: False)
    effective_loop_count = max(1, loop_count)
    if progress_callback:
        progress_callback({"total": len(filtered) * effective_loop_count})

    proxies: list[tuple[str, dict[str, str]]] = []
    final_results: dict[str, DacTaskResult] = {}
    attempt_span = max(1, retry_count + 1)
    proxy_cursor = 0
    action_label = {"deposit": "存款", "withdraw": "撤回", "claim": "领取"}.get(exchange_action, exchange_action)
    for current_loop in range(1, effective_loop_count + 1):
        if log_callback:
            log_callback(
                f"开始第 {current_loop}/{effective_loop_count} 轮 DAC QE 池{action_label}任务，共 {len(filtered)} 个钱包，并发线程数 {worker_count}"
            )

        loop_proxy_base_offset = proxy_cursor

        def submitter(executor: ThreadPoolExecutor, offset: int, entry: DacEntry) -> Future:
            proxy_offset = loop_proxy_base_offset + offset * attempt_span
            return executor.submit(
                run_dac_qe_pool_action_with_retries,
                entry,
                exchange_action,
                exchange_amount_text,
                retry_count,
                timeout,
                proxies,
                proxy_offset,
                log_callback,
            )

        round_results: list[DacTaskResult] = []

        def handle_result(result: DacTaskResult) -> None:
            round_results.append(result)
            if progress_callback:
                progress_callback({"result": result})
            if log_callback:
                status = "成功" if result.success else "失败"
                proxy_text = f" | 代理 {result.proxy}" if result.proxy else ""
                log_callback(f"[{status}] 序号 {result.index} | 尝试 {result.attempts} 次{proxy_text} | {result.message}")

        round_results = _run_continuous_executor(
            filtered=filtered,
            worker_count=worker_count,
            stop_checker=stop_checker,
            submitter=submitter,
            result_handler=handle_result,
            stop_log_message="已收到停止请求，DAC 不再派发新的 QE 池任务，等待当前线程收尾。",
            loop_log_callback=log_callback,
        )
        final_results = {item.index: item for item in round_results}
        proxy_cursor += len(filtered) * attempt_span
        if stop_checker():
            break

    results = list(final_results.values())
    results.sort(key=lambda item: str(item.index))
    return results
