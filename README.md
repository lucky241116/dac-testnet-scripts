# DAC 测试网脚本

这是 DAC 测试网任务脚本的开源版，只保留可运行源码和示例配置，不包含私钥、钱包表格、代理、登录 token 或打包后的软件文件。

## 支持任务

- `login`: 钱包登录，可选邀请码
- `claim-badge`: 领取基础徽章
- `claim-flash-badge`: 领取 30 DAYS OF INCEPTION 徽章
- `mint-rank-badges`: Mint Rank NFT 徽章
- `bind-twitter`: 绑定 X/Twitter
- `claim-faucet`: 领取测试币
- `open-crate`: 开箱
- `one-time-social`: 一次性社交/访问任务
- `burn-dacc`: 烧毁 DACC 或检查缺失 QE
- `qe-pool`: QE 池存入、撤回或领取

## 安装

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

## 钱包文件

复制 `wallets.example.json` 为 `wallets.json`，填入自己的钱包信息：

```json
[
  {
    "index": "1",
    "evmAddress": "0x...",
    "evmPrivateKey": "0x...",
    "twitterToken": ""
  }
]
```

也可以使用 CSV，表头为：

```csv
index,evmAddress,evmPrivateKey,twitterToken
```

`twitterToken` 只在 `bind-twitter` 任务中需要。

## 运行示例

全部钱包执行登录和领取测试币：

```bash
python run_dac_tasks.py --wallets wallets.json --tasks login,claim-faucet --threads 5
```

指定序号范围：

```bash
python run_dac_tasks.py --wallets wallets.json --tasks claim-faucet --indexes 1,3,10-20
```

带邀请码登录：

```bash
python run_dac_tasks.py --wallets wallets.json --tasks login --invite-code YOUR_INVITE_CODE
```

烧毁 DACC：

```bash
python run_dac_tasks.py --wallets wallets.json --tasks burn-dacc --burn --burn-amount 0.01
```

检查缺失 QE：

```bash
python run_dac_tasks.py --wallets wallets.json --tasks burn-dacc --recover-missing-qe
```

QE 池操作：

```bash
python run_dac_tasks.py --wallets wallets.json --tasks qe-pool --qe-action deposit --qe-amount 100
```

## X/Twitter 绑定

绑定任务需要钱包文件中的 `twitterToken`。另外脚本需要 X Web Bearer：

```powershell
$env:X_WEB_AUTHORIZATION="Bearer YOUR_X_WEB_BEARER"
python run_dac_tasks.py --wallets wallets.json --tasks bind-twitter
```

## 安全说明

仓库不会提交真实钱包、私钥、代理或 token。请把自己的 `wallets.json`、CSV、Excel、代理文件和 `.env` 都留在本地，`.gitignore` 已默认忽略这些文件。
