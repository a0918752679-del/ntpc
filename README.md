# 新北市打擊噪音車管理系統 V16 Production

乾淨重構版，可直接部署 Zeabur。

## 必要環境變數

```env
NODE_ENV=production
PORT=8080
PUBLIC_BASE_URL=https://newtaipeinoise.zeabur.app
DASHBOARD_URL=https://noise115.zeabur.app
FIELD_REPORT_URL=https://out115.zeabur.app
ADMIN_PASSWORD=Wayne0118
SESSION_SECRET=請填一組長隨機字串
LINE_CHANNEL_ACCESS_TOKEN=你的LINE長效Token
LINE_CHANNEL_SECRET=你的LINE Channel Secret
ANNUAL_GOAL=490
DATA_DIR=/app/data
```

## Zeabur 部署

1. 將本封包解壓縮。
2. GitHub Repository 建議先清空，只上傳本封包內容。
3. Zeabur 指向該 Repository。
4. 部署後確認：

```text
https://newtaipeinoise.zeabur.app/healthz
```

應顯示：

```json
{"ok":true,"service":"newtaipei-noise-control-system-v16-production"}
```

## LINE Webhook

```text
https://newtaipeinoise.zeabur.app/api/line/webhook
```

## 後台

```text
https://newtaipeinoise.zeabur.app/admin.html
```

後台可執行：

- 一鍵建立/更新 LINE 圖文選單
- 匯入 Excel 場次資料
- 查看 Debug

## 已內建資料

使用 `聲音照相資料匯入樣板06.17v1(1).xlsx` 預載：

- 場次：296 場
- 車流辨識：303,110 件
- 超標：910 件
- 告發：56 件
- 通知到檢：27 件
- 車輛案件：83 筆

