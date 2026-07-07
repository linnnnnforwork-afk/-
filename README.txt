# 缺失單小幫手 - 台水工務所

工地缺失回報建檔系統。手機填表拍照，自動產出 Word 缺失單存到 NAS。
支援離線填寫（工地沒網路也能用），回到網路環境再批次送出。

## 支援的表單類型

| 類型 | 模板 | 檔名格式範例 |
|------|------|--------------|
| 土建 | 表7-3 品質改正通知單 | 缺1150706-查驗項目.docx |
| 機電 | 表7-3 品質改正通知單 | QB-142_1150706_查驗項目_品質改正通知單.docx |
| 職安 | 表2-49 施工安全衛生查核缺失改善通知紀錄表 | 1150706QC-01-158第一條缺失事項等3項.docx |

- 日期自動帶當天（民國年）
- 機電需自填流水編號（例: 142，自動組成 QB-142）
- 職安需自填當天編號（通常01）與流水編號
- 職安的照片全部貼進「缺失情形」，自動排版不超過 16x9 公分

## 第一次使用前的安裝（伺服器電腦）

```
pip install flask python-docx pillow
```

HTTPS 憑證（離線功能必需，只需做一次）：
1. 安裝 mkcert: winget install FiloSottile.mkcert
2. mkcert -install
3. 在 certs/ 資料夾產生憑證:
   mkcert -cert-file certs/server.pem -key-file certs/server-key.pem desktop-gon7equ.local localhost 127.0.0.1
4. 把 mkcert 根憑證複製到 static/rootCA.pem 供手機下載:
   copy %LOCALAPPDATA%\mkcert\rootCA.pem static\rootCA.pem

## 啟動伺服器

```
python app.py
```

看到 Running on https://... 代表啟動成功（注意是 https）。

## 手機設定（每支手機一次性設定）

1. 手機連上與電腦相同的 WiFi
2. Safari 開啟 https://desktop-gon7equ.local:5000/ca.crt
   - 出現憑證警告時按「顯示詳細資訊」→「參訪此網站」
   - 允許下載描述檔
3. 設定 → 一般 → VPN與裝置管理 → 安裝 mkcert 描述檔
4. 設定 → 一般 → 關於本機 → 憑證信任設定 → 開啟 mkcert 開關（常被忘記！）
5. Safari 開啟 https://desktop-gon7equ.local:5000
6. 分享 → 加入主畫面

之後一律點主畫面的「缺失回報」圖示使用，不要用 Safari 開
（iOS 的捷徑和 Safari 資料是分開的，混用會找不到已填的資料）。

## 離線使用（工地沒網路）

- 第一次務必在有網路時開啟過一次，之後離線可直接使用
- 離線填寫的資料和照片存在手機裡（IndexedDB），重新整理不會遺失
- 回到有網路的環境按「送出全部」批次建檔
- 程式更新後，需在有網路時開啟兩次才會看到新版

## 輸出位置

- Word 檔: NAS \\data1429.bioarch.com.tw\...\缺失單小幫手(bake)\WORD\
- 照片: 同上 \照片\（依表單名稱分資料夾，照片依上傳順序編號 01、02...）
- NAS 斷線時自動退回本機 output/ 資料夾，建檔結果會標註

## 常見問題

- 「檢查網路中...」卡住: 確認伺服器有開、手機和電腦在同一 WiFi
- 手機連不上: 用 https://desktop-gon7equ.local:5000（不要用 IP，IP 會變）
- 憑證錯誤: 確認手機有做上面的步驟 3 和 4
- 照片自動加日期: 頁面上方有勾選開關，手機拍照原本就有日期的請關閉

## 回報問題時，麻煩附上

- 你做了什麼操作（例如: 飛航模式下新增2筆缺失，回到有網路後送出）
- 預期結果 vs 實際發生了什麼
- 錯誤訊息截圖
- 伺服器電腦的命令視窗有沒有紅色錯誤訊息（有的話整段複製）
