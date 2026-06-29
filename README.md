# 新北市噪音車管理系統 V32 外勤照片模組版

本版在 V31 統合優化版基礎上新增「外勤現場照片模組」，可把單一場次所需的架設照片、告示牌照片、設備近照與環境佐證納入系統。

## 新增功能

- `/field/photos.html`：外勤現場照片上傳頁
- `/admin/field-photos.html`：照片管理與預覽頁
- `/api/field/photos/upload`：照片上傳 API
- `/api/field/photos/search?q=S01`：照片查詢 API
- `/api/field/photos/requirements`：照片類型與必要清單
- `/api/admin/export/field-photos-xlsx`：照片清冊匯出
- LINE Bot 支援：`S01照片`、`OE_ZB001照片`、`淡水區照片`、`架設照片`

## 單場次建議照片類型

1. 現場架設全景
2. 設備近照
3. 機台編號／設備標示
4. 告示牌近照
5. 告示牌與路段環境
6. 稽查方向視角
7. 反向／周邊視角
8. 電力／線路／固定
9. 校正／操作佐證
10. 環境條件佐證
11. 補充照片

## 告示牌距離提醒

告示牌與稽查點距離建議 100～300m。非此區間時，系統只提醒，不阻擋上傳或匯入。

## 儲存說明

預設照片儲存在 Zeabur 專案內 `/uploads/field-photos`，並將照片連結寫入系統紀錄。正式長期保存建議搭配 Zeabur Volume、Google Drive 或 Cloud Storage，避免重新部署後檔案遺失。

## 環境變數新增

```env
PHOTO_STORAGE_MODE=local
PHOTO_MAX_FILES=20
PHOTO_MAX_SIZE_MB=12
FIELD_PHOTO_REQUIRED_TYPES=overview,device,device_no,sign,sign_context,road_forward,road_backward,power,calibration,environment
```

既有 V31 / V30 環境變數可沿用。
