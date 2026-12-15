# 大禮包線上版

學校採購承辦「大禮包」（知識庫＋A～F 六套空白範本）做成的網頁：不用安裝、不用 AI，打開就能產出整套招標文件。

- 使用者填的資料只留在自己的瀏覽器，不會上傳。
- 每週一自動連到工程會「招標相關文件及表格」查投標須知、各類契約、投標廠商聲明書的最新版，舊的換新（原本的勾選與填寫搬過去，工程會修正處藍字黃底），網頁自動更新。有更新會開一則 issue 通知。

## 檔案

| 位置 | 內容 |
|---|---|
| `source/通用版MD/` | 大禮包原檔（知識庫 md、範本庫） |
| `src/app.html` | 網頁本體 |
| `build.py` | 產生網頁（先跑 `tools/update_templates.py` 換新範本） |
| `tools/` | 查工程會最新版、三方合併、搬勾選、通知 |
| `.github/workflows/update.yml` | 每週自動更新 |
| `state/版次.json` | 上次查到的版次（自動更新時比對用） |

自己產生：`pip install python-docx`，裝 LibreOffice 或 Word，然後 `python build.py`。
