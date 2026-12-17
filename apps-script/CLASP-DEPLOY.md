# Auto-deploy Apps Script ด้วย clasp + GitHub Actions

Workflow: `.github/workflows/clasp-deploy.yml`
ทุกครั้งที่ push แก้ **`apps-script/Code.gs`** หรือ **`index.html`** ขึ้น `main`
→ `clasp push` + `clasp deploy` ทับ deployment เดิม (URL `/exec` เดิมไม่เปลี่ยน)

> โปรเจกต์เป้าหมาย = โปรเจกต์ Apps Script ที่ `Code.gs` เสิร์ฟ `index.html` ผ่าน HtmlService
> (คนละโปรเจกต์กับ RecordCode.gs / IndicatorCode.gs ที่มี doGet/doPost ของตัวเอง)

---

## ⚠️ ต้องทำก่อนเปิดใช้ (ไม่งั้นไม่รัน/พัง)

1. **ใส่เลขเวอร์ชัน clasp** ใน workflow — แทน `__CLASP_VERSION__`
   (บรรทัด `npm install -g @google/clasp@__CLASP_VERSION__`) ให้ตรงกับในเครื่อง เช่น `3.0.6`
2. **แทน `apps-script/appsscript.json`** ด้วย manifest จริงจากโปรเจกต์ Code.gs
   (Apps Script Editor → ⚙️ Project Settings → ติ๊ก "Show 'appsscript.json' manifest file" → เปิดไฟล์ → ก๊อปทั้งไฟล์)
   workflow จะ error จนกว่าจะเอา marker `__REPLACE_WITH_REAL_MANIFEST__` ออก
3. **ยืนยันรายชื่อไฟล์ในโปรเจกต์ Code.gs**
   `clasp push --force` จะทำให้โปรเจกต์เหลือ **เฉพาะ** `Code.gs` + `index.html` + `appsscript.json`
   ถ้าโปรเจกต์มีไฟล์อื่น (เช่น `Login.gs`) **จะถูกลบ** — ต้องเพิ่ม `cp` ใน step "Stage project files"

---

## ตั้ง GitHub Secrets 3 ตัว

GitHub repo → **Settings → Secrets and variables → Actions → New repository secret**

### 1) `CLASPRC_JSON`
เนื้อหาไฟล์ credential ของ clasp (OAuth token) จากเครื่องที่ login แล้ว
```bash
clasp login          # (clasp 3.x) เปิดเบราว์เซอร์ให้ยืนยันบัญชีที่เป็นเจ้าของ/มีสิทธิ์โปรเจกต์
cat ~/.clasprc.json  # ← ก๊อปทั้งไฟล์ (ทั้ง { ... }) ไปวางในช่อง value ของ secret
```
> ก๊อปทั้งไฟล์รวมเครื่องหมาย `{` `}` และ `"` — ไม่ต้องแก้/ตัดอะไร (workflow เขียนผ่าน env ให้แล้ว)

### 2) `SCRIPT_ID`
Script ID ของโปรเจกต์ Code.gs
- Apps Script Editor → ⚙️ **Project Settings** → **IDs** → คัดลอก **"Script ID"**
- หรือจาก URL ตอนเปิด editor: `script.google.com/home/projects/<SCRIPT_ID>/edit`

### 3) `DEPLOYMENT_ID`
Deployment ID ของ Web App ตัวที่ใช้อยู่ (ตัวที่ URL `/exec` ชี้ไป)
- Apps Script Editor → **Deploy → Manage deployments** → เลือก deployment ของ Web App
  → คัดลอก **Deployment ID** (ขึ้นต้น `AKfyc...`)
- หรือสั่ง `clasp deployments` แล้วดูรายการ (เลือกตัวที่ไม่ใช่ `@HEAD`)

---

## ทดสอบ
1. ตั้ง secrets + ใส่ clasp version + manifest จริงครบ
2. Actions tab → **Deploy Apps Script (clasp)** → **Run workflow** (workflow_dispatch) ลองรันมือ
3. เปิด Web App URL `/exec` เดิม → ต้องได้โค้ดใหม่ และ URL ไม่เปลี่ยน

## หมายเหตุ flag clasp 3.x
ถ้า `clasp deploy --deploymentId ... --description ...` ใช้ flag ไม่ตรงกับ clasp เวอร์ชันของคุณ
ให้เช็ค `clasp deploy --help` แล้วปรับชื่อ flag (เช่น `-i` / `-d`)
