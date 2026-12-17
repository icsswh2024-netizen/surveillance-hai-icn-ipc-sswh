# Auto-deploy Apps Script ด้วย clasp + GitHub Actions

Workflow: `.github/workflows/clasp-deploy.yml`
ทุกครั้งที่ push แก้ **`RecordCode.gs` / `SurveillanceMatch.gs` / `Slides.gs`** ขึ้น `main`
→ `clasp push` + `clasp deploy` ทับ deployment เดิม (URL `/exec` เดิมไม่เปลี่ยน)

> โปรเจกต์เป้าหมาย = **"รายงานการติดเชื้อในโรงพยาบาล"** (Web App REC_URL /exec)
> มี 3 ไฟล์: `RecordCode.gs` (doGet/doPost) · `SurveillanceMatch.gs` · `Slides.gs`
>
> **index.html ไม่เกี่ยว** — เป็นแดชบอร์ดบน GitHub Pages (deploy อัตโนมัติผ่าน main อยู่แล้ว)
> ไม่ได้อยู่ในโปรเจกต์ Apps Script นี้

---

## ⚠️ ต้องทำก่อนเปิดใช้ (ไม่งั้นไม่รัน/พัง)

1. **ใส่เลขเวอร์ชัน clasp** ใน workflow — แทน `__CLASP_VERSION__`
   (บรรทัด `npm install -g @google/clasp@__CLASP_VERSION__`) ให้ตรงกับในเครื่อง เช่น `3.0.6`
2. **แทน `apps-script/appsscript.json`** ด้วย manifest จริงจากโปรเจกต์ "รายงานการติดเชื้อในโรงพยาบาล"
   (Apps Script Editor → ⚙️ Project Settings → ติ๊ก "Show 'appsscript.json' manifest file" → เปิดไฟล์ → ก๊อปทั้งไฟล์)
   workflow จะ error จนกว่าจะเอา marker `__REPLACE_WITH_REAL_MANIFEST__` ออก
3. **ถ้าโปรเจกต์มีไฟล์อื่นนอกจาก 3 ไฟล์นี้** (RecordCode/SurveillanceMatch/Slides)
   `clasp push --force` จะ **ลบไฟล์ที่ไม่ได้ stage** — ต้องเพิ่ม `cp` ใน step "Stage project files" ให้ครบ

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
