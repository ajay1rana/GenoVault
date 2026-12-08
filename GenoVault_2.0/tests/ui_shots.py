import os, subprocess, sys, tempfile, time, glob, shutil
from playwright.sync_api import sync_playwright
HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__))); OUT = sys.argv[1]; SYN = "/mnt/user-data/outputs/validation/synthetic_data"
home = tempfile.mkdtemp(); PORT = 8900 + os.getpid() % 90
srv = subprocess.Popen([sys.executable, os.path.join(HERE, "genovault.py"), "--port", str(PORT), "--no-browser"], env=dict(os.environ, HOME=home), stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
time.sleep(3); errs = []
try:
    with sync_playwright() as p:
        b = p.chromium.launch(); pg = b.new_page(viewport={"width": 1366, "height": 860})
        pg.on("pageerror", lambda e: errs.append(str(e))); pg.on("console", lambda m: errs.append(m.text) if m.type == "error" else None)
        pg.goto(f"http://127.0.0.1:{PORT}/"); pg.wait_for_timeout(600); pg.screenshot(path=f"{OUT}/01_gate.png")
        pg.click("#t2"); pg.fill("#fn", "demo"); pg.fill("#lab", "DEMO"); pg.fill("#ap", "Correct-Horse-Battery-9!"); pg.screenshot(path=f"{OUT}/02_create.png")
        pg.click(".btn.alt"); pg.wait_for_selector("text=Save your recovery key"); pg.screenshot(path=f"{OUT}/03_recovery.png")
        pg.click("text=I have stored the key"); pg.wait_for_selector("#u"); pg.fill("#u", "admin"); pg.fill("#p", "Correct-Horse-Battery-9!"); pg.click("text=Sign in")
        pg.wait_for_selector("nav"); pg.click("nav >> text=Import")
        for i, f in enumerate(sorted(glob.glob(f"{SYN}/import_*.xlsx"))[:3]):
            pg.wait_for_selector("#f"); pg.set_input_files("#f", f); pg.fill("#o_an", "A. Analyst"); pg.fill("#o_dt", "2026-01-15"); pg.click("text=Check file"); pg.wait_for_selector("text=Add to database")
            if i == 0: pg.screenshot(path=f"{OUT}/04_import_preview.png")
            pg.click("text=Add to database"); pg.wait_for_selector("text=profiles added"); pg.click("nav >> text=Dashboard"); pg.click("nav >> text=Import")
        pg.click("nav >> text=Dashboard"); pg.wait_for_selector(".stat"); pg.wait_for_timeout(500); pg.screenshot(path=f"{OUT}/05_dashboard.png", full_page=True)
        pg.click("nav >> text=Settings"); pg.click("text=Build from this database"); pg.wait_for_timeout(800)
        pg.click("nav >> text=Profiles"); pg.wait_for_selector("table"); pg.screenshot(path=f"{OUT}/06_profiles.png")
        pg.click("table a >> nth=0"); pg.wait_for_selector(".geno"); pg.screenshot(path=f"{OUT}/07_profile.png"); pg.click("text=Close")
        pg.click("nav >> text=Search"); pg.wait_for_selector("#kind")
        sample = {"D3S1358": "15,17", "vWA": "16,18", "D16S539": "9,12", "CSF1PO": "10,12", "TPOX": "8,11", "D8S1179": "13,14", "D21S11": "29,30", "D18S51": "12,16", "D5S818": "11,12", "D13S317": "11,12"}
        pg.screenshot(path=f"{OUT}/08_search_empty.png")
        pg.fill("#al_D3S1358", "15,17"); pg.fill("#al_SE33", "14,15"); pg.select_option("#scope", "codis"); pg.wait_for_timeout(200)
        dis = pg.eval_on_selector("#al_SE33", "e=>e.disabled"); print("SE33 disabled in CODIS scope:", dis); pg.screenshot(path=f"{OUT}/08b_search_codis.png")
        pg.select_option("#scope", "extended"); print("SE33 enabled in extended scope:", not pg.eval_on_selector("#al_SE33", "e=>e.disabled"))
        pg.click("#s_y"); pg.select_option("#yscope", "codis"); pg.wait_for_timeout(200); pg.screenshot(path=f"{OUT}/08c_search_y_codis.png")
        pg.click("#s_a")
        pg.click("nav >> text=Kits"); pg.wait_for_selector("table"); pg.screenshot(path=f"{OUT}/09_kits.png", full_page=True)
        pg.click("nav >> text=Audit"); pg.wait_for_selector("table"); pg.click("text=Verify integrity now"); pg.wait_for_selector("text=Intact"); pg.screenshot(path=f"{OUT}/10_audit.png")
        pg.click("nav >> text=Retention"); pg.wait_for_selector("text=Policy"); pg.screenshot(path=f"{OUT}/11_retention.png")
        pg.click("nav >> text=Users"); pg.wait_for_selector("table"); pg.screenshot(path=f"{OUT}/12_users.png")
        pg.click("nav >> text=Settings"); pg.wait_for_selector("text=Backup"); pg.click("text=Health check"); pg.wait_for_selector("text=Healthy"); pg.screenshot(path=f"{OUT}/13_settings.png")
        b.close()
finally:
    srv.terminate(); shutil.rmtree(home, ignore_errors=True)
print("JS errors:", errs)
