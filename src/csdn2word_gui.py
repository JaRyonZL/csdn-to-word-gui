# 文件名：csdn_to_word_gui_final.py
# GUI版：CSDN转Word小助手（文字+图片原位，超链接保留，进度条）
# 优化UI布局，美观整齐，日志只读，添加清空日志按钮

import os
import asyncio
import re
import requests
from io import BytesIO
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Inches, Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
from playwright.async_api import async_playwright
import threading
import time

# ====================== 字体工具 ======================
def add_mixed_text(paragraph, text: str):
    buffer = ""
    last_is_english = None
    def flush():
        nonlocal buffer
        if not buffer:
            return
        run = paragraph.add_run(buffer)
        if last_is_english:
            run.font.name = 'Times New Roman'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
        else:
            run.font.name = 'SimSun'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), 'SimSun')
        buffer = ""
    for ch in text:
        is_eng = bool(re.match(r'[A-Za-z0-9\-_=<>:;,.!?/(){}[\]@#$%^&*+]', ch))
        if last_is_english is None:
            last_is_english = is_eng
        if is_eng != last_is_english:
            flush()
        buffer += ch
        last_is_english = is_eng
    flush()

# ====================== 添加超链接 ======================
def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    r_id = part.relate_to(url, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', is_external=True)
    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)
    new_run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    new_run.append(rPr)
    t = OxmlElement('w:t')
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)
    return hyperlink

# ====================== 单篇抓取 ======================
async def csdn_to_word(url: str, output_folder: str, log_callback):
    max_retries = 3
    for attempt in range(max_retries):
        try:
            async with async_playwright() as p:
                browser = await p.chromium.launch(headless=True)
                page = await browser.new_page()
                await page.set_extra_http_headers({"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"})
                log_callback(f"\n正在下载：{url}")
                await page.goto(url, wait_until="networkidle", timeout=90000)

                # 标题
                h1_title = await page.eval_on_selector("h1", "e => e ? e.innerText.trim() : ''")
                raw_title = await page.title()
                raw_title = raw_title.split('_')[0].split('-')[0].strip()
                title = h1_title if h1_title and len(h1_title) > 1 else raw_title
                bad_titles = ["登录后您可以", "CSDN", "博客园"]
                for bt in bad_titles:
                    if bt in title:
                        title = raw_title
                title = re.sub(r'[<>:\"/\\\\|?*]', '_', title).strip()
                if not title: title="未命名文章"
                title = title[:100]

                # 移除广告
                await page.eval_on_selector_all(
                    '.hide-article-box, .recommend-box, .tool-box, #csdn-toolbar, .passwd-box, '
                    '.article-bar-top, .pv-box, .blog-footer-bottom, .operate',
                    'els => els.forEach(e => e.remove())'
                )

                # 滚动加载图片
                for _ in range(5):
                    await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
                    await asyncio.sleep(1)
                await page.evaluate("window.scrollTo(0, 0)")

                html_content = await page.evaluate('''() => {
                    const article = document.querySelector('article') 
                        || document.querySelector('#article_content') 
                        || document.querySelector('.blog-content-box') 
                        || document.querySelector('.markdown-body');
                    return article ? article.outerHTML : "";
                }''')
                await browser.close()

                if not html_content.strip():
                    log_callback("❌ 未抓到正文内容（可能付费或登录可见）")
                    return

                # Word生成
                doc = Document()
                doc.add_heading(title, 0)
                soup = BeautifulSoup(html_content, 'html.parser')
                downloaded_imgs = set()

                for elem in soup.descendants:
                    if not getattr(elem, 'name', None):
                        continue
                    if elem.name in ['h1','h2','h3']:
                        doc.add_heading(elem.get_text(strip=True), level=int(elem.name[1]))
                    elif elem.name=='p' and elem.get_text(strip=True):
                        p = doc.add_paragraph()
                        for sub in elem.contents:
                            if sub.name=='a' and sub.get('href'):
                                add_hyperlink(p, sub.get_text(), sub['href'])
                            elif isinstance(sub, str):
                                add_mixed_text(p, sub)
                            else:
                                add_mixed_text(p, sub.get_text())
                        for img in elem.find_all('img'):
                            img_url = img.get('src') or img.get('data-src') or img.get('data-original') or img.get('_src')
                            if not img_url: continue
                            if img_url.startswith('//'): img_url='https:'+img_url
                            elif img_url.startswith('/'): img_url='https://blog.csdn.net'+img_url
                            if img_url in downloaded_imgs: continue
                            downloaded_imgs.add(img_url)
                            try:
                                headers={'Referer':'https://blog.csdn.net/'}
                                r=requests.get(img_url,headers=headers,timeout=15)
                                if r.status_code==200 and len(r.content)>1000:
                                    doc.add_picture(BytesIO(r.content), width=Inches(6.5))
                                    doc.add_paragraph()
                            except: pass
                    elif elem.name in ['ul','ol']:
                        for li in elem.find_all('li'):
                            style='List Bullet' if elem.name=='ul' else 'List Number'
                            doc.add_paragraph(li.get_text(), style=style)
                    elif elem.name=='pre':
                        doc.add_paragraph(elem.get_text(), style='Intense Quote')
                    elif elem.name=='img':
                        img_url = elem.get('src') or elem.get('data-src') or elem.get('data-original') or elem.get('_src')
                        if not img_url: continue
                        if img_url.startswith('//'): img_url='https:'+img_url
                        elif img_url.startswith('/'): img_url='https://blog.csdn.net'+img_url
                        if img_url in downloaded_imgs: continue
                        downloaded_imgs.add(img_url)
                        try:
                            headers={'Referer':'https://blog.csdn.net/'}
                            r=requests.get(img_url,headers=headers,timeout=15)
                            if r.status_code==200 and len(r.content)>1000:
                                doc.add_picture(BytesIO(r.content), width=Inches(6.5))
                                doc.add_paragraph()
                        except: pass

                os.makedirs(output_folder, exist_ok=True)
                filepath = f"{output_folder}/{title}.docx"
                doc.save(filepath)
                log_callback(f"✅ 已保存：{filepath}")
                break
        except Exception as e:
            log_callback(f"⚠️ 尝试失败 {attempt+1}/{max_retries}：{url}  错误：{e}")
            time.sleep(2)
            if attempt==max_retries-1:
                log_callback(f"❌ 最终失败：{url}")

# ====================== GUI ======================
class CSDNWordGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("CSDN 转 Word 小助手")
        self.root.geometry("900x650")
        self.urls=[]
        self.output_folder=os.path.join(os.getcwd(),"CSDN导出Word")
        self.create_widgets()

    def create_widgets(self):
        # 上方输入区
        input_frame = tk.LabelFrame(self.root, text="添加URL", padx=10, pady=10)
        input_frame.pack(fill="x", padx=15, pady=8)

        tk.Label(input_frame,text="单条URL:").grid(row=0,column=0,sticky="w",padx=5)
        self.url_entry=tk.Entry(input_frame,width=65)
        self.url_entry.grid(row=0,column=1,padx=5)
        tk.Button(input_frame,text="添加单条",width=12,command=self.add_url).grid(row=0,column=2,padx=5)

        tk.Button(input_frame,text="从文件导入",width=12,command=self.add_url_file).grid(row=1,column=1,pady=5,sticky="w")
        tk.Button(input_frame,text="选择保存目录",width=15,command=self.select_output_folder).grid(row=1,column=2,pady=5,sticky="w")

        # 中间操作按钮
        action_frame = tk.Frame(self.root)
        action_frame.pack(fill="x", padx=15, pady=5)
        tk.Button(action_frame,text="开始导出 Word",width=20,command=self.start_batch).pack(side="left", padx=5)
        tk.Button(action_frame,text="清空日志",width=12,command=self.clear_log).pack(side="left", padx=5)

        # 进度条
        self.progress = ttk.Progressbar(action_frame,length=600,mode='determinate')
        self.progress.pack(side="left", padx=10, fill="x", expand=True)

        # 日志框
        log_frame = tk.LabelFrame(self.root, text="进度/日志", padx=5, pady=5)
        log_frame.pack(fill="both", expand=True, padx=15, pady=5)
        self.log_box=scrolledtext.ScrolledText(log_frame,width=110,height=25,font=("Consolas",10))
        self.log_box.pack(fill="both", expand=True)
        self.log_box.configure(state='disabled')  # 设置只读

    def log(self,msg):
        self.log_box.configure(state='normal')
        self.log_box.insert(tk.END,msg+'\n')
        self.log_box.see(tk.END)
        self.log_box.configure(state='disabled')

    def clear_log(self):
        self.log_box.configure(state='normal')
        self.log_box.delete(1.0, tk.END)
        self.log_box.configure(state='disabled')

    def add_url(self):
        url=self.url_entry.get().strip()
        if url:
            self.urls.append(url)
            self.log(f"✅ 已添加URL: {url}")
            self.url_entry.delete(0,tk.END)

    def add_url_file(self):
        file_path=filedialog.askopenfilename(title="选择URL文本文件",filetypes=[("Text files","*.txt")])
        if file_path:
            with open(file_path,'r',encoding='utf-8') as f:
                for line in f:
                    line=line.strip()
                    if line: self.urls.append(line)
            self.log(f"✅ 已从文件加载 {len(self.urls)} 条URL")

    def select_output_folder(self):
        folder=filedialog.askdirectory(title="选择保存目录")
        if folder:
            self.output_folder=folder
            self.log(f"✅ 已选择保存目录: {folder}")

    def start_batch(self):
        if not self.urls:
            messagebox.showwarning("警告","请先添加URL")
            return
        threading.Thread(target=self.run_batch, daemon=True).start()

    def run_batch(self):
        asyncio.run(self._async_batch())

    async def _async_batch(self):
        total=len(self.urls)
        for i,url in enumerate(self.urls):
            self.progress['value']=(i/total)*100
            try:
                await csdn_to_word(url,self.output_folder,self.log)
            except Exception as e:
                self.log(f"❌ 处理失败：{url} 错误：{e}")
        self.progress['value']=100
        self.log("\n🎉 全部任务完成！")

# ====================== 启动 GUI ======================
if __name__=="__main__":
    root=tk.Tk()
    app=CSDNWordGUI(root)
    root.mainloop()
