import webview  # pip install pywebview
import yt_dlp
import threading
import os
import json
import sys
import subprocess
import platform
import time

# --- 尝试导入 Windows 高级控制库 ---
try:
    import win32com.client
    import pythoncom
    import win32gui
    import win32con

    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False
    print("提示: 未安装 pywin32，将无法复用已打开的资源管理器窗口。")

# --- 前端界面代码 (HTML/CSS/JS) ---
HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="zh">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <style>
        :root {
            --bg-color: #f3f4f6; --card-bg: rgba(255, 255, 255, 0.85);
            --primary: #0067c0; --primary-hover: #005fb0;
            --danger: #d32f2f; --danger-hover: #b71c1c;
            --text-main: #1f2937; --text-sub: #6b7280;
            --input-bg: #ffffff; --input-border: #d1d5db; --success: #059669;
        }
        * { box-sizing: border-box; margin: 0; padding: 0; user-select: none; font-family: 'Segoe UI', 'Microsoft YaHei', sans-serif; }
        body {
            background-color: var(--bg-color); color: var(--text-main); height: 100vh;
            display: flex; justify-content: center; align-items: center; overflow: hidden;
            background-image: radial-gradient(circle at 0% 0%, rgba(0, 103, 192, 0.05) 0%, transparent 40%),
                              radial-gradient(circle at 100% 100%, rgba(0, 103, 192, 0.05) 0%, transparent 40%);
        }
        .container {
            width: 90%; max-width: 520px; background: var(--card-bg);
            backdrop-filter: blur(25px); -webkit-backdrop-filter: blur(25px);
            border: 1px solid rgba(255, 255, 255, 0.6); border-radius: 16px; padding: 40px;
            box-shadow: 0 20px 40px rgba(0, 0, 0, 0.05); transition: transform 0.3s ease;
        }
        h1 { font-size: 26px; font-weight: 700; margin-bottom: 5px; color: #111; letter-spacing: -0.5px; }
        p.subtitle { color: var(--text-sub); font-size: 14px; margin-bottom: 35px; }
        .input-group { margin-bottom: 20px; position: relative; }
        label { display: block; color: var(--text-sub); font-size: 12px; margin-bottom: 8px; font-weight: 600; }
        input[type="text"] {
            width: 100%; background: var(--input-bg); border: 1px solid var(--input-border);
            color: var(--text-main); padding: 12px 16px; border-radius: 8px; font-size: 14px; outline: none; transition: all 0.2s ease;
            box-shadow: 0 2px 5px rgba(0,0,0,0.02);
        }
        input[type="text"]:focus { border-color: var(--primary); box-shadow: 0 0 0 3px rgba(0, 103, 192, 0.15); }
        .path-row { display: flex; gap: 10px; }
        .btn-icon {
            background: #fff; border: 1px solid var(--input-border); color: #555; width: 46px; border-radius: 8px; cursor: pointer; transition: 0.2s;
            display: flex; align-items: center; justify-content: center; font-size: 18px;
        }
        .btn-icon:hover { background: #f9fafb; border-color: #bbb; }
        .switch-row { display: flex; justify-content: space-between; align-items: center; margin-bottom: 20px; padding: 0 5px; }
        .switch { position: relative; display: inline-block; width: 40px; height: 22px; }
        .switch input { opacity: 0; width: 0; height: 0; }
        .slider { position: absolute; cursor: pointer; top: 0; left: 0; right: 0; bottom: 0; background-color: #e5e7eb; transition: .3s; border-radius: 24px; }
        .slider:before { position: absolute; content: ""; height: 16px; width: 16px; left: 3px; bottom: 3px; background-color: white; transition: .3s; border-radius: 50%; box-shadow: 0 2px 4px rgba(0,0,0,0.1); }
        input:checked + .slider { background-color: var(--primary); }
        input:checked + .slider:before { transform: translateX(18px); }
        .btn-group { display: flex; gap: 12px; margin-top: 30px; }
        .btn {
            flex: 1; padding: 14px; border: none; border-radius: 8px; color: white; font-size: 15px; font-weight: 600; cursor: pointer;
            transition: all 0.2s; position: relative; overflow: hidden; box-shadow: 0 4px 6px rgba(0,0,0,0.05);
        }
        .btn:active { transform: scale(0.98); }
        .btn:disabled { background: #e5e7eb !important; color: #9ca3af; cursor: not-allowed; box-shadow: none !important; }
        .btn-start { background: var(--primary); }
        .btn-start:hover:not(:disabled) { background: var(--primary-hover); box-shadow: 0 6px 10px rgba(0, 103, 192, 0.2); }
        .btn-stop { background: var(--danger); display: none; }
        .btn-stop:hover:not(:disabled) { background: var(--danger-hover); box-shadow: 0 6px 10px rgba(211, 47, 47, 0.2); }
        .progress-container { margin-top: 25px; display: none; }
        .progress-info { display: flex; justify-content: space-between; font-size: 12px; color: var(--text-sub); margin-bottom: 6px; }
        .progress-bg { width: 100%; height: 5px; background: #e5e7eb; border-radius: 6px; overflow: hidden; }
        .progress-fill { height: 100%; width: 0%; background: var(--primary); border-radius: 6px; transition: width 0.3s ease; }
        #status { margin-top: 15px; text-align: center; font-size: 13px; min-height: 20px; transition: color 0.3s; font-weight: 500; }
        .error { color: var(--danger); } .success { color: var(--success); }
        .spinner { display: inline-block; animation: spin 1s linear infinite; margin-right: 8px; }
        @keyframes spin { 100% { transform: rotate(360deg); } }
    </style>
</head>
<body>
    <div class="container">
        <h1>视频下载助手</h1>
        <p class="subtitle">Video Downloader Pro</p>
        <div class="input-group">
            <label>视频链接</label>
            <input type="text" id="url" placeholder="在此粘贴 YouTube / B站 链接...">
        </div>
        <div class="switch-row">
            <span style="font-size: 14px; color: var(--text-main); font-weight: 500;">启用网络代理</span>
            <label class="switch"><input type="checkbox" id="use_proxy"><span class="slider"></span></label>
        </div>
        <div class="input-group" id="proxy_box" style="display: none; margin-top: -10px;">
            <input type="text" id="proxy_url" value="http://127.0.0.1:7890" style="font-family: monospace; font-size: 13px;">
        </div>
        <div class="input-group">
            <label>保存位置</label>
            <div class="path-row">
                <input type="text" id="save_path" readonly style="cursor: default; background-color: #f9fafb;">
                <button class="btn-icon" onclick="selectFolder()" title="选择文件夹">📂</button>
            </div>
        </div>
        <div class="btn-group">
            <button class="btn btn-start" id="btn_start" onclick="startDownload()">开始下载</button>
            <button class="btn btn-stop" id="btn_stop" onclick="stopDownload()">停止下载</button>
        </div>
        <div class="progress-container" id="prog_box">
            <div class="progress-info"><span id="prog_text">0%</span><span id="speed_text">0 KB/s</span></div>
            <div class="progress-bg"><div class="progress-fill" id="prog_fill"></div></div>
        </div>
        <p id="status"></p>
    </div>
    <script>
        document.getElementById('use_proxy').addEventListener('change', function(e) {
            document.getElementById('proxy_box').style.display = e.target.checked ? 'block' : 'none';
        });
        window.addEventListener('pywebviewready', async function() {
            const config = await pywebview.api.load_config();
            document.getElementById('save_path').value = config.save_path;
            document.getElementById('proxy_url').value = config.proxy_url;
            document.getElementById('use_proxy').checked = config.proxy_enabled;
            if(config.proxy_enabled) document.getElementById('proxy_box').style.display = 'block';
        });
        async function selectFolder() {
            const path = await pywebview.api.select_folder();
            if (path) document.getElementById('save_path').value = path;
        }
        async function startDownload() {
            const url = document.getElementById('url').value;
            if (!url) { setStatus("请先粘贴链接", "error"); return; }
            setDownloadingState(true); setStatus("正在初始化...", "");
            document.getElementById('prog_fill').style.width = '0%';
            pywebview.api.start_download(url, document.getElementById('save_path').value, document.getElementById('use_proxy').checked, document.getElementById('proxy_url').value);
        }
        async function stopDownload() {
            const stopBtn = document.getElementById('btn_stop');
            stopBtn.disabled = true; stopBtn.innerHTML = '<span class="spinner">⏳</span> 停止中...';
            setStatus("正在取消...", "error"); await pywebview.api.stop_download();
        }
        function setDownloadingState(isDownloading) {
            const startBtn = document.getElementById('btn_start'), stopBtn = document.getElementById('btn_stop'), progBox = document.getElementById('prog_box');
            if (isDownloading) { startBtn.style.display = 'none'; stopBtn.style.display = 'block'; stopBtn.disabled = false; stopBtn.innerHTML = '⛔ 停止下载'; progBox.style.display = 'block'; }
            else { startBtn.style.display = 'block'; startBtn.disabled = false; startBtn.innerHTML = '开始下载'; stopBtn.style.display = 'none'; }
        }
        function updateProgress(percent, speed, statusText) {
            document.getElementById('prog_fill').style.width = (percent * 100) + '%';
            document.getElementById('prog_text').innerText = Math.round(percent * 100) + '%';
            document.getElementById('speed_text').innerText = speed;
            if(statusText) setStatus(statusText, "");
        }
        function downloadFinished(success, msg) {
            setDownloadingState(false);
            if (success) { document.getElementById('prog_fill').style.width = '100%'; setStatus("✅ 下载完成，已打开文件夹", "success"); }
            else { setStatus(msg, "error"); }
        }
        function setStatus(msg, type) { const el = document.getElementById('status'); el.innerText = msg; el.className = type; }
    </script>
</body>
</html>
"""

# --- Python 后端逻辑 ---
CONFIG_FILE = "config.json"


class Api:
    def __init__(self):
        self._window = None
        self.app_dir = os.path.dirname(os.path.abspath(__file__))
        if getattr(sys, 'frozen', False):
            self.app_dir = os.path.dirname(sys.executable)

        self.ffmpeg_path = os.path.join(self.app_dir, "ffmpeg.exe")
        self.cancel_flag = False

    def set_window(self, window):
        self._window = window

    def load_config(self):
        default = {"save_path": os.path.expanduser("~/Downloads"), "proxy_enabled": False,
                   "proxy_url": "http://127.0.0.1:7890"}
        path = os.path.join(self.app_dir, CONFIG_FILE)
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    default.update(json.load(f))
            except:
                pass
        return default

    def save_config_file(self, path, enabled, url):
        try:
            with open(os.path.join(self.app_dir, CONFIG_FILE), "w", encoding="utf-8") as f:
                json.dump({"save_path": path, "proxy_enabled": enabled, "proxy_url": url}, f)
        except:
            pass

    def select_folder(self):
        result = self._window.create_file_dialog(webview.FOLDER_DIALOG)
        return result[0] if result else None

    def start_download(self, url, path, use_proxy, proxy_url):
        if not os.path.exists(self.ffmpeg_path):
            self._window.evaluate_js(f'downloadFinished(false, "未找到 ffmpeg.exe")')
            return

        self.cancel_flag = False
        self.save_config_file(path, use_proxy, proxy_url)
        threading.Thread(target=self._run_download, args=(url, path, use_proxy, proxy_url)).start()

    def stop_download(self):
        self.cancel_flag = True

    # --- 核心方法：智能定位并选中文件 ---
    def locate_file(self, target_path):
        """
        选中文件。优先复用已打开的资源管理器窗口。
        """
        if not target_path or not os.path.exists(target_path):
            return

        abs_path = os.path.abspath(target_path)
        folder_path = os.path.dirname(abs_path)
        filename = os.path.basename(abs_path)
        system_name = platform.system()

        # === Windows 高级处理：尝试复用窗口 ===
        if system_name == "Windows" and HAS_WIN32:
            try:
                # 在线程中使用 COM 必须先初始化
                pythoncom.CoInitialize()
                shell = win32com.client.Dispatch("Shell.Application")

                # 遍历所有打开的窗口
                found_window = None
                for window in shell.Windows():
                    try:
                        # 获取窗口路径
                        win_path = window.Document.Folder.Self.Path
                        # 对比路径（标准化处理）
                        if os.path.normpath(win_path).lower() == os.path.normpath(folder_path).lower():
                            found_window = window
                            break
                    except:
                        continue

                if found_window:
                    print(f"复用已打开的窗口: {folder_path}")
                    # 获取文件对象并选中
                    # ParseName 需要纯文件名
                    folder_item = found_window.Document.Folder.ParseName(filename)
                    if folder_item:
                        # 0x1=Select, 0x4=DeselectOthers, 0x8=EnsureVisible, 0x10=Focus
                        found_window.Document.SelectItem(folder_item, 1 | 4 | 8 | 16)

                        # 尝试将窗口强制置顶
                        try:
                            # 如果窗口最小化了，先还原
                            if win32gui.IsIconic(found_window.HWND):
                                win32gui.ShowWindow(found_window.HWND, win32con.SW_RESTORE)

                            # 这种 hack 方式通常能绕过 Windows 的前台锁定
                            win32gui.SetForegroundWindow(found_window.HWND)
                        except Exception as e:
                            print(f"窗口置顶失败 (非致命): {e}")

                        return  # 成功复用，退出函数

            except Exception as e:
                print(f"COM 定位出错，回退到普通模式: {e}")
            finally:
                pythoncom.CoUninitialize()

        # === 通用/保底处理：打开新窗口 ===
        print("打开新窗口定位文件")
        if system_name == "Windows":
            subprocess.Popen(f'explorer /select,"{abs_path}"')
        elif system_name == "Darwin":
            subprocess.run(["open", "-R", abs_path])
        else:
            subprocess.run(["xdg-open", folder_path])

    def _run_download(self, url, path, use_proxy, proxy_url):
        def progress_hook(d):
            if self.cancel_flag: raise Exception("用户主动取消下载")
            if d['status'] == 'downloading':
                try:
                    p = float(d.get('_percent_str', '0%').replace('%', '')) / 100
                    speed = d.get('_speed_str', 'N/A')
                    self._window.evaluate_js(f'updateProgress({p}, "{speed}", "下载中...")')
                except:
                    pass
            elif d['status'] == 'finished':
                self._window.evaluate_js(f'updateProgress(0.99, "N/A", "正在合并/处理...")')

        ydl_opts = {
            'format': 'bestvideo+bestaudio/best',
            # 统一文件名格式
            'outtmpl': os.path.join(path, '%(title)s [%(id)s].%(ext)s'),
            'merge_output_format': 'mp4',
            'ffmpeg_location': self.ffmpeg_path,
            'postprocessor_args': {'merger': ['-c:v', 'copy', '-c:a', 'aac']},
            'progress_hooks': [progress_hook],
            'ignoreerrors': True,
            'restrictfilenames': False,
        }
        if use_proxy: ydl_opts['proxy'] = proxy_url

        try:
            target_file = None

            with yt_dlp.YoutubeDL(ydl_opts) as ydl:
                # 1. 预先获取信息，计算最终文件名
                info = ydl.extract_info(url, download=True)

                if 'entries' in info:
                    # 播放列表，直接定位文件夹
                    target_file = path
                else:
                    # 单个视频
                    # prepare_filename 返回的是模板生成的文件名 (可能是 .webm)
                    filename = ydl.prepare_filename(info)

                    # 预测最终 mp4 路径
                    base, _ = os.path.splitext(filename)
                    mp4_path = base + ".mp4"
                    mkv_path = base + ".mkv"

                    # 检查到底哪个文件生成了
                    if os.path.exists(mp4_path):
                        target_file = mp4_path
                    elif os.path.exists(mkv_path):
                        target_file = mkv_path
                    elif os.path.exists(filename):
                        target_file = filename
                    else:
                        target_file = path  # 实在找不到，打开文件夹

            self._window.evaluate_js('downloadFinished(true, "")')

            # 稍微等待，确保文件锁释放，让资源管理器能读取到文件
            time.sleep(0.5)

            if target_file:
                self.locate_file(target_file)

        except Exception as e:
            if "用户主动取消" in str(e):
                self._window.evaluate_js(f'downloadFinished(false, "已停止")')
            else:
                msg = str(e).replace('"', "'").replace('\n', ' ')
                self._window.evaluate_js(f'downloadFinished(false, "{msg[:40]}...")')


if __name__ == '__main__':
    api = Api()
    window = webview.create_window(
        title='Video Downloader Pro',
        html=HTML_TEMPLATE,
        js_api=api,
        width=540, height=660,
        resizable=False,
        background_color='#f3f4f6'
    )
    api.set_window(window)
    webview.start(debug=False)