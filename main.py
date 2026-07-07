import sys
import ftplib
import pandas as pd
from PyQt5.QtWidgets import (QApplication, QWidget, QVBoxLayout, QHBoxLayout,
                             QPushButton, QLineEdit, QTextEdit, QFileDialog, QLabel, QMessageBox)
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from pypinyin import pinyin, Style

# ==========================================
# 1. 核心逻辑区：字典生成
# ==========================================
def generate_password_dict(name):
    """根据中文名生成字典：[中文, 全拼, 首字母]"""
    variants = [name]
    
    # 全拼
    full_pinyin_raw = pinyin(name, style=Style.NORMAL)
    full_pinyin = "".join([item[0] for item in full_pinyin_raw])
    variants.append(full_pinyin)
    
    # 首字母
    initials_raw = pinyin(name, style=Style.FIRST_LETTER)
    initials = "".join([item[0] for item in initials_raw])
    variants.append(initials)
    
    return variants

# ==========================================
# 2. UI 界面与交互逻辑区
# ==========================================
class FTPCheckerUI(QWidget):
    def __init__(self):
        super().__init__()
        self.excel_path = ""
        self.success_creds = []
        self.initUI()

    def initUI(self):
        self.setWindowTitle('FTP 智能检索系统 v1.0')
        self.resize(650, 500)

        main_layout = QVBoxLayout()
        main_layout.setSpacing(15)

        # --- 第一排：FTP 配置 ---
        top_layout = QHBoxLayout()
        self.ftp_input = QLineEdit()
        self.ftp_input.setPlaceholderText("FTP 地址 (例: ftp.example.com)")
        self.course_input = QLineEdit()
        self.course_input.setPlaceholderText("课程关键字 (例: 操作系统)")

        top_layout.addWidget(QLabel("FTP地址:"))
        top_layout.addWidget(self.ftp_input, 2)
        top_layout.addWidget(QLabel("课程名:"))
        top_layout.addWidget(self.course_input, 1)

        # --- 第二排：文件选择 ---
        mid_layout = QHBoxLayout()
        self.file_label = QLineEdit()
        self.file_label.setPlaceholderText("请选择包含老师名单的 Excel 文件...")
        self.file_label.setReadOnly(True)
        
        self.btn_select_file = QPushButton("浏览名单")
        self.btn_select_file.clicked.connect(self.select_file)
        
        mid_layout.addWidget(self.file_label)
        mid_layout.addWidget(self.btn_select_file)

        # --- 第三排：控制按钮 ---
        self.btn_run = QPushButton("启动自动化检索")
        self.btn_run.setCursor(Qt.PointingHandCursor)
        self.btn_run.clicked.connect(self.start_task)

        # --- 第四排：日志输出 ---
        self.log_output = QTextEdit()
        self.log_output.setReadOnly(True)
        self.log_output.setPlaceholderText(">>> 系统初始化完成，等待任务指令...\n")

        main_layout.addLayout(top_layout)
        main_layout.addLayout(mid_layout)
        main_layout.addWidget(self.btn_run)
        main_layout.addWidget(self.log_output)

        self.setLayout(main_layout)
        self.apply_styles()

    def apply_styles(self):
        """黑绿配色极客风格"""
        self.setStyleSheet("""
            QWidget { background-color: #121212; color: #E0E0E0; font-family: 'Microsoft YaHei'; font-size: 13px; }
            QLabel { color: #A0A0A0; font-weight: bold; }
            QLineEdit { background-color: #1E1E1E; border: 1px solid #333333; padding: 8px; border-radius: 4px; color: #4CAF50; }
            QLineEdit:focus { border: 1px solid #4CAF50; }
            QPushButton { background-color: #2E7D32; color: white; border: none; padding: 10px; border-radius: 4px; font-weight: bold; }
            QPushButton:hover { background-color: #388E3C; }
            QPushButton:pressed { background-color: #1B5E20; }
            QPushButton:disabled { background-color: #333333; color: #777777; }
            QTextEdit { background-color: #000000; border: 1px solid #282828; padding: 10px; border-radius: 4px; color: #00FF00; font-family: 'Consolas', monospace; }
        """)

    def log(self, text):
        """线程安全的日志追加"""
        self.log_output.append(text)
        self.log_output.verticalScrollBar().setValue(self.log_output.verticalScrollBar().maximum())
        QApplication.processEvents() # 强制刷新 UI，防止主线程假死

    def select_file(self):
        options = QFileDialog.Options()
        file_path, _ = QFileDialog.getOpenFileName(self, "选择老师名单", "", "Excel Files (*.xlsx *.xls)", options=options)
        if file_path:
            self.excel_path = file_path
            self.file_label.setText(file_path)
            self.log(f"[*] 已加载 Excel 名单: {file_path}")

    def start_task(self):
        ftp_host = self.ftp_input.text().strip()
        course = self.course_input.text().strip()

        # ===== 清理FTP地址格式 =====
        if ftp_host.startswith("ftp://"):
            ftp_host = ftp_host[6:]
        if ftp_host.endswith("/"):
            ftp_host = ftp_host[:-1]
        
        # 如果有端口号，分离出来
        port = 21
        if ":" in ftp_host:
            parts = ftp_host.split(":")
            ftp_host = parts[0]
            try:
                port = int(parts[1])
            except ValueError:
                pass

        if not ftp_host or not course or not self.excel_path:
            QMessageBox.warning(self, "参数缺失", "请确保填写了 FTP地址、课程名，并选择了名单！")
            return

        self.btn_run.setEnabled(False)
        self.log(f"\n{'='*40}")
        self.log(f"[*] 任务启动 | 目标: {ftp_host}:{port} | 关键字: {course}")
        
        # 清空之前的成功凭据列表（只存储能进入课程目录的）
        self.success_creds = []
        ftp = None
        
        try:
            # 1. 读取 Excel 数据
            df = pd.read_excel(self.excel_path)
            teacher_list = df.iloc[:, 0].dropna().astype(str).tolist()
            self.log(f"[*] 成功读取 {len(teacher_list)} 位老师的名单。\n")

            # 2. 核心业务循环
            for idx, teacher in enumerate(teacher_list, 1):
                self.log(f"\n[{idx}/{len(teacher_list)}] 正在处理老师: 【{teacher}】")
                
                # 生成凭据字典：全拼和首字母，优先级由高到低
                pwd_dict = generate_password_dict(teacher)
                creds = [
                    (pwd_dict[1], pwd_dict[1]),  # (账号, 密码) = (全拼, 全拼)
                    (pwd_dict[2], pwd_dict[2]),  # (账号, 密码) = (首字母, 首字母)
                ]
                self.log(f"    生成凭据组合: {creds}")
                
                login_success = False
                found_course = False
                
                # 3. 遍历凭据尝试登录（优先级由高到低）
                for username, password in creds:
                    self.log(f"    -> 尝试登录: 账号={username}, 密码={password}")
                    
                    try:
                        ftp = ftplib.FTP()
                        ftp.encoding = 'gbk'
                        ftp.connect(ftp_host, port)
                        ftp.login(username, password)
                        login_success = True
                        self.log(f"    [✓] 登录成功！账号: {username}，密码: {password}")
                        
                        # 4. 登录成功后检索文件
                        try:
                            # 先尝试进入 "下载" 目录
                            try:
                                ftp.cwd("下载")
                                self.log(f"    [*] 已切换至目录: 下载")
                            except ftplib.error_perm:
                                self.log(f"    [*] '下载' 目录不存在，检查根目录")
                                ftp.cwd("/")
                                self.log(f"    [*] 当前在根目录")
                            
                            current_dir = ftp.pwd()
                            self.log(f"    [*] 当前目录: {current_dir}")
                            
                            # ===== 尝试进入课程目录 =====
                            try:
                                ftp.cwd(course)
                                self.log(f"    [✓] 成功进入目录: {course}")
                                found_course = True
                                
                                # ★★★ 只有当能进入课程目录时，才记录该凭据 ★★★
                                self.success_creds.append({
                                    'teacher': teacher,
                                    'username': username,
                                    'password': password
                                })
                                self.log(f"    ★★★ 找到有效账号: {username} / {password} ★★★")
                                
                                # 列出该目录的内容
                                file_list = ftp.nlst()
                                decoded_list = []
                                for f in file_list:
                                    try:
                                        if isinstance(f, bytes):
                                            decoded_list.append(f.decode('gbk'))
                                        else:
                                            decoded_list.append(f.encode('latin-1').decode('gbk'))
                                    except:
                                        decoded_list.append(str(f))
                                
                                self.log(f"    [*] '{course}' 目录内容: {decoded_list}")
                                
                            except ftplib.error_perm:
                                # 目录不存在或没权限，这是正常的
                                self.log(f"    [-] 当前账号没有 '{course}' 目录 (权限不足或不存在)")
                                # 直接跳过，继续执行
                            
                            except Exception as e:
                                self.log(f"    [!] 进入目录异常: {str(e)}")
                            
                        except Exception as e:
                            self.log(f"    [!] 目录操作失败: {str(e)}")
                        
                        # 登录成功并完成检索，跳出凭据循环
                        break
                        
                    except UnicodeDecodeError as e:
                        # 编码问题特殊处理
                        self.log(f"    [!] 编码错误，尝试其他编码...")
                        try:
                            if ftp:
                                ftp.quit()
                        except:
                            pass
                        ftp = None
                        # 尝试用latin-1编码（不会报错）
                        try:
                            ftp = ftplib.FTP()
                            ftp.encoding = 'latin-1'
                            ftp.connect(ftp_host, port)
                            ftp.login(username, password)
                            login_success = True
                            self.log(f"    [✓] 登录成功！(使用latin-1编码)")
                            
                            # 登录成功后检索文件
                            try:
                                # 先尝试进入 "下载" 目录
                                try:
                                    ftp.cwd("下载")
                                    self.log(f"    [*] 已切换至目录: 下载")
                                except ftplib.error_perm:
                                    self.log(f"    [*] '下载' 目录不存在，检查根目录")
                                    ftp.cwd("/")
                                    self.log(f"    [*] 当前在根目录")
                                
                                current_dir = ftp.pwd()
                                self.log(f"    [*] 当前目录: {current_dir}")
                                
                                # ===== 尝试进入课程目录 =====
                                try:
                                    ftp.cwd(course)
                                    self.log(f"    [✓] 成功进入目录: {course}")
                                    found_course = True
                                    
                                    # ★★★ 只有当能进入课程目录时，才记录该凭据 ★★★
                                    self.success_creds.append({
                                        'teacher': teacher,
                                        'username': username,
                                        'password': password
                                    })
                                    self.log(f"    ★★★ 找到有效账号: {username} / {password} ★★★")
                                    
                                    # 列出该目录的内容
                                    file_list = ftp.nlst()
                                    decoded_list = []
                                    for f in file_list:
                                        try:
                                            if isinstance(f, bytes):
                                                decoded_list.append(f.decode('gbk'))
                                            else:
                                                decoded_list.append(f.encode('latin-1').decode('gbk'))
                                        except:
                                            decoded_list.append(str(f))
                                    
                                    self.log(f"    [*] '{course}' 目录内容: {decoded_list}")
                                    
                                except ftplib.error_perm:
                                    self.log(f"    [-] 当前账号没有 '{course}' 目录 (权限不足或不存在)")
                                    
                                except Exception as e:
                                    self.log(f"    [!] 进入目录异常: {str(e)}")
                                
                            except Exception as e:
                                self.log(f"    [!] 目录操作失败: {str(e)}")
                            
                            # 登录成功并完成检索，跳出凭据循环
                            break
                            
                        except ftplib.error_perm:
                            self.log(f"    [✗] 登录失败: 权限拒绝 (latin-1编码)")
                            if ftp:
                                try:
                                    ftp.quit()
                                except:
                                    pass
                                ftp = None
                        except Exception as e2:
                            self.log(f"    [✗] 仍然失败: {str(e2)}")
                            if ftp:
                                try:
                                    ftp.quit()
                                except:
                                    pass
                                ftp = None
                        
                    except ftplib.error_perm:
                        self.log(f"    [✗] 登录失败: 权限拒绝")
                        if ftp:
                            try:
                                ftp.quit()
                            except:
                                pass
                            ftp = None
                    except Exception as e:
                        self.log(f"    [!] 连接异常: {str(e)}")
                        if ftp:
                            try:
                                ftp.quit()
                            except:
                                pass
                            ftp = None
                
                if not login_success:
                    self.log(f"    [✗] 所有凭据尝试失败，跳过该老师")
                elif not found_course:
                    self.log(f"    [*] 登录成功但没有 '{course}' 目录")
                
                # 确保每次循环结束关闭连接
                if ftp:
                    try:
                        ftp.quit()
                    except:
                        pass
                    ftp = None
                
                # 适当延迟，避免触发防火墙/网管策略
                if idx < len(teacher_list):
                    import time
                    time.sleep(2)
                    self.log(f"    [*] 等待2秒后继续下一个...")

            # ===== 任务结束，输出汇总信息 =====
            self.log("\n" + "="*50)
            self.log(f"[*] 拥有 '{course}' 目录的账号汇总:")
            self.log("="*50)
            if self.success_creds:
                for idx, cred in enumerate(self.success_creds, 1):
                    self.log(f"  {idx}. 老师: {cred['teacher']} | 账号: {cred['username']} | 密码: {cred['password']}")
                self.log("="*50)
                self.log(f"[*] 共找到 {len(self.success_creds)} 个拥有 '{course}' 目录的账号")
            else:
                self.log(f"  没有找到拥有 '{course}' 目录的账号")
                self.log("="*50)
            self.log("\n[+] 所有名单遍历完毕，任务结束！")
            self.log(f"{'='*40}\n")

        except Exception as e:
            self.log(f"[!] 发生严重错误: {str(e)}")
            import traceback
            self.log(traceback.format_exc())
            
        finally:
            # 确保最终关闭连接
            if ftp:
                try:
                    ftp.quit()
                except:
                    pass
            self.btn_run.setEnabled(True)
# ==========================================
# 3. 程序入口
# ==========================================
if __name__ == '__main__':
    # 适配高分屏缩放
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling)
    app = QApplication(sys.argv)
    
    window = FTPCheckerUI()
    window.show()
    
    sys.exit(app.exec_())