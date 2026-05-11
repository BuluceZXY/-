from flask import Flask, render_template, request, jsonify, session, redirect, url_for
from flask_cors import CORS
import snap7
from snap7.util import *
import threading
import time
import openpyxl
from datetime import datetime
import matplotlib.pyplot as plt
import io
import base64
from werkzeug.security import generate_password_hash, check_password_hash

app = Flask(__name__)
app.secret_key = 'your_secret_key_here'  # Change this to a secure key
CORS(app)  # 允许跨域访问，支持其他设备连接

# Global configurations (same as original)
USER_INFO = {
    "admin": generate_password_hash("123456"),
    "operator": generate_password_hash("123")
}
SUPPORTED_TYPES = ["int", "float", "bool"]
DEFAULT_VARIABLES = [
    {"name": "转速", "address": "DB1.DBD0", "data_type": "int", "db_num": 1, "start": 0, "bit": 0},
    {"name": "压力", "address": "DB1.DBD4", "data_type": "int", "db_num": 1, "start": 4, "bit": 0},
    {"name": "温度", "address": "DB1.DBD8", "data_type": "float", "db_num": 1, "start": 8, "bit": 0},
    {"name": "运行状态", "address": "DB1.DBX12.0", "data_type": "bool", "db_num": 1, "start": 12, "bit": 0}
]
ALARM_THRESHOLD = {
    "DB1.DBD0": {"min": 0, "max": 100},
    "DB1.DBD4": {"min": 20, "max": 80},
    "DB1.DBD8": {"min": 0, "max": 100}
}
DEFAULT_RECIPE = {
    "配方1": {"DB1.DBD0": 50, "DB1.DBD4": 50, "DB1.DBD8": 50.0},
    "配方2": {"DB1.DBD0": 30, "DB1.DBD4": 70, "DB1.DBD8": 60.0},
    "配方3": {"DB1.DBD0": 70, "DB1.DBD4": 30, "DB1.DBD8": 40.0}
}
LOG_PATH = "PLC监控日志.xlsx"
RECONNECT_INTERVAL = 5

# Global instances
plc = None
data_recorder = None
alarm_system = None
recipe_manager = None
variables = []
var_data = {}
history_data = {"time": []}
monitor_run = False

class SiemensPLC:
    def __init__(self, ip="192.168.0.1"):
        self.ip = ip
        self.client = snap7.client.Client()
        self.connected = False
        self.reconnect_flag = False

    def connect(self):
        try:
            self.client.connect(self.ip, 0, 1)
            self.connected = self.client.get_connected()
            self.reconnect_flag = False
            return self.connected
        except Exception as e:
            self.connected = False
            self.reconnect_flag = True
            return False

    def disconnect(self):
        try:
            self.client.disconnect()
            self.connected = False
            self.reconnect_flag = False
        except Exception as e:
            pass

    def read_db(self, db_num, start, size, data_type="int"):
        try:
            if not self.connected:
                return None
            data = self.client.db_read(db_num, start, size)
            if not data:
                return None
            if data_type == "int":
                return get_int(data, 0)
            elif data_type == "float":
                return get_real(data, 0)
            elif data_type == "bool":
                return get_bool(data, 0, 0)
            else:
                return data
        except Exception as e:
            return None

    def write_db(self, db_num, start, value, data_type="int", bit=0):
        try:
            if not self.connected:
                return False
            if data_type == "bool":
                data = bytearray(1)
                set_bool(data, 0, bit, value)
                self.client.db_write(db_num, start, data)
            else:
                data = bytearray(4)
                if data_type == "int":
                    set_int(data, 0, value)
                elif data_type == "float":
                    set_real(data, 0, value)
                self.client.db_write(db_num, start, data)
            return True
        except Exception as e:
            return False

class DataRecorder:
    def __init__(self, path=LOG_PATH):
        self.path = path
        self.init_excel()

    def init_excel(self):
        try:
            wb = openpyxl.load_workbook(self.path)
        except:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "PLC监控数据"
            headers = ["时间", "PLC连接状态"] + [f"{v['name']}({v['address']})" for v in DEFAULT_VARIABLES] + ["报警信息"]
            ws.append(headers)
            wb.save(self.path)

    def write_data(self, plc_status, *var_values, alarm_info="无"):
        try:
            wb = openpyxl.load_workbook(self.path)
            ws = wb.active
            now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            row_data = [now, plc_status] + list(var_values) + [alarm_info]
            ws.append(row_data)
            wb.save(self.path)
        except Exception as e:
            pass

class AlarmSystem:
    def __init__(self):
        self.alarm_flag = False
        self.alarm_log = []

    def check_alarm(self, var_name, value):
        if var_name not in ALARM_THRESHOLD:
            return False, ""
        min_val = ALARM_THRESHOLD[var_name]["min"]
        max_val = ALARM_THRESHOLD[var_name]["max"]
        if value < min_val or value > max_val:
            alarm_msg = f"[{datetime.now().strftime('%H:%M:%S')}] 报警：{var_name} = {value}，超出阈值（{min_val}-{max_val}）"
            self.alarm_flag = True
            self.alarm_log.append(alarm_msg)
            return True, alarm_msg
        else:
            if self.alarm_flag:
                self.alarm_flag = False
            return False, ""

class RecipeManager:
    def __init__(self):
        self.recipes = DEFAULT_RECIPE

    def save_recipe(self, recipe_name, params):
        self.recipes[recipe_name] = params
        return True

    def load_recipe(self, recipe_name):
        if recipe_name in self.recipes:
            return self.recipes[recipe_name]
        else:
            return None

    def delete_recipe(self, recipe_name):
        if recipe_name in self.recipes and recipe_name not in DEFAULT_RECIPE:
            del self.recipes[recipe_name]
            return True
        else:
            return False

def init_globals():
    global plc, data_recorder, alarm_system, recipe_manager, variables, var_data, history_data
    plc = SiemensPLC()
    data_recorder = DataRecorder()
    alarm_system = AlarmSystem()
    recipe_manager = RecipeManager()
    variables = DEFAULT_VARIABLES.copy()
    var_data = {}
    history_data = {"time": []}
    for var in variables:
        var_id = var["address"]
        var_data[var_id] = {"value": 0, "data_type": var["data_type"], "name": var["name"]}
        history_data[var_id] = []

init_globals()

@app.route('/')
def index():
    if 'user' not in session:
        return redirect(url_for('login'))
    return render_template('index.html')

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']
        if username in USER_INFO and check_password_hash(USER_INFO[username], password):
            session['user'] = username
            return redirect(url_for('index'))
        else:
            return render_template('login.html', error="用户名或密码错误")
    return render_template('login.html')

@app.route('/logout')
def logout():
    session.pop('user', None)
    return redirect(url_for('login'))

@app.route('/api/connect', methods=['POST'])
def connect():
    if 'user' not in session:
        return jsonify({'success': False, 'message': '未登录'})
    ip = request.json.get('ip', '192.168.0.1')
    plc.ip = ip
    ok = plc.connect()
    return jsonify({'success': ok, 'message': '连接成功' if ok else '连接失败'})

@app.route('/api/disconnect', methods=['POST'])
def disconnect():
    global monitor_run
    plc.disconnect()
    monitor_run = False
    return jsonify({'success': True})

@app.route('/api/data')
def get_data():
    if 'user' not in session:
        return jsonify({'error': '未登录'})
    data = {
        'plc_status': '已连接' if plc.connected else '未连接',
        'variables': {}
    }
    for var in variables:
        var_id = var['address']
        data['variables'][var_id] = {
            'name': var['name'],
            'value': var_data[var_id]['value'],
            'data_type': var['data_type']
        }
    return jsonify(data)

@app.route('/api/write', methods=['POST'])
def write_var():
    if 'user' not in session:
        return jsonify({'success': False, 'message': '未登录'})
    var_id = request.json['var_id']
    value = request.json['value']
    # Find the variable
    var = next((v for v in variables if v['address'] == var_id), None)
    if not var:
        return jsonify({'success': False, 'message': '变量不存在'})
    try:
        if var['data_type'] == 'int':
            val = int(value)
        elif var['data_type'] == 'float':
            val = float(value)
        elif var['data_type'] == 'bool':
            val = value.lower() in ('true', '1', '是', 'yes')
        ok = plc.write_db(var['db_num'], var['start'], val, var['data_type'], var['bit'])
        return jsonify({'success': ok, 'message': '写入成功' if ok else '写入失败'})
    except:
        return jsonify({'success': False, 'message': '数据类型错误'})

@app.route('/api/start_monitor', methods=['POST'])
def start_monitor():
    global monitor_run
    if not plc.connected:
        return jsonify({'success': False, 'message': '请先连接PLC'})
    if not monitor_run:
        monitor_run = True
        threading.Thread(target=monitor_thread, daemon=True).start()
    return jsonify({'success': True})

@app.route('/api/stop_monitor', methods=['POST'])
def stop_monitor():
    global monitor_run
    monitor_run = False
    return jsonify({'success': True})

def monitor_thread():
    global monitor_run
    while monitor_run:
        read_vars()
        time.sleep(0.5)

def read_vars():
    if not plc.connected:
        return
    var_values = []
    alarm_info = "无"
    for var in variables:
        var_id = var["address"]
        data_type = var["data_type"]
        db_num = var["db_num"]
        start = var["start"]
        bit = var["bit"]
        size = 1 if data_type == "bool" else 4
        val = plc.read_db(db_num, start, size, data_type)
        if val is not None:
            var_data[var_id]["value"] = val
            if data_type != "bool" and var_id in ALARM_THRESHOLD:
                alarm_flag, alarm_msg = alarm_system.check_alarm(var_id, val)
                if alarm_flag:
                    alarm_info = alarm_msg
            var_values.append(val)
    plc_status = "已连接" if plc.connected else "未连接"
    data_recorder.write_data(plc_status, *var_values, alarm_info)
    update_history()

def update_history():
    now = datetime.now().strftime("%H:%M:%S")
    if len(history_data["time"]) >= 100:
        history_data["time"].pop(0)
        for var in variables:
            var_id = var["address"]
            if var_id in history_data:
                history_data[var_id].pop(0)
    history_data["time"].append(now)
    for var in variables:
        var_id = var["address"]
        if var_id in var_data and var_id in history_data:
            history_data[var_id].append(var_data[var_id]["value"])

@app.route('/api/chart_data')
def chart_data():
    if 'user' not in session:
        return jsonify({'error': '未登录'})
    data = {
        'time': history_data['time'],
        'series': []
    }
    for var in variables:
        var_id = var['address']
        if var['data_type'] in ('int', 'float') and var_id in history_data:
            data['series'].append({
                'name': var['name'],
                'data': history_data[var_id]
            })
    return jsonify(data)

if __name__ == '__main__':
    import os
    host = os.environ.get('HOST', '0.0.0.0')
    port = int(os.environ.get('PORT', 5000))
    debug = os.environ.get('DEBUG', 'False').lower() == 'true'
    app.run(host=host, port=port, debug=debug)