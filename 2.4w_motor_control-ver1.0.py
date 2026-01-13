"""
$6.0w_motor_control-ver0.3.6
2025/3/13

192.168.1.1 网关
192.168.1.99:502 2.4w电机
192.168.1.121:8802 3.6w电机
192.168.1.122:8802 3k电机
192.168.1.123:8802 6w电机
"""

import sys
import os
import time  # 时间
import socket  # tcp
import configparser
from openpyxl import load_workbook, Workbook

from PyQt5 import uic  # 加载ui文件
from PyQt5.QtWidgets import QWidget, QApplication
from PyQt5.QtChart import QChart, QValueAxis, QChartView, QLineSeries
from PyQt5.Qt import QThread, QPainter, pyqtSignal, Qt  # qt多线程



def _create_default_config( config_file):
    """创建默认配置文件"""
    config['DEFAULT'] = {
        'maxspe': '24000',
        'rotrate': '1.0',
        'addrip':'192.168.1.99',
        'addrport':'502'
    }
    with open(config_file, 'w', encoding='utf-8') as f:
        config.write(f)
    print(f"已创建默认配置文件: {config_file}")
# 创建配置解析器
config = configparser.ConfigParser()
config_file = './config.ini'
# 如果配置文件不存在，创建默认配置
if not os.path.exists(config_file):
    _create_default_config(config_file)
# 读取配置文件
config.read(config_file)
# 从配置文件中获取属性值
maxspe = config.getint('DEFAULT', 'maxspe', fallback=24000)
rotrate = config.getfloat('DEFAULT', 'rotrate', fallback=1)
addrip = config.get('DEFAULT', 'addrip', fallback='192.168.1.99')
addrport=config.getint('DEFAULT', 'addrport', fallback=502)


current_file_path = __file__# 获取当前文件的完整路径
file_name = os.path.basename(current_file_path)[:-3]# 提取文件名（不包括路径和后缀）
print("当前版本:", file_name)

class MyWindow(QWidget):
    def __init__(self):
        super().__init__()

        self.init_ui()
        self.connect_signals()  # 绑定触发事件
        self.update_data_thread = DataThread()  # 创建线程1
        self.update_data_thread.start()
        # self.addr = ('192.168.1.123', 8802)
        # # self.addr = ('115.231.232.56', 15293)
        self.rotrate = rotrate# 转速比率,输入转速与实际转速的比值
        self.addr = (addrip, addrport)
        self.maxrot = maxspe
        self.flag = 0  # 设定启动允许前提
        self.i = 0
        self.t = 0
        self.beforespeedrx = 0
        self.runnum = 0
        self.speed_setting = []
        self.time1_setting = []
        self.time2_setting = []
        self.txhead='00000000000600'

    def init_ui(self):
        # print(self.ui.__dict__)  # 查看ui文件中有哪些控件
        self.ui = uic.loadUi("./_internal/motor_control.ui")
        # 连接状态设定
        self.ui.labver.setText(file_name)  # 版本号
        self.labconn = self.ui.labconn  # 连接状态
        self.btnlink = self.ui.btnlink  # 连接按钮
        self.btnread = self.ui.btnread  # 读取当前电机数据
        # 电机参数设定
        self.box1 = self.ui.L12
        self.intupt = self.ui.intupt  # 设定加速时间
        self.btnupt = self.ui.btnupt
        self.intdot = self.ui.intdot  # 设定减速时间
        self.btndot = self.ui.btndot
        self.introt = self.ui.introt  # 设定转速
        self.btnrot = self.ui.btnrot
        # 电机控制
        self.btnrun1 = self.ui.btnrun1  # 正转启动
        self.btnrun2 = self.ui.btnrun2  # 反转启动
        self.btnst1 = self.ui.btnst1  # 减速停机
        self.btnst2 = self.ui.btnst2  # 断电急停
        self.btnst3 = self.ui.btnst3  # 阻尼急停
        self.btnget = self.ui.btnget  # 开始采集
        # 指令输入
        self.wrigra = self.ui.wrigra  # 显示指令
        self.intgra = self.ui.intgra  # 指令输入
        self.btngra = self.ui.btngra  # 发送指令
        self.btncln = self.ui.btncln  # 清空指令文本框
        # 电机状态显示
        self.ledupt = self.ui.ledupt  # 加速时间
        self.leddot = self.ui.leddot  # 减速时间
        self.ledsetrot = self.ui.ledsetrot  # 设定转速
        self.ledgetrot = self.ui.ledgetrot  # 当前转速
        self.ledtor = self.ui.ledtor  # 转矩
        self.ledcur = self.ui.ledcur  # 电流
        self.ledrunnun = self.ui.ledrunnum  # 电流
        # 多段速
        self.rbtnperiod = self.ui.rbtnperiod  # 按照匀速运动时时间段设定
        self.rbtnpoint = self.ui.rbtnpoint  # 按照启动后对应时间点设定
        self.btnmutset = self.ui.btnmutset  # 确认读取多段速配置
        self.btnmutrun = self.ui.btnmutrun  # 开始执行多段速
        self.wrimut = self.ui.wrimut  # 多段速信息显示
        self.lcdmut = self.ui.lcdmut  # 当前阶段剩余时间
        self.lcdmut.display('-')  # 显示预设为'-'
        self.btnmutcln = self.ui.btnmutcln  # 清空多段速文本框
        # 速度曲线图
        self.paper = self.ui.plorot
        self.plot_qchart = QChartViewPlot()
        self.paper.setChart(self.plot_qchart)
        self.paper.setRenderHint(QPainter.Antialiasing)  # 抗锯齿
        self.paper.setRubberBand(QChartView.RectangleRubberBand)

    # 触发事件连接
    def connect_signals(self):
        self.btnlink.clicked.connect(self.btnlinkcli)  # 连接电机tcp
        self.btnread.clicked.connect(self.btnreadcli)  # 读取电机状态
        self.btnupt.clicked.connect(self.btnupcli)  # 设定加速时间
        self.btndot.clicked.connect(self.btndocli)  # 设定减速时间
        self.btnrot.clicked.connect(self.btnrocli)  # 设定转速

        self.btnrun1.clicked.connect(self.btnruncli1)  # 正转启动
        self.btnrun2.clicked.connect(self.btnruncli2)  # 反转启动
        self.btnget.clicked.connect(self.btngetcli)  # 采集转速
        self.btnst1.clicked.connect(self.btnst1cli)  # 减速停止
        self.btnst2.clicked.connect(self.btnst2cli)  # 断电急停
        self.btnst3.clicked.connect(self.btnst3cli)  # 阻尼急停

        self.btnmutset.clicked.connect(self.btnmutsetcli)  # 确认读取多段速配置
        self.btnmutrun.clicked.connect(self.btnmutruncli)  # 开始执行多段速
        self.btnmutcln.clicked.connect(self.btnmutclncli)  # 清空多段速文本框

        self.btngra.clicked.connect(self.btngracli)  # 发送指令
        self.btncln.clicked.connect(self.btnclncli)  # 清除指令文本

    ##############################################################################################################

    # 连接电机服务器地址
    def btnlinkcli(self):
        print("btnlinkcli")
        if self.btnlink.text() == "连接":
            self.s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
            self.s.settimeout(1.0)  # 设定超时时间
            self.rx = self.s.connect_ex(self.addr)
            if self.rx == 0:
                self.wrigra.append("info:" + "  successfully")
                self.box1.setEnabled(True)
                self.btngra.setEnabled(True)
                self.btnread.setEnabled(True)
                self.btnlink.setText("断开连接")
                self.labconn.setText("connected")
                return 0
            else:
                print(self.rx)
                self.wrigra.append("err:" + "connected unsuccessfully [" + str(self.rx) + "]")
                return 0
        elif self.btnlink.text() == "断开连接":
            self.s.close()
            self.wrigra.append("info:" + "connection closed")
            self.box1.setEnabled(False)
            self.btngra.setEnabled(False)
            self.btnread.setEnabled(False)
            self.btnlink.setText("连接")
            self.labconn.setText("unconnected")
            return 0
        else:
            self.wrigra.append("err:" + "button name error")
            return 1

    # 读取电机当前状态
    def btnreadcli(self):
        print("btnreadcli")
        # 读取当前速度
        self.txdat='0303e80001'
        self.s.sendall(bytearray.fromhex(self.txhead+self.txdat))
        self.wrigra.append("读取状态tx:" +self.txdat)
        try:
            self.rxdat = self.s.recv(1024).hex()
            self.wrigra.append("读取状态rx:" + self.rxdat[14:])
            self.dat = round(int(self.rxdat[18:22], 16)*self.rotrate/10)  # 读取当前转速
            self.ledgetrot.display(self.dat)

        except socket.timeout:
            self.wrigra.append("读取状态rx:" + "[Time out]")

        # 读取设定速度
        self.txdat='0303f10001'
        self.s.sendall(bytearray.fromhex(self.txhead+self.txdat))
        self.wrigra.append("读取状态tx:" + self.txdat)
        try:
            self.rxdat = self.s.recv(1024).hex()
            self.wrigra.append("读取状态rx:" + self.rxdat[14:])
            self.ledsetrot.display(round(int(self.rxdat[18:22], 16)*self.rotrate/10))  # 读取设定转速
        except socket.timeout:
            self.wrigra.append("读取状态rx:" + "[Time out]")

        # 读取加减速时间
        self.txdat = '0305820002'
        self.s.sendall(bytearray.fromhex(self.txhead + self.txdat))
        self.wrigra.append("读取状态tx:" + self.txdat)
        try:
            self.rxdat = self.s.recv(1024).hex()
            self.wrigra.append("读取状态rx:" + self.rxdat[14:])
            self.ledupt.display(int(self.rxdat[18:22], 16) / 100)
            self.leddot.display(int(self.rxdat[22:26], 16) / 100)
        except socket.timeout:
            self.wrigra.append("读取状态rx:" + "[Time out]")

    # 加速时间设定
    def btnupcli(self):
        print("btnupcli")
        self.upt = self.intupt.text()
        if self.upt != "" and 0 < int(self.upt) < 320:
            self.ledupt.display(int(self.upt))
            self.txdat = '060582' + hex(round(int(self.upt) * 100))[2:].zfill(4)
            self.s.sendall(bytearray.fromhex(self.txhead + self.txdat))
            self.wrigra.append("加速设定tx:" + self.txdat + '****')
            try:
                self.rxdat = self.s.recv(1024).hex()
                self.wrigra.append("加速设定rx:" + self.rxdat)
                print("加速时间:" + str(self.upt))
                return 0
            except socket.timeout:
                self.wrigra.append("加速设定rx:" + "[Time out]")

    # 减速时间设定
    def btndocli(self):
        print("btndocli")
        self.dot = self.intdot.text()
        if self.dot != "" and 0 < int(self.dot) < 320:
            self.leddot.display(int(self.dot))
            print(self.dot)
            self.txdat = '060583' + hex(round(int(self.upt) * 100))[2:].zfill(4)
            self.s.sendall(bytearray.fromhex(self.txhead + self.txdat))
            self.wrigra.append("减速设定tx:" + self.txdat + '****')
            try:
                self.rxdat = self.s.recv(1024).hex()
                self.wrigra.append("减速设定rx:" + self.rxdat)
                print("减速时间:" + str(self.dot))
                return 0
            except socket.timeout:
                self.wrigra.append("减速设定rx:" + "[Time out]")

    # 速度设定
    def btnrocli(self):
        print("btnrocli")
        self.rot = self.introt.text()
        if self.rot != "" and 0 <= int(self.rot) <= self.maxrot:
            self.ledsetrot.display(int(self.rot))
            self.txdat = '0605FE' + hex(round(int(self.rot) / self.rotrate))[2:].zfill(4)
            self.s.sendall(bytearray.fromhex(self.txhead + self.txdat))
            self.wrigra.append("转速设定tx:" + self.txdat)
            try:
                self.rxdat = self.s.recv(1024).hex()
                self.wrigra.append("转速设定rx:" + self.rxdat[14:])
                print("设定转速:" + str(self.rot))
                return 0
            except socket.timeout:
                self.wrigra.append("转速设定rx:" + "[Time out]")
        else:
            self.wrigra.append("转速设定err:" + "Input err")

    # 开启正转
    def btnruncli1(self):
        self.flag = 1
        print("btnrun1li")
        self.btnrun2.setEnabled(False)
        self.btnrun2.setStyleSheet("")  # 按钮背景变黄
        self.btnrun1.setStyleSheet("QPushButton {background-color: green}")  # 按钮背景变绿
        self.btnst2.setStyleSheet("QPushButton {background-color: red}")  # 按钮背景变红
        if self.flag == 1:
            self.txdat = '0605FB040F'
            self.s.sendall(bytearray.fromhex(self.txhead + self.txdat))
            self.wrigra.append("开启正转tx:" + self.txdat)
            try:
                self.rxdat = self.s.recv(1024).hex()
                self.wrigra.append("开启正转rx:" + self.rxdat[14:])
                print("电机正转")
                return 0
            except socket.timeout:
                self.wrigra.append("开启正转rx:" + "[Time out]")

    # 开启反转
    def btnruncli2(self):
        self.flag = 1
        print("btnrun2li")
        self.btnrun1.setEnabled(False)
        self.btnrun1.setStyleSheet("")
        self.btnrun2.setStyleSheet("QPushButton {background-color: green}")  # 按钮背景变绿
        self.btnst2.setStyleSheet("QPushButton {background-color: red}")  # 按钮背景变红
        if self.flag == 1:
            self.txdat = '0605FB0C0F'
            self.s.sendall(bytearray.fromhex(self.txhead + self.txdat))
            self.wrigra.append("开启反转tx:" + self.txdat)
            try:
                self.rxdat = self.s.recv(1024).hex()
                self.wrigra.append("开启反转rx:" + self.rxdat[14:])
                print("电机反转")
                return 0
            except socket.timeout:
                self.wrigra.append("开启反转rx:" + "[Time out]")

    # 减速停止
    def btnst1cli(self):
        self.flag = 0
        print("btnst1li")
        self.btnrun1.setEnabled(True)
        self.btnrun2.setEnabled(True)
        self.btnrun1.setStyleSheet("")
        self.btnrun2.setStyleSheet("")
        self.btnst1.setStyleSheet("")
        self.btnst2.setStyleSheet("")
        self.btnst3.setStyleSheet("")
        self.txdat = '0605FB0407'
        self.s.sendall(bytearray.fromhex(self.txhead + self.txdat))
        self.wrigra.append("减速停止tx:" + self.txdat)
        try:
            self.rxdat = self.s.recv(1024).hex()
            self.wrigra.append("减速停止rx:" + self.rxdat[14:])
            print("减速停止")
        except socket.timeout:
            self.wrigra.append("减速停止rx:" + "[Time out]")

    # 断电急停
    def btnst2cli(self):
        self.flag = 0
        print("btnst2cli")
        self.btnrun1.setEnabled(True)
        self.btnrun2.setEnabled(True)
        self.btnrun1.setStyleSheet("")
        self.btnrun2.setStyleSheet("")
        self.btnst1.setStyleSheet("")
        self.btnst2.setStyleSheet("")
        self.btnst3.setStyleSheet("")
        self.txdat = '0605FB040C'
        self.s.sendall(bytearray.fromhex(self.txhead + self.txdat))
        self.wrigra.append("断电急停tx:" +self.txdat)
        try:
            self.rxdat = self.s.recv(1024).hex()
            self.wrigra.append("断电急停rx:" + self.rxdat[14:])
        except socket.timeout:
            self.wrigra.append("断电急停rx:" + "[Time out]")
        print("断电急停")

    # 阻尼急停
    def btnst3cli(self):
        self.flag = 0
        print("btnst3cli")
        self.btnrun1.setEnabled(True)
        self.btnrun2.setEnabled(True)
        self.btnrun1.setStyleSheet("")
        self.btnrun2.setStyleSheet("")
        self.btnst1.setStyleSheet("")
        self.btnst2.setStyleSheet("")
        self.btnst3.setStyleSheet("")
        self.txdat = '0605FB040E'
        self.s.sendall(bytearray.fromhex(self.txhead + self.txdat))
        self.wrigra.append("阻尼急停tx:" +self.txdat)
        try:
            self.rxdat = self.s.recv(1024).hex()
            self.wrigra.append("阻尼急停rx:" + self.rxdat)
        except socket.timeout:
            self.wrigra.append("阻尼急停rx:" + "[Time out]")
        print("阻尼急停")

    # 采集转速
    def btngetcli(self):
        print("btngetcli")
        if self.btnget.text() == '开始采集':
            self.update_data_thread._signal_update.connect(self.update_data_thread_slot)
            self.wrigra.append("info:" + "Start collecting")
            self.btnlink.setEnabled(False)
            self.nowtimes = time.strftime("%Y-%m-%d-%H%M%S", time.localtime())
            self.spdxlsxfile = f"{self.nowtimes}.xlsx"
            self.spdwb = Workbook()  # 创建一个新的工作簿
            self.spdws = self.spdwb.active  # 选择默认的工作表
            self.spdxlsxdata = [
                ['时间', '转速(RPM)', '电流(A)', '转矩(%)', '']
            ]
            self.btnget.setText('停止采集')
            self.btnget.setStyleSheet("QPushButton {background-color: cyan}")  # 按钮背景变黄
            return 0
        elif self.btnget.text() == '停止采集':
            self.update_data_thread._signal_update.disconnect(self.update_data_thread_slot)
            self.wrigra.append("info:" + "End collecting")
            self.btnlink.setEnabled(True)
            for spdrow in self.spdxlsxdata:
                self.spdws.append(spdrow)
            self.spdwb.save(self.spdxlsxfile)  # 保存工作簿为当前时间命名的文件
            self.btnget.setText('开始采集')
            self.btnget.setStyleSheet("")  # 按钮背景变默认
            return 0

    # 确认读取多段速配置
    def btnmutsetcli(self):
        self.xlsxfile = 'Multi-stage_setting.xlsx'
        self.wb = load_workbook(self.xlsxfile)
        self.sheets = self.wb.worksheets
        self.wrimut.append("读取多段速配置文件")
        self.wrigra.append("info:" + "Read config file")
        self.speed_setting.clear()
        self.time1_setting.clear()
        self.time2_setting.clear()
        # 按照匀速运动时时间段设定
        if self.rbtnperiod.isChecked():
            self.mode = 1
            self.wrimut.append("按照匀速运动时时间段设定")
            self.wrigra.append("info:" + "Period mode")
            self.sht = self.sheets[0]
            self.time2_setting.clear()
            for cel1 in self.sht['b']:
                self.speed_setting.append(cel1.value)
            for cel2 in self.sht['c']:
                self.time1_setting.append(cel2.value)
            self.wrimut.append("------------------------------")
            self.i = 0
            self.wrimut.append("速度(rpm)".ljust(10, "_") + "时间段(s)")
            print(self.time1_setting)
            print(self.speed_setting)
            while self.i < len(self.speed_setting) - 1:
                self.i += 1
                if 0 <= self.speed_setting[self.i] <= self.maxrot and 0 < self.time1_setting[self.i]:
                    self.wrimut.append(str(self.speed_setting[self.i]).ljust(12, "_") + str(self.time1_setting[self.i]))
                else:
                    self.wrimut.append("配置文件问题，在第" + str(self.i + 1) + "行")
                    self.wrigra.append("err:" + "Config file err")
                    break
            if self.btnget.text() == "停止采集":
                self.btnmutrun.setEnabled(True)
            else:
                self.wrimut.append("若要启动多段速，请先开始采集")
            self.wrimut.append("==============================")
        # 按照启动后对应时间点设定
        elif self.rbtnpoint.isChecked():
            self.mode = 2
            self.wrimut.append("按照启动后对应时间点设定")
            self.wrigra.append("info:" + "Point mode")
            sht = self.sheets[1]
            for cel1 in sht['b']:
                self.time2_setting.append(cel1.value)
            for cel2 in sht['c']:
                self.speed_setting.append(cel2.value)
            self.wrimut.append("------------------------------")
            self.i = 0
            self.wrimut.append("时间点(s)".ljust(9, "_") + "速度(rpm)")
            print(self.time2_setting)
            print(self.speed_setting)
            while self.i < len(self.speed_setting) - 1:
                self.i += 1
                if self.i < 2:
                    if (0 <= self.speed_setting[self.i] <= self.maxrot) and (0 <= self.time2_setting[self.i]):
                        self.wrimut.append(
                            str(self.time2_setting[self.i]).ljust(12, "_") + str(self.speed_setting[self.i]))
                    else:
                        self.wrimut.append("配置文件问题，在第" + str(self.i + 1) + "行")
                        self.wrigra.append("err:" + "Config file err")
                        break
                else:
                    if (0 <= self.speed_setting[self.i] <= self.maxrot) and (
                            self.time2_setting[self.i - 1] < self.time2_setting[self.i]):
                        self.wrimut.append(
                            str(self.time2_setting[self.i]).ljust(12, "_") + str(self.speed_setting[self.i]))
                    else:
                        self.wrimut.append("配置文件问题，在第" + str(self.i + 1) + "行")
                        self.wrigra.append("err:" + "Config file err")
                        break
            if self.speed_setting[self.i]:
                self.wrimut.append("警告，结束时转速不为0")
                self.wrigra.append("warn:" + "The end speed is not zero")
            if self.btnget.text() == "停止采集":
                self.btnmutrun.setEnabled(True)
            else:
                self.wrimut.append("若要启动多段速，请先开始采集")
            self.wrimut.append("==============================")
        else:
            self.wrigra.append("err:" + "Multi-stage setting err")
            self.wrimut.append("配置多段速错误")

    # 执行多段速
    def btnmutruncli(self):
        print("btnmutruncli")
        # 正常启动多段速
        if self.btnmutrun.text() == "多段速启动" and self.btnget.text() == "停止采集":
            self.btnmutset.setEnabled(False)
            self.btnmutcln.setEnabled(False)
            self.btnget.setEnabled(False)  # 禁用停止采集按钮
            self.wrimut.append("多段速启动")
            self.wrigra.append("info:" + "Multi-stage speed mode")
            self.btnmutrun.setText("多段速重置")
            self.flag = 1
            self.btnmutrun.setEnabled(False)
            # 按照匀速运动时时间段设定
            if self.mode == 1:
                # self.rbtnperiod.clicked()
                self.txdat = '00000000000600060002' + hex(round(self.speed_setting[1] / 2))[2:].zfill(4)  # 设定第一转速
                self.s.sendall(bytearray.fromhex(self.txdat))
                self.wrigra.append("tx:" + self.txdat + '****')

                try:
                    self.rxdat = self.s.recv(1024).hex()
                    self.wrigra.append("rx:" + self.rxdat)
                    self.lcdmut.display('-')
                except socket.timeout:
                    self.rxdat = "[Time out]"
                    self.wrimut.append("读取故障，请立即改为手动设定速度或者停机")
                    self.lcdmut.display('-1')
                    print(self.rxdat)
                self.txdat = '000000000006000600010882'  # 启动
                self.s.sendall(bytearray.fromhex(self.txdat))
                self.wrigra.append("tx:" + self.txdat + '****')

                try:
                    self.rxdat = self.s.recv(1024).hex()
                    self.wrigra.append("rx:" + self.rxdat)
                    self.wrimut.append("*已设定转速" + str(self.speed_setting[self.i]) + "rpm")
                    self.lcdmut.display('-')
                    self.i = 1
                    self.t = 0
                    self.flag = 1

                except socket.timeout:
                    self.rxdat = "[Time out]"
                    self.wrimut.append("读取故障，请立即改为手动设定速度或者停机")
                    self.lcdmut.display('-1')
                    print(self.rxdat)
                self.update_data_thread._signal_update.connect(self.Multi_stage_speed_set1)

            # 按照启动后对应时间点设定
            elif self.mode == 2:
                self.txdat = '000000000006000600020000'  # 设定转速为0
                self.s.sendall(bytearray.fromhex(self.txdat))
                self.wrigra.append("tx:" + self.txdat + '****')

                try:
                    self.rxdat = self.s.recv(1024).hex()
                    self.wrigra.append("rx:" + self.rxdat)
                    self.lcdmut.display('-')
                except socket.timeout:
                    self.rxdat = "[Time out]"
                    self.wrimut.append("读取故障，请立即改为手动设定速度或者停机")
                    self.lcdmut.display('-1')
                    print(self.rxdat)

                self.txdat = '000000000006000600010882'  # 启动
                self.s.sendall(bytearray.fromhex(self.txdat))
                self.wrigra.append("tx:" + self.txdat + '****')

                try:
                    self.rxdat = self.s.recv(1024).hex()
                    self.wrigra.append("rx:" + self.rxdat)
                    self.i = 1
                    self.t = time.time()
                    self.flag = 1

                except socket.timeout:
                    self.rxdat = "[Time out]"
                    self.wrimut.append("读取故障，请立即改为手动设定速度或者停机")
                    self.lcdmut.display('-1')
                    print(self.rxdat)
                self.update_data_thread._signal_update.connect(self.Multi_stage_speed_set2)

        # 正常停止多段速
        elif self.btnmutrun.text() == "多段速重置":
            self.wrimut.append("==============================")
            if self.flag:
                self.wrimut.append("*电机减速停机，请确保停止后再执行其他操作")
                self.txdat = '000000000006000600010881'
                self.s.sendall(bytearray.fromhex(self.txdat))
                self.wrigra.append("tx:" + self.txdat + '****')
                try:
                    self.rxdat = self.s.recv(1024).hex()
                    self.wrigra.append("rx:" + self.rxdat)
                    self.lcdmut.display('-')
                except socket.timeout:
                    self.rxdat = "[Time out]"
                    self.wrimut.append("读取故障，请立即改为手动设定速度或者停机")
                    self.lcdmut.display('-1')
                    print(self.rxdat)

            self.btnmutset.setEnabled(True)
            self.btnmutcln.setEnabled(True)
            self.btnget.setEnabled(True)  # 恢复停止采集
            self.speed_setting.clear()
            self.time1_setting.clear()
            self.time2_setting.clear()
            self.i = 0
            self.t = 0
            self.wrimut.append("多段速设置已重置")
            self.wrigra.append("info:" + "Multi-stage reset")
            self.btnmutrun.setText("多段速启动")
            self.btnmutrun.setEnabled(False)
        elif self.btnget.text() != "停止采集":
            self.wrimut.append("若要启动多段速，请先开始采集")

    # 清空多段速文本框
    def btnmutclncli(self):
        self.btnmutrun.setEnabled(False)
        print("btnmutclncli")
        self.wrimut.clear()

    # 指令输入
    def btngracli(self):
        print("btngracli")
        self.txdat = self.intgra.text()
        self.s.sendall(bytearray.fromhex(self.txhead +self.txdat))
        self.wrigra.append("指令输入tx:\n" +  self.txdat)
        try:
            self.rxdat = self.s.recv(1024).hex()
            self.wrigra.append("指令输入rx:\n"+ self.rxdat[14:18]+":"+self.rxdat[18:])
        except socket.timeout:
            self.wrigra.append("指令输入rx:" + "[Time out]")

    # 清空文本框
    def btnclncli(self):
        print("btnclncli")
        self.wrigra.clear()

    # 线程回调函数
    def update_data_thread_slot(self):
        print("caiji")
        self.txdat='0303E80048'
        self.mudbusrx = 'FFFF'
        self.s.sendall(bytearray.fromhex(self.txhead+self.txdat))
        try:
            self.rxdat = self.s.recv(2048).hex()
            print(len(self.rxdat))
            if len(self.rxdat) > 100:
                self.mudbusrx = self.rxdat[18:]
                self.speedrx = int(self.mudbusrx[0:4], 16)*self.rotrate/10  # 读取当前转速
                self.ledgetrot.display(self.speedrx)
                self.plot_qchart.handle_update(self.speedrx)
                self.currentrx = int(self.mudbusrx[8:12], 16) / 10  # 读取当前电流
                self.ledcur.display(self.currentrx)
                self.torquerxa = int(self.mudbusrx[32:36], 16)  # 读取当前扭矩
                if self.torquerxa >= 32768:
                    self.torquerx = (self.torquerxa - 65536) / 10
                else:
                    self.torquerx = self.torquerxa / 10
                self.ledtor.display(self.torquerx)
                if self.beforespeedrx!=0 and self.speedrx==0:
                    self.runnum+=1
                    print(self.runnum)
                self.beforespeedrx = self.speedrx
                self.ledrunnun.display(self.runnum)
            else:
                self.wrigra.append("err:" + "No decode")
        except socket.timeout:
            self.rxdat = "[Time out]"
            print(self.rxdat)
        time.sleep(0.03)
        self.nowtimes = time.strftime("%Y-%m-%d-%H:%M:%S", time.localtime())
        self.xlsxnewrow = [self.nowtimes, self.speedrx, self.currentrx, self.torquerx, self.mudbusrx]
        self.spdxlsxdata.append(self.xlsxnewrow)
        print(self.nowtimes, self.speedrx, self.currentrx, self.torquerx, self.mudbusrx)

    # 按阶段
    def Multi_stage_speed_set1(self):
        if self.flag:
            if -10 < (self.dat - self.speed_setting[self.i]) < 10:
                self.time1_setting[self.i] -= 1
                self.lcdmut.display(self.time1_setting[self.i])
            if self.time1_setting[self.i] < 0:  # 如果上一阶段速度转完，执行下一阶段
                self.i += 1
                self.txdat = '01060002' + hex(round(self.speed_setting[self.i] / 2))[2:].zfill(4)  # 设定下一转速
                self.s.sendall(bytearray.fromhex(self.txdat))
                self.wrigra.append("tx:" + self.txdat + '****')
                try:
                    self.rxdat = self.s.recv(1024).hex()
                    self.wrigra.append("rx:" + self.rxdat)
                    self.wrimut.append("*已设定转速" + str(self.speed_setting[self.i]) + "rpm")
                    self.lcdmut.display('-')
                except socket.timeout:
                    self.rxdat = "[Time out]"
                    self.wrimut.append("读取故障，请立即改为手动设定速度或者停机")
                    self.lcdmut.display('-1')
                    print(self.rxdat)

            if not self.time1_setting[len(self.time1_setting) - 1]:  # 如果最后阶段结束，则减速停机
                self.txdat = '000000000006000600010881'
                self.s.sendall(bytearray.fromhex(self.txdat))
                self.wrigra.append("tx:" + self.txdat + '****')
                try:
                    self.rxdat = self.s.recv(1024).hex()
                    self.wrigra.append("rx:" + self.rxdat)
                    self.wrimut.append("结束多段速,电机减速停机")
                    self.flag = 0
                    self.btnmutrun.setEnabled(True)
                    self.lcdmut.display('-')
                    self.update_data_thread._signal_update.disconnect(self.Multi_stage_speed_set1)
                except socket.timeout:
                    self.rxdat = "[Time out]"
                    self.wrimut.append("读取故障，请立即改为手动设定速度或者停机")
                    self.lcdmut.display('-1')
                    print(self.rxdat)
        else:
            self.btnmutrun.setEnabled(True)
            self.lcdmut.display('-')
            self.wrimut.append("电机主动减速，结束多段速")
            self.update_data_thread._signal_update.disconnect(self.Multi_stage_speed_set1)

    # 按时间点
    def Multi_stage_speed_set2(self):
        if self.flag:
            self.re = round(self.time2_setting[self.i] + self.t - time.time() + 0.5)
            self.lcdmut.display(self.re)
            if self.re <= 0:
                self.txdat = '00000000000600060002' + hex(round(self.speed_setting[self.i] /(self.rotrate*2)))[2:].zfill(4)
                self.s.sendall(bytearray.fromhex(self.txdat))
                self.wrigra.append("tx:" + self.txdat + '****')
                self.wrimut.append("*已设定转速" + str(self.speed_setting[self.i]) + "rpm")
                try:
                    self.rxdat = self.s.recv(1024).hex()
                    self.wrigra.append("rx:" + self.rxdat)
                    self.i += 1
                except socket.timeout:
                    self.rxdat = "[Time out]"
                    self.wrimut.append("读取故障，请立即改为手动设定速度或者停机")
                    self.lcdmut.display('-1')
                    print(self.rxdat)
            if self.i >= len(self.time2_setting):
                if self.speed_setting[self.i - 1] == 0:
                    self.wrimut.append("结束多段速,电机减速停机")
                    self.flag = 0
                else:
                    self.wrimut.append("警告，结束速度不为零，请稍后手动关闭")
                    self.wrigra.append("warn:" + "The end speed is not zero")
                self.btnmutrun.setEnabled(True)
                self.lcdmut.display('-')
                self.update_data_thread._signal_update.disconnect(self.Multi_stage_speed_set2)
        else:
            self.btnmutrun.setEnabled(True)
            self.lcdmut.display('-')
            self.wrimut.append("电机主动减速，结束多段速")
            self.update_data_thread._signal_update.disconnect(self.Multi_stage_speed_set2)


# 新线程:计时
class DataThread(QThread):
    _signal_update = pyqtSignal(str)

    def __init__(self):
        super().__init__()

    def run(self):
        while True:
            self._signal_update.emit('1')  # 发送信号给槽函数
            time.sleep(1)


# 绘制速度曲线图
class QChartViewPlot(QChart):
    # 相位振动波形
    def __init__(self, parent=None):
        super(QChartViewPlot, self).__init__(parent)
        self.window = parent
        self.xRange = 100
        self.counter = 0
        self.seriesList = []
        self.legend().show()

        self.axisX = QValueAxis()
        self.axisX.setRange(0, self.xRange)
        self.addAxis(self.axisX, Qt.AlignBottom)
        # self.setAxisX(self.axisX, self.series)
        self.y_min = 0
        self.y_max = 100
        self.axisY = QValueAxis()
        self.axisY.setRange(self.y_min, self.y_max)
        self.addAxis(self.axisY, Qt.AlignLeft)
        # self.setAxisY(self.axisY, series)

        self.series = QLineSeries()  # 设置线条,折线:QLineSeries;曲线:QSplineSeries
        self.series.setName("电机转速 (RPM)")
        self.series.setUseOpenGL(True)
        self.addSeries(self.series)  # 添加图例
        self.series.attachAxis(self.axisX)
        self.series.attachAxis(self.axisY)

    def handle_update(self, ydata):
        # 更新y值
        if self.counter < self.xRange:
            self.series.append(self.counter, ydata)
            self.counter += 1
            points = self.series.pointsVector()

        else:
            points = self.series.pointsVector()
            for i in range(self.xRange - 1):
                points[i].setY(points[i + 1].y())
            points[-1].setY(ydata)

        self.y_min = min(points, key=lambda point: point.y()).y()
        self.y_max = max(points, key=lambda point: point.y()).y()
        self.series.replace(points)
        self.axisY.setRange(self.y_min - 20, self.y_max + 20)
        self.axisX.setRange(0, self.xRange)


if __name__ == '__main__':
    app = QApplication(sys.argv)
    w = MyWindow()
    w.ui.show()  # 展示窗口
    if w.btnget.text() == '停止采集':
        w.btngetcli()

    app.exec()
