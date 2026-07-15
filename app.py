from flask import Flask, render_template, request, redirect, url_for, flash, send_file, jsonify
from flask_sqlalchemy import SQLAlchemy
from flask_login import LoginManager, UserMixin, login_user, logout_user, login_required, current_user
from werkzeug.security import generate_password_hash, check_password_hash
from datetime import datetime, timedelta, timezone

def beijing_now():
    """返回北京时间（UTC+8）"""
    return datetime.now(timezone.utc).replace(tzinfo=None) + timedelta(hours=8)

_utcnow = lambda: datetime.now(timezone.utc).replace(tzinfo=None)
import pandas as pd
import io
import gc
import openpyxl
from functools import wraps
from flask import redirect, url_for
# 创建Flask应用
app = Flask(__name__)

# 配置
app.config['SECRET_KEY'] = 'your-secret-key-change-this-in-production'  # 生产环境要改成复杂字符串
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///warehouse.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

# 初始化数据库
db = SQLAlchemy(app)

# 初始化登录管理
login_manager = LoginManager()
login_manager.init_app(app)
login_manager.login_view = 'login'  # 未登录时跳转到登录页面


# ==================== 数据库模型定义 ====================

class User(UserMixin, db.Model):
    """用户表"""
    __tablename__ = 'users'
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    password_hash = db.Column(db.String(200), nullable=False)
    role = db.Column(db.String(20), default='engineering')  # admin(网优), engineering(工程), maintenance(维护)
    realname = db.Column(db.String(50), default='')          # 真实姓名
    created_at = db.Column(db.DateTime, default=_utcnow)
    
    def set_password(self, password):
        self.password_hash = generate_password_hash(password)
    
    def check_password(self, password):
        return check_password_hash(self.password_hash, password)


class RRU(db.Model):
    """射频单元（RRU）基础信息表——第二个模块"""
    __tablename__ = 'rru'
    id = db.Column(db.Integer, primary_key=True)
    manufacturer = db.Column(db.String(50), nullable=False)   # 厂家
    rru_category = db.Column(db.String(50))                   # RRU归类
    model = db.Column(db.String(50), nullable=False)          # RRU型号
    frequency_band = db.Column(db.String(50))                 # 频段
    antenna_channels = db.Column(db.String(20))               # 天线通道数，如"2T2R"
    ibw = db.Column(db.Integer)                               # IBW (MHz)
    format = db.Column(db.String(50))                         # 制式
    # 注意：good_quantity字段不存储在RRU表中，通过关联查询计算
    created_at = db.Column(db.DateTime, default=_utcnow)
    updated_at = db.Column(db.DateTime, default=_utcnow, onupdate=_utcnow)


class OtherHardware(db.Model):
    """其他硬件基础信息表"""
    __tablename__ = 'other_hardware'
    id = db.Column(db.Integer, primary_key=True)
    manufacturer = db.Column(db.String(50), nullable=False)   # 厂家
    device_type = db.Column(db.String(50), nullable=False)    # 设备类型
    device_model = db.Column(db.String(100), nullable=False) # 设备型号
    remark = db.Column(db.String(200))                        # 备注
    created_at = db.Column(db.DateTime, default=_utcnow)
    updated_at = db.Column(db.DateTime, default=_utcnow, onupdate=_utcnow)


class WarehouseInboundDevice(db.Model):
    """入库设备管理表"""
    __tablename__ = 'warehouse_inbound'
    id = db.Column(db.Integer, primary_key=True)
    board_type = db.Column(db.String(50), nullable=False)      # 设备类型
    manufacturer = db.Column(db.String(50), nullable=False)    # 厂家
    device_model = db.Column(db.String(50), nullable=False)    # 设备型号
    device_serial = db.Column(db.String(100), nullable=False, unique=True)  # 设备串号（唯一）
    device_type = db.Column(db.String(50))                     # 类型
    asset_code = db.Column(db.String(100))                     # 资产编码
    remarks = db.Column(db.Text)                               # 备注
    is_good = db.Column(db.String(10), nullable=False)         # 是否好件（是/否）
    inbound_site = db.Column(db.String(100))                   # 入库退网站点
    inbound_person = db.Column(db.String(50))                  # 入库人
    inbound_time = db.Column(db.DateTime, default=_utcnow)  # 入库时间
    is_outbound = db.Column(db.Boolean, default=False)         # 是否已出库
    created_at = db.Column(db.DateTime, default=_utcnow)
    updated_at = db.Column(db.DateTime, default=_utcnow, onupdate=_utcnow)


class WarehouseOutboundDevice(db.Model):
    """出库设备管理表"""
    __tablename__ = 'warehouse_outbound'
    id = db.Column(db.Integer, primary_key=True)
    inbound_device_id = db.Column(db.Integer, db.ForeignKey('warehouse_inbound.id'))  # 关联入库设备ID
    board_type = db.Column(db.String(50), nullable=False)      # 设备类型
    manufacturer = db.Column(db.String(50), nullable=False)    # 厂家
    device_model = db.Column(db.String(50), nullable=False)    # 设备型号
    device_serial = db.Column(db.String(100), nullable=False)  # 设备串号
    device_type = db.Column(db.String(50))                     # 类型
    asset_code = db.Column(db.String(100))                     # 资产编码
    remarks = db.Column(db.Text)                               # 备注
    is_good = db.Column(db.String(10), nullable=False)         # 是否好件（是/否）
    inbound_site = db.Column(db.String(100))                   # 入库退网站点
    inbound_person = db.Column(db.String(50))                  # 入库人
    inbound_time = db.Column(db.DateTime)                      # 入库时间
    
    # 出库信息
    receiver = db.Column(db.String(50), nullable=False)        # 领料人
    receiver_phone = db.Column(db.String(20))                  # 领料人电话
    project_manager = db.Column(db.String(50))                 # 工程项目经理
    outbound_time = db.Column(db.DateTime, default=_utcnow)  # 出库时间
    transfer_status = db.Column(db.String(100))                # 调拨情况
    project_number = db.Column(db.String(50))                  # 项目编号
    reuse_site = db.Column(db.String(100))                     # 利旧复开站点
    
    created_at = db.Column(db.DateTime, default=_utcnow)
    updated_at = db.Column(db.DateTime, default=_utcnow, onupdate=_utcnow)


# 板卡基础信息模型
class Board(db.Model):
    """板卡基础信息表——第二个模块"""
    __tablename__ = 'board'
    id = db.Column(db.Integer, primary_key=True)
    manufacturer = db.Column(db.String(100), nullable=False, comment='厂家')
    board_type = db.Column(db.String(100), nullable=False, comment='板卡类型')
    board_model = db.Column(db.String(100), nullable=False, unique=True, comment='板卡型号')
    board_capability = db.Column(db.String(200), comment='制式')
    created_at = db.Column(db.DateTime, default=_utcnow)
    updated_at = db.Column(db.DateTime, default=_utcnow, onupdate=_utcnow)


class DecommissionedDevice(db.Model):
    """退网设备管理表——第五个模块"""
    __tablename__ = 'decommissioned_device'
    id = db.Column(db.Integer, primary_key=True)
    decommission_type = db.Column(db.String(50))               # 退网类型
    device_type = db.Column(db.String(50))                     # 设备类型
    district = db.Column(db.String(50))                        # 区县
    category = db.Column(db.String(50))                        # 类型
    decommission_time = db.Column(db.DateTime)                 # 退网时间
    ne_name = db.Column(db.String(100))                        # 网管中网元名称（小区/基站）
    province_name = db.Column(db.String(100))                  # 省内名称（小区/基站）
    manufacturer = db.Column(db.String(50))                    # 厂家
    decommission_evaluation = db.Column(db.String(200))        # 退网评估
    platform_number = db.Column(db.String(100))                # 中台编号
    asset_work_order = db.Column(db.String(100))               # 资管退网工单
    device_model = db.Column(db.String(100))                   # 设备型号
    device_serial = db.Column(db.String(100))                  # 设备串号
    current_status = db.Column(db.String(100), default='退网待拆-未派单')  # 当前设备状态
    created_at = db.Column(db.DateTime, default=_utcnow)
    updated_at = db.Column(db.DateTime, default=_utcnow, onupdate=_utcnow)


class WorkOrder(db.Model):
    """工单表——派单/代办/审核流程"""
    __tablename__ = 'work_order'
    id = db.Column(db.Integer, primary_key=True)
    title = db.Column(db.String(200), nullable=False)          # 工单标题（含拆除单位和派单时间）
    demolition_unit = db.Column(db.String(100))                # 拆除单位
    dispatch_time = db.Column(db.DateTime, default=_utcnow)  # 派单时间
    status = db.Column(db.String(30), default='pending_maintenance')  # pending_maintenance(待维护处理) / pending_review(待仓库管理员审核) / approved(已归档)
    created_by = db.Column(db.Integer, db.ForeignKey('users.id'))   # 派单人
    assigned_to_role = db.Column(db.String(30))                # 指派角色：maintenance / warehouse_admin
    created_at = db.Column(db.DateTime, default=_utcnow)
    updated_at = db.Column(db.DateTime, default=_utcnow, onupdate=_utcnow)
    
    # 关联
    items = db.relationship('WorkOrderItem', backref='work_order', lazy='dynamic', cascade='all, delete-orphan')
    creator = db.relationship('User', backref='created_work_orders')


class WorkOrderItem(db.Model):
    """工单项——每个设备一条记录"""
    __tablename__ = 'work_order_item'
    id = db.Column(db.Integer, primary_key=True)
    work_order_id = db.Column(db.Integer, db.ForeignKey('work_order.id'), nullable=False)
    decommissioned_device_id = db.Column(db.Integer, db.ForeignKey('decommissioned_device.id'), nullable=False)
    # 维护人员填写
    is_demolished = db.Column(db.String(10))                   # 是否拆除（是/否）
    is_inbound = db.Column(db.String(10))                      # 是否入库（是/否）
    is_good = db.Column(db.String(10))                         # 是否好件（是/否）
    inbound_person = db.Column(db.String(50))                  # 入库人
    inbound_time = db.Column(db.DateTime)                      # 入库时间
    remark = db.Column(db.Text)                                # 备注/原因
    created_at = db.Column(db.DateTime, default=_utcnow)
    updated_at = db.Column(db.DateTime, default=_utcnow, onupdate=_utcnow)
    
    # 关联
    decommissioned_device = db.relationship('DecommissionedDevice', backref='work_order_items')


class OnlineDevice(db.Model):
    """在网设备管理表"""
    __tablename__ = 'online_device'
    id = db.Column(db.Integer, primary_key=True)
    manufacturer = db.Column(db.String(50), nullable=False)       # 厂家
    network_mode = db.Column(db.String(50))                       # 制式
    device_type = db.Column(db.String(50), nullable=False)        # 设备类型
    ne_name = db.Column(db.String(100))                           # 网元名称
    site_name = db.Column(db.String(100))                         # 中文站名
    cell_name = db.Column(db.String(100))                         # 归属小区名称
    device_name = db.Column(db.String(100))                       # 设备名称
    device_model = db.Column(db.String(100), nullable=False)      # 设备型号
    device_serial = db.Column(db.String(100), nullable=False)     # 设备串号
    data_update_date = db.Column(db.DateTime, default=_utcnow)  # 数据更新日期
    created_at = db.Column(db.DateTime, default=_utcnow)
    updated_at = db.Column(db.DateTime, default=_utcnow, onupdate=_utcnow)


@login_manager.user_loader
def load_user(user_id):
    return db.session.get(User, int(user_id))


# ==================== 权限检查装饰器 ====================

def role_required(allowed_roles):
    """权限检查装饰器——支持按模块控制写权限"""
    def decorator(f):
        @wraps(f)
        def decorated_function(*args, **kwargs):
            if not current_user.is_authenticated:
                flash('请先登录', 'warning')
                return redirect(url_for('login'))
            if current_user.role not in allowed_roles:
                flash('您没有权限执行此操作', 'danger')
                return redirect(url_for('index'))
            return f(*args, **kwargs)
        return decorated_function
    return decorator


def module_write_required(module):
    """模块写权限检查装饰器
    module: 'board', 'rru', 'other_hardware', 'warehouse', 'online_device', 'decommissioning'
    
    权限规则：
    - 网优(admin): 所有模块全部权限
    - 工程(engineering): 所有模块仅有查看和导出权限，无写权限
    - 维护(maintenance): 仓库管理和退网设备管理有全部权限，其他模块仅有查看和导出权限
    - 仓库管理员(warehouse_admin): 同维护，仓库管理和退网设备管理有全部权限，其他模块仅有查看和导出权限
    """
    def decorator(f):
        @wraps(f)
        def decorated_function(*args, **kwargs):
            if not current_user.is_authenticated:
                flash('请先登录', 'warning')
                return redirect(url_for('login'))
            role = current_user.role
            if role == 'admin':
                return f(*args, **kwargs)
            if role == 'engineering':
                flash('您的账号仅有查看和导出权限，无法执行此操作', 'danger')
                return redirect(url_for('index'))
            if role in ('maintenance', 'warehouse_admin'):
                if module in ('warehouse', 'decommissioning'):
                    return f(*args, **kwargs)
                else:
                    flash('您的账号仅对仓库管理和退网设备管理有操作权限', 'danger')
                    return redirect(url_for('index'))
            flash('您没有权限执行此操作', 'danger')
            return redirect(url_for('index'))
        return decorated_function
    return decorator


# ==================== 辅助函数 ====================

def get_good_quantity_by_model(device_model):
    """根据设备型号，从入库设备表中获取该型号的好件总数量"""
    total = db.session.query(db.func.count(WarehouseInboundDevice.id)).filter(
        WarehouseInboundDevice.device_model == device_model,
        WarehouseInboundDevice.is_good == '是'
    ).scalar()
    return total if total else 0


def validate_device_model(device_model):
    """校验设备型号是否存在于板卡基础信息/RRU基础信息/其他硬件基础信息中
    返回 (is_valid, error_message)
    """
    if not device_model or not str(device_model).strip():
        return False, '设备型号不能为空'
    
    model = str(device_model).strip()
    
    # 检查板卡基础信息中的板卡型号
    board_exists = Board.query.filter_by(board_model=model).first() is not None
    # 检查射频单元基础信息中的RRU型号
    rru_exists = RRU.query.filter_by(model=model).first() is not None
    # 检查其他硬件基础信息中的设备型号
    hardware_exists = OtherHardware.query.filter_by(device_model=model).first() is not None
    
    if board_exists or rru_exists or hardware_exists:
        return True, ''
    
    return False, f'设备型号"{model}"不在基础信息库中，请找管理员添加此型号！'


def validate_device_models_batch(device_models):
    """批量校验设备型号，返回所有无效的型号列表"""
    invalid_models = []
    for model in device_models:
        if not model or not str(model).strip():
            continue
        m = str(model).strip()
        board_exists = Board.query.filter_by(board_model=m).first() is not None
        rru_exists = RRU.query.filter_by(model=m).first() is not None
        hardware_exists = OtherHardware.query.filter_by(device_model=m).first() is not None
        if not (board_exists or rru_exists or hardware_exists):
            invalid_models.append(m)
    return invalid_models


def sync_decommission_status():
    """同步退网设备状态：根据在网设备和入库设备匹配更新当前设备状态"""
    decommissioned_devices = DecommissionedDevice.query.all()
    
    # 获取所有在网设备串号集合
    online_serials = set()
    online_devices = OnlineDevice.query.all()
    for od in online_devices:
        if od.device_serial:
            online_serials.add(od.device_serial.strip())
    
    # 获取所有入库设备串号集合
    inbound_serials = set()
    inbound_devices = WarehouseInboundDevice.query.all()
    for ind in inbound_devices:
        if ind.device_serial:
            inbound_serials.add(ind.device_serial.strip())
    
    for dd in decommissioned_devices:
        serial = dd.device_serial.strip() if dd.device_serial else ''
        in_online = serial in online_serials
        in_inbound = serial in inbound_serials
        
        if in_online and in_inbound:
            dd.current_status = '在网运行/已入库待核实'
        elif in_online:
            dd.current_status = '在网运行'
        elif in_inbound:
            dd.current_status = '已入库'
        else:
            # 如果状态已经是派单相关状态，不覆盖
            if dd.current_status and dd.current_status != '退网待拆-未派单' and not dd.current_status.startswith('在网') and dd.current_status != '已入库':
                pass  # 保持派单相关状态
            else:
                dd.current_status = '退网待拆-未派单'
    
    db.session.commit()


# ==================== 路由与视图 ====================

@app.route('/')
def index():
    """主页——强制跳转到登录页面"""
    return redirect(url_for('login'))

@app.route('/login', methods=['GET', 'POST'])
def login():
    """用户登录"""
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')
        user = User.query.filter_by(username=username).first()
        
        if user and user.check_password(password):
            login_user(user)
            flash(f'欢迎回来，{username}！', 'success')
            # 修改前: return redirect(url_for('index'))
            # 修改后: 直接跳转到RRU列表页面
            return redirect(url_for('rru_list'))
        else:
            flash('用户名或密码错误', 'danger')
    
    return render_template('login.html')


@app.route('/logout')
@login_required
def logout():
    logout_user()
    flash('已成功登出', 'info')
    return redirect(url_for('login'))


@app.route('/register', methods=['GET', 'POST'])
def register():
    """用户注册——四选一权限：网优/工程/维护/仓库管理员"""
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')
        role = request.form.get('role', 'engineering')
        realname = request.form.get('realname', '')
        
        if not username or not password:
            flash('用户名和密码不能为空', 'danger')
            return redirect(url_for('register'))
        
        if len(password) < 6:
            flash('密码长度不能少于6位', 'danger')
            return redirect(url_for('register'))
        
        if role not in ('admin', 'engineering', 'maintenance', 'warehouse_admin'):
            flash('无效的角色选择', 'danger')
            return redirect(url_for('register'))
        
        existing_user = User.query.filter_by(username=username).first()
        if existing_user:
            flash('用户名已存在，请更换', 'danger')
            return redirect(url_for('register'))
        
        new_user = User(username=username, role=role, realname=realname)
        new_user.set_password(password)
        db.session.add(new_user)
        db.session.commit()
        
        role_names = {'admin': '网优', 'engineering': '工程', 'maintenance': '维护', 'warehouse_admin': '仓库管理员'}
        flash(f'注册成功！角色：{role_names.get(role, role)}，请登录', 'success')
        return redirect(url_for('login'))
    
    return render_template('register.html')


# ==================== 第二个模块：射频单元基础信息（RRU管理）====================

@app.route('/rru')
@login_required
def rru_list():
    """RRU列表页面——支持搜索"""
    # 获取搜索参数
    manufacturer = request.args.get('manufacturer', '')
    model = request.args.get('model', '')
    frequency_band = request.args.get('frequency_band', '')
    antenna_channels = request.args.get('antenna_channels', '')
    
    # 构建查询
    query = RRU.query
    if manufacturer:
        query = query.filter(RRU.manufacturer.like(f'%{manufacturer}%'))
    if model:
        query = query.filter(RRU.model.like(f'%{model}%'))
    if frequency_band:
        query = query.filter(RRU.frequency_band.like(f'%{frequency_band}%'))
    if antenna_channels:
        query = query.filter(RRU.antenna_channels == antenna_channels)
    
    rru_list = query.all()
    
    # 为每个RRU计算仓库好件总数量
    for rru in rru_list:
        rru.good_quantity = get_good_quantity_by_model(rru.model)
    
    return render_template('rru_list.html', rru_list=rru_list, 
                           manufacturer=manufacturer, model=model,
                           frequency_band=frequency_band, antenna_channels=antenna_channels)


@app.route('/rru/add', methods=['GET', 'POST'])
@login_required
@module_write_required('rru')
def rru_add():
    """新增RRU"""
    if request.method == 'POST':
        manufacturer = request.form.get('manufacturer')
        rru_category = request.form.get('rru_category')
        model = request.form.get('model')
        frequency_band = request.form.get('frequency_band')
        antenna_channels = request.form.get('antenna_channels')
        ibw = request.form.get('ibw')
        
        # 检查是否已存在相同型号
        existing = RRU.query.filter_by(model=model).first()
        if existing:
            flash(f'RRU型号"{model}"已存在', 'danger')
            return redirect(url_for('rru_add'))
        
        new_rru = RRU(
            manufacturer=manufacturer,
            rru_category=rru_category,
            model=model,
            frequency_band=frequency_band,
            antenna_channels=antenna_channels,
            format=request.form.get('format'),
            ibw=int(ibw) if ibw else None
        )
        db.session.add(new_rru)
        db.session.commit()
        flash('添加成功', 'success')
        return redirect(url_for('rru_list'))
    
    return render_template('rru_form.html', title='新增RRU', rru=None)


@app.route('/rru/edit/<int:id>', methods=['GET', 'POST'])
@login_required
@module_write_required('rru')
def rru_edit(id):
    """编辑RRU"""
    rru = RRU.query.get_or_404(id)
    
    if request.method == 'POST':
        rru.manufacturer = request.form.get('manufacturer')
        rru.rru_category = request.form.get('rru_category')
        rru.model = request.form.get('model')
        rru.frequency_band = request.form.get('frequency_band')
        rru.antenna_channels = request.form.get('antenna_channels')
        rru.format = request.form.get('format')
        rru.ibw = int(request.form.get('ibw')) if request.form.get('ibw') else None
        rru.updated_at = beijing_now()
        
        db.session.commit()
        flash('编辑成功', 'success')
        return redirect(url_for('rru_list'))
    
    return render_template('rru_form.html', title='编辑RRU', rru=rru)


@app.route('/rru/delete/<int:id>')
@login_required
@module_write_required('rru')
def rru_delete(id):
    """删除RRU（仅管理员）"""
    rru = RRU.query.get_or_404(id)
    db.session.delete(rru)
    db.session.commit()
    flash('删除成功', 'success')
    return redirect(url_for('rru_list'))


@app.route('/rru/export')
@login_required
def rru_export():
    """导出RRU列表为Excel"""
    rru_list = RRU.query.all()
    data = []
    for rru in rru_list:
        data.append({
            '厂家': rru.manufacturer,
            'RRU归类': rru.rru_category or '',
            'RRU型号': rru.model,
            '制式': rru.format or '',
            '频段': rru.frequency_band,
            '天线通道数': rru.antenna_channels,
            'IBW (MHz)': rru.ibw,
            '仓库好件数量': get_good_quantity_by_model(rru.model)
        })
    
    df = pd.DataFrame(data)
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='RRU列表')
    
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name=f'RRU列表_{datetime.now().strftime("%Y%m%d")}.xlsx',
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


@app.route('/rru/import', methods=['POST'])
@login_required
@module_write_required('rru')
def rru_import():
    """导入Excel文件更新RRU列表（批量提交优化版）"""
    BATCH_SIZE = 200
    
    if 'file' not in request.files:
        flash('请选择文件', 'danger')
        return redirect(url_for('rru_list'))
    
    file = request.files['file']
    if file.filename == '':
        flash('请选择文件', 'danger')
        return redirect(url_for('rru_list'))
    
    if not file.filename.endswith(('.xlsx', '.xls')):
        flash('请上传Excel文件（.xlsx或.xls格式）', 'danger')
        return redirect(url_for('rru_list'))
    
    try:
        df = pd.read_excel(file, dtype=str)
        success_count = 0
        error_count = 0
        batch_rows = 0
        
        for row in df.itertuples(index=False):
            try:
                model = str(getattr(row, 'RRU型号', '')).strip()
                if not model:
                    error_count += 1
                    continue
                
                existing = RRU.query.filter_by(model=model).first()
                if existing:
                    existing.manufacturer = str(getattr(row, '厂家', '')).strip()
                    existing.rru_category = str(getattr(row, 'RRU归类', '')).strip() if pd.notna(getattr(row, 'RRU归类', '')) else ''
                    existing.format = str(getattr(row, '制式', '')).strip() if pd.notna(getattr(row, '制式', '')) else ''
                    existing.frequency_band = str(getattr(row, '频段', '')).strip() if pd.notna(getattr(row, '频段', '')) else ''
                    existing.antenna_channels = str(getattr(row, '天线通道数', '')).strip() if pd.notna(getattr(row, '天线通道数', '')) else ''
                    ibw_val = getattr(row, 'IBW (MHz)', '')
                    existing.ibw = int(float(ibw_val)) if ibw_val and str(ibw_val).strip() else None
                else:
                    ibw_val = getattr(row, 'IBW (MHz)', '')
                    new_rru = RRU(
                        manufacturer=str(getattr(row, '厂家', '')).strip(),
                        rru_category=str(getattr(row, 'RRU归类', '')).strip() if pd.notna(getattr(row, 'RRU归类', '')) else '',
                        model=model,
                        frequency_band=str(getattr(row, '频段', '')).strip() if pd.notna(getattr(row, '频段', '')) else '',
                        format=str(getattr(row, '制式', '')).strip() if pd.notna(getattr(row, '制式', '')) else '',
                        antenna_channels=str(getattr(row, '天线通道数', '')).strip() if pd.notna(getattr(row, '天线通道数', '')) else '',
                        ibw=int(float(ibw_val)) if ibw_val and str(ibw_val).strip() else None
                    )
                    db.session.add(new_rru)
                success_count += 1
                
                batch_rows += 1
                if batch_rows >= BATCH_SIZE:
                    db.session.commit()
                    db.session.expunge_all()
                    batch_rows = 0
                    gc.collect()
            except Exception:
                error_count += 1
        
        if batch_rows > 0:
            db.session.commit()
        flash(f'导入完成：成功{success_count}条，失败{error_count}条', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'导入失败：{str(e)}', 'danger')
    
    return redirect(url_for('rru_list'))


@app.route('/rru/delete_all', methods=['POST'])
@login_required
@module_write_required('rru')
def rru_delete_all():
    """一键删除全部射频单元数据"""
    try:
        count = RRU.query.count()
        RRU.query.delete()
        db.session.commit()
        flash(f'已成功删除全部 {count} 条射频单元数据', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'删除失败：{str(e)}', 'danger')
    return redirect(url_for('rru_list'))


# ==================== 其他硬件信息模块 ====================

@app.route('/other_hardware')
@login_required
def other_hardware_list():
    """其他硬件列表页面——支持搜索"""
    # 获取搜索参数
    manufacturer = request.args.get('manufacturer', '')
    device_type = request.args.get('device_type', '')
    device_model = request.args.get('device_model', '')
    
    # 构建查询
    query = OtherHardware.query
    if manufacturer:
        query = query.filter(OtherHardware.manufacturer.like(f'%{manufacturer}%'))
    if device_type:
        query = query.filter(OtherHardware.device_type.like(f'%{device_type}%'))
    if device_model:
        query = query.filter(OtherHardware.device_model.like(f'%{device_model}%'))
    
    hardware_list = query.all()
    
    # 为每个硬件计算仓库好件总数量
    for hardware in hardware_list:
        hardware.good_quantity = get_good_quantity_by_model(hardware.device_model)
    
    return render_template('other_hardware_list.html', hardware_list=hardware_list, 
                           manufacturer=manufacturer, device_type=device_type,
                           device_model=device_model)


@app.route('/other_hardware/add', methods=['GET', 'POST'])
@login_required
@module_write_required('other_hardware')
def other_hardware_add():
    """新增其他硬件"""
    if request.method == 'POST':
        manufacturer = request.form.get('manufacturer')
        device_type = request.form.get('device_type')
        device_model = request.form.get('device_model')
        remark = request.form.get('remark')
        
        # 检查是否已存在相同型号
        existing = OtherHardware.query.filter_by(device_model=device_model).first()
        if existing:
            flash(f'设备型号"{device_model}"已存在', 'danger')
            return redirect(url_for('other_hardware_add'))
        
        new_hardware = OtherHardware(
            manufacturer=manufacturer,
            device_type=device_type,
            device_model=device_model,
            remark=remark
        )
        db.session.add(new_hardware)
        db.session.commit()
        flash('新增硬件成功', 'success')
        return redirect(url_for('other_hardware_list'))
    
    return render_template('other_hardware_form.html')


@app.route('/other_hardware/edit/<int:id>', methods=['GET', 'POST'])
@login_required
@module_write_required('other_hardware')
def other_hardware_edit(id):
    """编辑其他硬件"""
    hardware = OtherHardware.query.get_or_404(id)
    
    if request.method == 'POST':
        hardware.manufacturer = request.form.get('manufacturer')
        hardware.device_type = request.form.get('device_type')
        hardware.device_model = request.form.get('device_model')
        hardware.remark = request.form.get('remark')
        
        db.session.commit()
        flash('更新硬件信息成功', 'success')
        return redirect(url_for('other_hardware_list'))
    
    return render_template('other_hardware_form.html', hardware=hardware)


@app.route('/other_hardware/delete/<int:id>')
@login_required
@module_write_required('other_hardware')
def other_hardware_delete(id):
    """删除其他硬件"""
    hardware = OtherHardware.query.get_or_404(id)
    
    try:
        db.session.delete(hardware)
        db.session.commit()
        flash('删除成功', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'删除失败：{str(e)}', 'danger')
    
    return redirect(url_for('other_hardware_list'))


@app.route('/other_hardware/export')
@login_required
def other_hardware_export():
    """导出其他硬件基础信息列表为Excel"""
    hardware_list = OtherHardware.query.all()
    data = []
    for hardware in hardware_list:
        data.append({
            '厂家': hardware.manufacturer,
            '设备类型': hardware.device_type,
            '设备型号': hardware.device_model,
            '制式': hardware.remark,
            '仓库好件数量': get_good_quantity_by_model(hardware.device_model),
            '创建时间': hardware.created_at.strftime('%Y-%m-%d %H:%M:%S'),
            '更新时间': hardware.updated_at.strftime('%Y-%m-%d %H:%M:%S')
        })
    
    df = pd.DataFrame(data)
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='其他硬件基础信息')
    
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name='其他硬件基础信息.xlsx',
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


@app.route('/other_hardware/import', methods=['POST'])
@login_required
@module_write_required('other_hardware')
def other_hardware_import():
    """导入Excel文件更新其他硬件列表（批量提交优化版）"""
    BATCH_SIZE = 200
    
    if 'file' not in request.files:
        flash('请选择文件', 'danger')
        return redirect(url_for('other_hardware_list'))
    
    file = request.files['file']
    if file.filename == '':
        flash('请选择文件', 'danger')
        return redirect(url_for('other_hardware_list'))
    
    if not file.filename.endswith(('.xlsx', '.xls')):
        flash('请上传Excel文件（.xlsx或.xls格式）', 'danger')
        return redirect(url_for('other_hardware_list'))
    
    try:
        df = pd.read_excel(file, dtype=str)
        success_count = 0
        error_count = 0
        batch_rows = 0
        
        for row in df.itertuples(index=False):
            try:
                device_model = str(getattr(row, '设备型号', '')).strip()
                if not device_model:
                    error_count += 1
                    continue
                
                existing = OtherHardware.query.filter_by(device_model=device_model).first()
                
                if existing:
                    existing.manufacturer = str(getattr(row, '厂家', '')).strip()
                    existing.device_type = str(getattr(row, '设备类型', '')).strip()
                    existing.remark = str(getattr(row, '制式', '')).strip() if pd.notna(getattr(row, '制式', '')) else ''
                else:
                    new_hardware = OtherHardware(
                        manufacturer=str(getattr(row, '厂家', '')).strip(),
                        device_type=str(getattr(row, '设备类型', '')).strip(),
                        device_model=device_model,
                        remark=str(getattr(row, '制式', '')).strip() if pd.notna(getattr(row, '制式', '')) else ''
                    )
                    db.session.add(new_hardware)
                success_count += 1
                
                batch_rows += 1
                if batch_rows >= BATCH_SIZE:
                    db.session.commit()
                    db.session.expunge_all()
                    batch_rows = 0
                    gc.collect()
            except Exception:
                error_count += 1
        
        if batch_rows > 0:
            db.session.commit()
        flash(f'导入完成：成功{success_count}条，失败{error_count}条', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'导入失败：{str(e)}', 'danger')
    
    return redirect(url_for('other_hardware_list'))


@app.route('/other_hardware/delete_all', methods=['POST'])
@login_required
@module_write_required('other_hardware')
def other_hardware_delete_all():
    """一键删除全部其他硬件数据"""
    try:
        count = OtherHardware.query.count()
        OtherHardware.query.delete()
        db.session.commit()
        flash(f'已成功删除全部 {count} 条其他硬件数据', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'删除失败：{str(e)}', 'danger')
    return redirect(url_for('other_hardware_list'))


# ==================== 第三个模块：板卡基础信息（板卡管理）====================

@app.route('/board')
@login_required
def board_list():
    """板卡列表页面——支持搜索"""
    # 获取搜索参数
    manufacturer = request.args.get('manufacturer', '')
    board_type = request.args.get('board_type', '')
    board_model = request.args.get('board_model', '')
    
    # 构建查询
    query = Board.query
    if manufacturer:
        query = query.filter(Board.manufacturer.like(f'%{manufacturer}%'))
    if board_type:
        query = query.filter(Board.board_type.like(f'%{board_type}%'))
    if board_model:
        query = query.filter(Board.board_model.like(f'%{board_model}%'))
    
    board_list = query.all()
    
    # 为每个板卡计算仓库好件总数量
    for board in board_list:
        board.good_quantity = get_good_quantity_by_model(board.board_model)
    
    return render_template('board_list.html', board_list=board_list, 
                           manufacturer=manufacturer, board_type=board_type, 
                           board_model=board_model)


@app.route('/board/add', methods=['GET', 'POST'])
@login_required
@module_write_required('board')
def board_add():
    """新增板卡"""
    if request.method == 'POST':
        manufacturer = request.form.get('manufacturer')
        board_type = request.form.get('board_type')
        board_model = request.form.get('board_model')
        board_capability = request.form.get('board_capability')
        
        # 检查是否已存在相同型号
        existing = Board.query.filter_by(board_model=board_model).first()
        if existing:
            flash(f'板卡型号"{board_model}"已存在', 'danger')
            return redirect(url_for('board_add'))
        
        new_board = Board(
            manufacturer=manufacturer,
            board_type=board_type,
            board_model=board_model,
            board_capability=board_capability
        )
        db.session.add(new_board)
        db.session.commit()
        flash('添加成功', 'success')
        return redirect(url_for('board_list'))
    
    return render_template('board_form.html', title='新增板卡', board=None)


@app.route('/board/edit/<int:id>', methods=['GET', 'POST'])
@login_required
@module_write_required('board')
def board_edit(id):
    """编辑板卡"""
    board = Board.query.get_or_404(id)
    
    if request.method == 'POST':
        manufacturer = request.form.get('manufacturer')
        board_type = request.form.get('board_type')
        board_model = request.form.get('board_model')
        board_capability = request.form.get('board_capability')
        
        # 检查是否已存在相同型号（排除当前板卡）
        existing = Board.query.filter(Board.board_model == board_model, Board.id != id).first()
        if existing:
            flash(f'板卡型号"{board_model}"已存在', 'danger')
            return redirect(url_for('board_edit', id=id))
        
        board.manufacturer = manufacturer
        board.board_type = board_type
        board.board_model = board_model
        board.board_capability = board_capability
        board.updated_at = beijing_now()
        
        db.session.commit()
        flash('编辑成功', 'success')
        return redirect(url_for('board_list'))
    
    return render_template('board_form.html', title='编辑板卡', board=board)


@app.route('/board/delete/<int:id>')
@login_required
@module_write_required('board')
def board_delete(id):
    """删除板卡"""
    board = Board.query.get_or_404(id)
    db.session.delete(board)
    db.session.commit()
    flash('删除成功', 'success')
    return redirect(url_for('board_list'))


@app.route('/board/export')
@login_required
def board_export():
    """导出板卡数据到Excel"""
    boards = Board.query.all()
    
    # 创建DataFrame
    data = []
    for board in boards:
        data.append({
            '厂家': board.manufacturer,
            '板卡类型': board.board_type,
            '板卡型号': board.board_model,
            '制式': board.board_capability or '',
            '创建时间': board.created_at.strftime('%Y-%m-%d %H:%M:%S'),
            '更新时间': board.updated_at.strftime('%Y-%m-%d %H:%M:%S')
        })
    
    df = pd.DataFrame(data)
    
    # 创建Excel文件
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='板卡基础信息', index=False)
        
        # 设置列宽
        worksheet = writer.sheets['板卡基础信息']
        worksheet.column_dimensions['A'].width = 15
        worksheet.column_dimensions['B'].width = 15
        worksheet.column_dimensions['C'].width = 20
        worksheet.column_dimensions['D'].width = 25
        worksheet.column_dimensions['E'].width = 20
        worksheet.column_dimensions['F'].width = 20
    
    output.seek(0)
    
    return send_file(output, download_name='板卡基础信息.xlsx', as_attachment=True)


@app.route('/board/import', methods=['POST'])
@login_required
@module_write_required('board')
def board_import():
    """从Excel导入板卡数据（批量提交优化版）"""
    BATCH_SIZE = 200
    
    if 'file' not in request.files or request.files['file'].filename == '':
        flash('请选择文件', 'danger')
        return redirect(url_for('board_list'))
    
    file = request.files['file']
    if not file.filename.endswith(('.xlsx', '.xls')):
        flash('只支持Excel文件(.xlsx, .xls)', 'danger')
        return redirect(url_for('board_list'))
    
    try:
        df = pd.read_excel(file, dtype=str)
        
        required_columns = ['厂家', '板卡类型', '板卡型号']
        for col in required_columns:
            if col not in df.columns:
                flash(f'缺少必要列：{col}', 'danger')
                return redirect(url_for('board_list'))
        
        success_count = 0
        error_count = 0
        batch_rows = 0
        
        for row in df.itertuples(index=False):
            try:
                board_model = str(getattr(row, '板卡型号', '')).strip()
                if not board_model:
                    error_count += 1
                    continue
                
                existing = Board.query.filter_by(board_model=board_model).first()
                if existing:
                    existing.manufacturer = str(getattr(row, '厂家', '')).strip()
                    existing.board_type = str(getattr(row, '板卡类型', '')).strip()
                    existing.board_capability = str(getattr(row, '制式', '')).strip() if pd.notna(getattr(row, '制式', '')) else ''
                    existing.updated_at = beijing_now()
                else:
                    new_board = Board(
                        manufacturer=str(getattr(row, '厂家', '')).strip(),
                        board_type=str(getattr(row, '板卡类型', '')).strip(),
                        board_model=board_model,
                        board_capability=str(getattr(row, '制式', '')).strip() if pd.notna(getattr(row, '制式', '')) else ''
                    )
                    db.session.add(new_board)
                success_count += 1
                
                batch_rows += 1
                if batch_rows >= BATCH_SIZE:
                    db.session.commit()
                    db.session.expunge_all()
                    batch_rows = 0
                    gc.collect()
            except Exception:
                error_count += 1
        
        if batch_rows > 0:
            db.session.commit()
        flash(f'导入完成：成功{success_count}条，失败{error_count}条', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'导入失败：{str(e)}', 'danger')
    
    return redirect(url_for('board_list'))


@app.route('/board/delete_all', methods=['POST'])
@login_required
@module_write_required('board')
def board_delete_all():
    """一键删除全部板卡数据"""
    try:
        count = Board.query.count()
        Board.query.delete()
        db.session.commit()
        flash(f'已成功删除全部 {count} 条板卡数据', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'删除失败：{str(e)}', 'danger')
    return redirect(url_for('board_list'))


# ==================== 初始化数据库与创建默认管理员 ====================

def init_db():
    """初始化数据库，创建所有表"""
    with app.app_context():
        db.create_all()
        
        # 迁移：为rru表添加rru_category列（如果不存在）
        try:
            db.session.execute(db.text("ALTER TABLE rru ADD COLUMN rru_category VARCHAR(50)"))
            db.session.commit()
            print('rru表已添加rru_category列')
        except Exception:
            db.session.rollback()
        
        # 迁移：为rru表添加format列（制式）
        try:
            db.session.execute(db.text("ALTER TABLE rru ADD COLUMN format VARCHAR(50)"))
            db.session.commit()
            print('rru表已添加format列')
        except Exception:
            db.session.rollback()
        
        # 迁移：为online_device表添加新列（从占位模型升级）
        online_device_columns = [
            ('manufacturer', 'VARCHAR(50) NOT NULL DEFAULT ""'),
            ('network_mode', 'VARCHAR(50)'),
            ('device_type', 'VARCHAR(50) NOT NULL DEFAULT ""'),
            ('ne_name', 'VARCHAR(100)'),
            ('site_name', 'VARCHAR(100)'),
            ('cell_name', 'VARCHAR(100)'),
            ('device_name', 'VARCHAR(100)'),
            ('device_model', 'VARCHAR(100) NOT NULL DEFAULT ""'),
            ('device_serial', 'VARCHAR(100) NOT NULL DEFAULT ""'),
            ('data_update_date', 'DATETIME'),
            ('created_at', 'DATETIME'),
            ('updated_at', 'DATETIME'),
        ]
        for col_name, col_type in online_device_columns:
            try:
                db.session.execute(db.text(f"ALTER TABLE online_device ADD COLUMN {col_name} {col_type}"))
                db.session.commit()
            except Exception:
                db.session.rollback()
        
        # 迁移：为users表添加realname列（如果不存在）
        try:
            db.session.execute(db.text("ALTER TABLE users ADD COLUMN realname VARCHAR(50) DEFAULT ''"))
            db.session.commit()
            print('users表已添加realname列')
        except Exception:
            db.session.rollback()
        
        # 迁移：为 decommissioned_device 表添加列
        decommission_columns = [
            ('decommission_type', 'VARCHAR(50)'),
            ('device_type', 'VARCHAR(50)'),
            ('district', 'VARCHAR(50)'),
            ('category', 'VARCHAR(50)'),
            ('decommission_time', 'DATETIME'),
            ('ne_name', 'VARCHAR(100)'),
            ('province_name', 'VARCHAR(100)'),
            ('manufacturer', 'VARCHAR(50)'),
            ('decommission_evaluation', 'VARCHAR(200)'),
            ('platform_number', 'VARCHAR(100)'),
            ('asset_work_order', 'VARCHAR(100)'),
            ('device_model', 'VARCHAR(100)'),
            ('device_serial', 'VARCHAR(100)'),
            ('current_status', 'VARCHAR(100) DEFAULT "退网待拆-未派单"'),
            ('created_at', 'DATETIME'),
            ('updated_at', 'DATETIME'),
        ]
        for col_name, col_type in decommission_columns:
            try:
                db.session.execute(db.text(f"ALTER TABLE decommissioned_device ADD COLUMN {col_name} {col_type}"))
                db.session.commit()
            except Exception:
                db.session.rollback()
        
        # 迁移：为 work_order_item 表添加列
        work_order_item_columns = [
            ('is_demolished', 'VARCHAR(10)'),
            ('is_inbound', 'VARCHAR(10)'),
            ('is_good', 'VARCHAR(10)'),
            ('inbound_person', 'VARCHAR(50)'),
            ('inbound_time', 'DATETIME'),
            ('remark', 'TEXT'),
            ('created_at', 'DATETIME'),
            ('updated_at', 'DATETIME'),
        ]
        for col_name, col_type in work_order_item_columns:
            try:
                db.session.execute(db.text(f"ALTER TABLE work_order_item ADD COLUMN {col_name} {col_type}"))
                db.session.commit()
            except Exception:
                db.session.rollback()
        
        # 检查是否已有管理员账号
        admin = User.query.filter_by(username='admin').first()
        if not admin:
            admin_user = User(username='admin', role='admin')
            admin_user.set_password('admin123')
            db.session.add(admin_user)
            db.session.commit()
            print('默认管理员已创建：用户名 admin，密码 admin123')
        
        # 添加示例RRU数据（可选）
        if RRU.query.count() == 0:
            sample_rrus = [
                RRU(manufacturer='华为', model='RRU5816', frequency_band='1800MHz', antenna_channels='2T2R', ibw=40),
                RRU(manufacturer='中兴', model='R8978E', frequency_band='900MHz', antenna_channels='4T4R', ibw=50),
                RRU(manufacturer='爱立信', model='RRUS31', frequency_band='2100MHz', antenna_channels='2T2R', ibw=45),
            ]
            for rru in sample_rrus:
                db.session.add(rru)
            db.session.commit()
            print('示例RRU数据已添加')
        
        # 添加示例板卡数据（可选）
        if Board.query.count() == 0:
            sample_boards = [
                Board(manufacturer='华为', board_type='基带板', board_model='BBU3900', board_capability='支持5G NR'),
                Board(manufacturer='中兴', board_type='射频板', board_model='RRU3257', board_capability='支持4G LTE'),
                Board(manufacturer='爱立信', board_type='电源板', board_model='PSU-48V', board_capability='48V直流供电'),
                Board(manufacturer='华为', board_type='传输板', board_model='ETPE', board_capability='以太网传输'),
                Board(manufacturer='中兴', board_type='基带板', board_model='BBU V9200', board_capability='支持5G SA/NSA'),
            ]
            for board in sample_boards:
                db.session.add(board)
            db.session.commit()
            print('示例板卡数据已添加')


# ==================== 仓库管理模块路由 ====================

@app.route('/warehouse')
@login_required
def warehouse_index():
    """仓库管理主页"""
    inbound_count = WarehouseInboundDevice.query.count()
    good_count = WarehouseInboundDevice.query.filter_by(is_good='是').count()
    outbound_count = WarehouseOutboundDevice.query.count()
    
    return render_template('warehouse_index.html', 
                         inbound_count=inbound_count,
                         good_count=good_count,
                         outbound_count=outbound_count)


@app.route('/warehouse/inbound')
@login_required
def warehouse_inbound_list():
    """入库设备列表"""
    # 获取搜索参数
    manufacturer = request.args.get('manufacturer', '')
    device_model = request.args.get('device_model', '')
    device_serial = request.args.get('device_serial', '')
    is_good = request.args.get('is_good', '')
    page = request.args.get('page', 1, type=int)
    per_page = 10  # 每页显示10条记录
    
    # 构建查询
    query = WarehouseInboundDevice.query
    if manufacturer:
        query = query.filter(WarehouseInboundDevice.manufacturer.contains(manufacturer))
    if device_model:
        query = query.filter(WarehouseInboundDevice.device_model.contains(device_model))
    if device_serial:
        query = query.filter(WarehouseInboundDevice.device_serial.contains(device_serial))
    if is_good:
        query = query.filter(WarehouseInboundDevice.is_good == is_good)
    
    # 分页查询
    pagination = query.order_by(WarehouseInboundDevice.created_at.desc()).paginate(
        page=page, per_page=per_page, error_out=False
    )
    
    return render_template('warehouse_inbound_list.html', 
                         pagination=pagination,
                         inbound_list=pagination.items,
                         manufacturer=manufacturer,
                         device_model=device_model,
                         device_serial=device_serial,
                         is_good=is_good)


@app.route('/warehouse/inbound/add', methods=['GET', 'POST'])
@login_required
@module_write_required('warehouse')
def warehouse_inbound_add():
    """添加入库设备"""
    if request.method == 'POST':
        device_model = request.form.get('device_model', '').strip()
        
        # 校验设备型号是否在基础信息库中
        is_valid, error_msg = validate_device_model(device_model)
        if not is_valid:
            flash(error_msg, 'danger')
            return redirect(url_for('warehouse_inbound_add'))
        
        new_device = WarehouseInboundDevice(
            board_type=request.form.get('board_type'),
            manufacturer=request.form.get('manufacturer'),
            device_model=request.form.get('device_model'),
            device_serial=request.form.get('device_serial'),
            device_type=request.form.get('device_type'),
            asset_code=request.form.get('asset_code'),
            remarks=request.form.get('remarks'),
            is_good=request.form.get('is_good'),
            inbound_site=request.form.get('inbound_site'),
            inbound_person=request.form.get('inbound_person'),
            inbound_time=datetime.strptime(request.form.get('inbound_time'), '%Y-%m-%d') if request.form.get('inbound_time') else beijing_now()
        )
        db.session.add(new_device)
        db.session.commit()
        flash('入库设备添加成功', 'success')
        sync_decommission_status()
        return redirect(url_for('warehouse_inbound_list'))
    
    return render_template('warehouse_inbound_form.html', title='添加入库设备', device=None)


@app.route('/warehouse/inbound/edit/<int:id>', methods=['GET', 'POST'])
@login_required
@module_write_required('warehouse')
def warehouse_inbound_edit(id):
    """编辑入库设备"""
    device = WarehouseInboundDevice.query.get_or_404(id)
    
    if request.method == 'POST':
        new_device_serial = request.form.get('device_serial', '').strip()
        new_device_model = request.form.get('device_model', '').strip()
        
        # 校验设备型号是否在基础信息库中
        is_valid, error_msg = validate_device_model(new_device_model)
        if not is_valid:
            flash(error_msg, 'danger')
            return redirect(url_for('warehouse_inbound_edit', id=id))
        
        # 检查设备串号是否重复（排除当前设备）
        if new_device_serial != device.device_serial:
            existing_device = WarehouseInboundDevice.query.filter_by(device_serial=new_device_serial).first()
            if existing_device:
                # 如果设备串号已存在，自动覆盖更新该设备
                existing_device.board_type = request.form.get('board_type')
                existing_device.manufacturer = request.form.get('manufacturer')
                existing_device.device_model = request.form.get('device_model')
                existing_device.device_type = request.form.get('device_type')
                existing_device.asset_code = request.form.get('asset_code')
                existing_device.remarks = request.form.get('remarks')
                existing_device.is_good = request.form.get('is_good')
                existing_device.inbound_site = request.form.get('inbound_site')
                existing_device.inbound_person = request.form.get('inbound_person')
                if request.form.get('inbound_time'):
                    existing_device.inbound_time = datetime.strptime(request.form.get('inbound_time'), '%Y-%m-%d')
                existing_device.updated_at = beijing_now()
                
                # 删除当前设备（因为设备串号已变更，需要保持唯一性）
                db.session.delete(device)
                
                db.session.commit()
                flash(f'设备串号 {new_device_serial} 已存在，已自动覆盖更新该设备信息', 'info')
                return redirect(url_for('warehouse_inbound_list'))
        
        # 正常更新当前设备
        device.board_type = request.form.get('board_type')
        device.manufacturer = request.form.get('manufacturer')
        device.device_model = request.form.get('device_model')
        device.device_serial = new_device_serial
        device.device_type = request.form.get('device_type')
        device.asset_code = request.form.get('asset_code')
        device.remarks = request.form.get('remarks')
        device.is_good = request.form.get('is_good')
        device.inbound_site = request.form.get('inbound_site')
        device.inbound_person = request.form.get('inbound_person')
        if request.form.get('inbound_time'):
            device.inbound_time = datetime.strptime(request.form.get('inbound_time'), '%Y-%m-%d')
        device.updated_at = beijing_now()
        
        db.session.commit()
        flash('入库设备编辑成功', 'success')
        sync_decommission_status()
        return redirect(url_for('warehouse_inbound_list'))
    
    return render_template('warehouse_inbound_form.html', title='编辑入库设备', device=device)


@app.route('/warehouse/inbound/delete/<int:id>')
@login_required
@module_write_required('warehouse')
def warehouse_inbound_delete(id):
    """删除入库设备"""
    device = WarehouseInboundDevice.query.get_or_404(id)
    db.session.delete(device)
    db.session.commit()
    flash('入库设备删除成功', 'success')
    sync_decommission_status()
    return redirect(url_for('warehouse_inbound_list'))


@app.route('/warehouse/inbound/delete_all', methods=['POST'])
@login_required
@module_write_required('warehouse')
def warehouse_inbound_delete_all():
    """一键删除全部入库设备"""
    try:
        count = WarehouseInboundDevice.query.count()
        WarehouseInboundDevice.query.delete()
        db.session.commit()
        sync_decommission_status()
        flash(f'已成功删除全部 {count} 条入库设备数据', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'删除失败：{str(e)}', 'danger')
    return redirect(url_for('warehouse_inbound_list'))


@app.route('/warehouse/outbound')
@login_required
def warehouse_outbound_list():
    """出库设备列表"""
    # 获取搜索参数
    manufacturer = request.args.get('manufacturer', '')
    device_model = request.args.get('device_model', '')
    project_manager = request.args.get('project_manager', '')
    transfer_status = request.args.get('transfer_status', '')
    page = request.args.get('page', 1, type=int)
    per_page = 10  # 每页显示10条记录
    
    # 构建查询
    query = WarehouseOutboundDevice.query
    if manufacturer:
        query = query.filter(WarehouseOutboundDevice.manufacturer.contains(manufacturer))
    if device_model:
        query = query.filter(WarehouseOutboundDevice.device_model.contains(device_model))
    if project_manager:
        query = query.filter(WarehouseOutboundDevice.project_manager.contains(project_manager))
    if transfer_status:
        query = query.filter(WarehouseOutboundDevice.transfer_status.contains(transfer_status))
    
    # 分页查询
    pagination = query.order_by(WarehouseOutboundDevice.outbound_time.desc()).paginate(
        page=page, per_page=per_page, error_out=False
    )
    
    return render_template('warehouse_outbound_list.html', 
                         pagination=pagination,
                         outbound_list=pagination.items,
                         manufacturer=manufacturer,
                         device_model=device_model,
                         project_manager=project_manager,
                         transfer_status=transfer_status)


@app.route('/warehouse/inbound/outbound', methods=['POST'])
@login_required
@module_write_required('warehouse')
def warehouse_inbound_outbound():
    """入库设备出库操作"""
    device_ids = request.form.getlist('device_ids')
    
    if not device_ids:
        flash('请选择要出库的设备', 'danger')
        return redirect(url_for('warehouse_inbound_list'))
    
    success_count = 0
    error_count = 0
    
    for device_id in device_ids:
        try:
            inbound_device = WarehouseInboundDevice.query.get(int(device_id))
            if inbound_device:
                # 创建出库记录
                outbound_device = WarehouseOutboundDevice(
                    inbound_device_id=inbound_device.id,
                    board_type=inbound_device.board_type,
                    manufacturer=inbound_device.manufacturer,
                    device_model=inbound_device.device_model,
                    device_serial=inbound_device.device_serial,
                    device_type=inbound_device.device_type,
                    asset_code=inbound_device.asset_code,
                    remarks=inbound_device.remarks,
                    is_good=inbound_device.is_good,
                    inbound_site=inbound_device.inbound_site,
                    inbound_person=inbound_device.inbound_person,
                    inbound_time=inbound_device.inbound_time,
                    receiver=request.form.get('receiver'),
                    receiver_phone=request.form.get('receiver_phone'),
                    project_manager=request.form.get('project_manager'),
                    outbound_time=datetime.strptime(request.form.get('outbound_time'), '%Y-%m-%d') if request.form.get('outbound_time') else beijing_now(),
                    transfer_status=request.form.get('transfer_status'),
                    project_number=request.form.get('project_number'),
                    reuse_site=request.form.get('reuse_site')
                )
                db.session.add(outbound_device)
                
                # 删除入库设备记录（而不是标记为已出库）
                db.session.delete(inbound_device)
                
                success_count += 1
            else:
                error_count += 1
        except Exception as e:
            error_count += 1
    
    db.session.commit()
    flash(f'出库完成：成功{success_count}条，失败{error_count}条', 'success')
    return redirect(url_for('warehouse_inbound_list'))


@app.route('/warehouse/inbound/export')
@login_required
def warehouse_inbound_export():
    """导出入库设备列表为Excel（流式写入，节省内存）"""
    output = io.BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '入库设备列表'
    headers = ['设备类型', '厂家', '设备型号', '设备串号', '制式', '资产编码', '备注', '是否好件', '入库退网站点', '入库人', '入库时间']
    ws.append(headers)
    # 流式遍历，逐行写入
    for device in WarehouseInboundDevice.query.yield_per(500):
        ws.append([
            device.board_type, device.manufacturer, device.device_model, device.device_serial,
            device.device_type or '', device.asset_code or '', device.remarks or '', device.is_good,
            device.inbound_site or '', device.inbound_person or '',
            device.inbound_time.strftime('%Y-%m-%d') if device.inbound_time else ''
        ])
    wb.save(output)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name=f'入库设备列表_{datetime.now().strftime("%Y%m%d")}.xlsx',
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


@app.route('/warehouse/outbound/edit/<int:id>', methods=['GET', 'POST'])
@login_required
@module_write_required('warehouse')
def warehouse_outbound_edit(id):
    """编辑出库设备"""
    device = WarehouseOutboundDevice.query.get_or_404(id)
    
    if request.method == 'POST':
        device.receiver = request.form.get('receiver')
        device.receiver_phone = request.form.get('receiver_phone')
        device.project_manager = request.form.get('project_manager')
        device.transfer_status = request.form.get('transfer_status')
        device.project_number = request.form.get('project_number')
        device.reuse_site = request.form.get('reuse_site')
        
        outbound_time_str = request.form.get('outbound_time')
        if outbound_time_str:
            device.outbound_time = datetime.strptime(outbound_time_str, '%Y-%m-%d')
        
        db.session.commit()
        flash('出库设备信息更新成功', 'success')
        return redirect(url_for('warehouse_outbound_list'))
    
    return render_template('warehouse_outbound_form.html', device=device)


@app.route('/warehouse/outbound/delete/<int:id>')
@login_required
@module_write_required('warehouse')
def warehouse_outbound_delete(id):
    """删除出库设备"""
    device = WarehouseOutboundDevice.query.get_or_404(id)
    
    try:
        db.session.delete(device)
        db.session.commit()
        flash('出库设备删除成功', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'删除失败：{str(e)}', 'danger')
    
    return redirect(url_for('warehouse_outbound_list'))


@app.route('/warehouse/outbound/delete_all', methods=['POST'])
@login_required
@module_write_required('warehouse')
def warehouse_outbound_delete_all():
    """一键删除全部出库设备"""
    try:
        count = WarehouseOutboundDevice.query.count()
        WarehouseOutboundDevice.query.delete()
        db.session.commit()
        flash(f'已成功删除全部 {count} 条出库设备数据', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'删除失败：{str(e)}', 'danger')
    return redirect(url_for('warehouse_outbound_list'))


@app.route('/warehouse/outbound/export')
@login_required
def warehouse_outbound_export():
    """导出出库设备列表为Excel（流式写入，节省内存）"""
    output = io.BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '出库设备列表'
    headers = ['设备类型', '厂家', '设备型号', '设备串号', '制式', '资产编码', '是否好件', '入库退网站点', '入库人', '入库时间',
               '领料人', '领料人电话', '工程项目经理', '出库时间', '调拨情况', '项目编号', '利旧复开站点']
    ws.append(headers)
    for device in WarehouseOutboundDevice.query.yield_per(500):
        ws.append([
            device.board_type, device.manufacturer, device.device_model, device.device_serial,
            device.device_type or '', device.asset_code or '', device.is_good,
            device.inbound_site or '', device.inbound_person or '',
            device.inbound_time.strftime('%Y-%m-%d') if device.inbound_time else '',
            device.receiver or '', device.receiver_phone or '', device.project_manager or '',
            device.outbound_time.strftime('%Y-%m-%d') if device.outbound_time else '',
            device.transfer_status or '', device.project_number or '', device.reuse_site or ''
        ])
    wb.save(output)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name=f'出库设备列表_{datetime.now().strftime("%Y%m%d")}.xlsx',
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


@app.route('/warehouse/outbound/batch_transfer', methods=['POST'])
@login_required
@module_write_required('warehouse')
def warehouse_outbound_batch_transfer():
    """批量调拨出库设备"""
    device_ids = request.form.getlist('device_ids')
    project_manager = request.form.get('project_manager')
    transfer_status = request.form.get('transfer_status')
    project_number = request.form.get('project_number')
    reuse_site = request.form.get('reuse_site')
    
    if not device_ids:
        flash('请至少选择一个设备进行调拨', 'danger')
        return redirect(url_for('warehouse_outbound_list'))
    
    try:
        for device_id in device_ids:
            device = WarehouseOutboundDevice.query.get(device_id)
            if device:
                if project_manager:
                    device.project_manager = project_manager
                if transfer_status:
                    device.transfer_status = transfer_status
                if project_number:
                    device.project_number = project_number
                if reuse_site:
                    device.reuse_site = reuse_site
        
        db.session.commit()
        flash(f'成功调拨 {len(device_ids)} 台设备', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'调拨失败：{str(e)}', 'danger')
    
    return redirect(url_for('warehouse_outbound_list'))


@app.route('/warehouse/outbound/import', methods=['POST'])
@login_required
@module_write_required('warehouse')
def warehouse_outbound_import():
    """批量导入出库设备（批量提交优化版）"""
    BATCH_SIZE = 200
    
    if 'file' not in request.files:
        flash('请选择文件', 'danger')
        return redirect(url_for('warehouse_outbound_list'))
    
    file = request.files['file']
    if file.filename == '':
        flash('请选择文件', 'danger')
        return redirect(url_for('warehouse_outbound_list'))
    
    if not file.filename.endswith(('.xlsx', '.xls')):
        flash('请上传Excel文件（.xlsx或.xls格式）', 'danger')
        return redirect(url_for('warehouse_outbound_list'))
    
    try:
        df = pd.read_excel(file, dtype=str)
        
        required_columns = ['设备类型', '厂家', '设备型号', '设备串号']
        missing_columns = [col for col in required_columns if col not in df.columns]
        if missing_columns:
            flash(f'Excel文件缺少必要的列：{missing_columns}', 'danger')
            return redirect(url_for('warehouse_outbound_list'))
        
        # 预加载所有已存在的设备串号
        existing_serials = set(
            r[0] for r in db.session.query(WarehouseOutboundDevice.device_serial).all()
        )
        
        success_count = 0
        update_count = 0
        error_count = 0
        error_details = []
        duplicate_details = []
        batch_rows = 0
        
        def parse_date(val):
            if val and str(val).strip():
                try:
                    return datetime.strptime(str(val).strip(), '%Y-%m-%d')
                except:
                    return beijing_now()
            return beijing_now()
        
        for row in df.itertuples(index=False):
            try:
                board_type = str(getattr(row, '设备类型', '')).strip()
                manufacturer = str(getattr(row, '厂家', '')).strip()
                device_model_val = str(getattr(row, '设备型号', '')).strip()
                device_serial = str(getattr(row, '设备串号', '')).strip()
                
                if not board_type or not manufacturer or not device_model_val or not device_serial:
                    error_count += 1
                    if len(error_details) < 50:
                        error_details.append("必填字段不能为空")
                    continue
                
                inbound_time = parse_date(getattr(row, '入库时间', ''))
                outbound_time = parse_date(getattr(row, '出库时间', ''))
                
                if device_serial in existing_serials:
                    existing_device = WarehouseOutboundDevice.query.filter_by(device_serial=device_serial).first()
                    if existing_device:
                        existing_device.board_type = board_type
                        existing_device.manufacturer = manufacturer
                        existing_device.device_model = device_model_val
                        existing_device.device_type = str(getattr(row, '制式', '')).strip() if pd.notna(getattr(row, '制式', '')) else ''
                        existing_device.asset_code = str(getattr(row, '资产编码', '')).strip() if pd.notna(getattr(row, '资产编码', '')) else ''
                        existing_device.is_good = '是' if str(getattr(row, '是否好件', '是')).strip() in ['是', '1', 'true', 'True', 'Y', 'y'] else '否'
                        existing_device.inbound_site = str(getattr(row, '入库退网站点', '')).strip() if pd.notna(getattr(row, '入库退网站点', '')) else ''
                        existing_device.inbound_person = str(getattr(row, '入库人', '')).strip() if pd.notna(getattr(row, '入库人', '')) else ''
                        existing_device.inbound_time = inbound_time
                        existing_device.receiver = str(getattr(row, '领料人', '')).strip() if pd.notna(getattr(row, '领料人', '')) else ''
                        existing_device.receiver_phone = str(getattr(row, '领料人电话', '')).strip() if pd.notna(getattr(row, '领料人电话', '')) else ''
                        existing_device.project_manager = str(getattr(row, '工程项目经理', '')).strip() if pd.notna(getattr(row, '工程项目经理', '')) else ''
                        existing_device.outbound_time = outbound_time
                        existing_device.transfer_status = str(getattr(row, '调拨情况', '')).strip() if pd.notna(getattr(row, '调拨情况', '')) else ''
                        existing_device.project_number = str(getattr(row, '项目编号', '')).strip() if pd.notna(getattr(row, '项目编号', '')) else ''
                        existing_device.reuse_site = str(getattr(row, '利旧复开站点', '')).strip() if pd.notna(getattr(row, '利旧复开站点', '')) else ''
                        existing_device.updated_at = beijing_now()
                        update_count += 1
                        if len(duplicate_details) < 50:
                            duplicate_details.append(f"设备串号 {device_serial} 已存在，已覆盖更新")
                else:
                    new_device = WarehouseOutboundDevice(
                        board_type=board_type,
                        manufacturer=manufacturer,
                        device_model=device_model_val,
                        device_serial=device_serial,
                        device_type=str(getattr(row, '制式', '')).strip() if pd.notna(getattr(row, '制式', '')) else '',
                        asset_code=str(getattr(row, '资产编码', '')).strip() if pd.notna(getattr(row, '资产编码', '')) else '',
                        is_good='是' if str(getattr(row, '是否好件', '是')).strip() in ['是', '1', 'true', 'True', 'Y', 'y'] else '否',
                        inbound_site=str(getattr(row, '入库退网站点', '')).strip() if pd.notna(getattr(row, '入库退网站点', '')) else '',
                        inbound_person=str(getattr(row, '入库人', '')).strip() if pd.notna(getattr(row, '入库人', '')) else '',
                        inbound_time=inbound_time,
                        receiver=str(getattr(row, '领料人', '')).strip() if pd.notna(getattr(row, '领料人', '')) else '',
                        receiver_phone=str(getattr(row, '领料人电话', '')).strip() if pd.notna(getattr(row, '领料人电话', '')) else '',
                        project_manager=str(getattr(row, '工程项目经理', '')).strip() if pd.notna(getattr(row, '工程项目经理', '')) else '',
                        outbound_time=outbound_time,
                        transfer_status=str(getattr(row, '调拨情况', '')).strip() if pd.notna(getattr(row, '调拨情况', '')) else '',
                        project_number=str(getattr(row, '项目编号', '')).strip() if pd.notna(getattr(row, '项目编号', '')) else '',
                        reuse_site=str(getattr(row, '利旧复开站点', '')).strip() if pd.notna(getattr(row, '利旧复开站点', '')) else ''
                    )
                    db.session.add(new_device)
                    existing_serials.add(device_serial)
                    success_count += 1
                
                batch_rows += 1
                if batch_rows >= BATCH_SIZE:
                    db.session.commit()
                    db.session.expunge_all()
                    batch_rows = 0
                    gc.collect()
            except Exception as e:
                error_count += 1
                if len(error_details) < 50:
                    error_details.append(str(e))
        
        if batch_rows > 0:
            db.session.commit()
        
        if success_count > 0:
            flash(f'导入完成：新增{success_count}条', 'success')
        if update_count > 0:
            flash(f'导入完成：更新{update_count}条重复设备', 'info')
            if len(duplicate_details) > 5:
                flash(f'共 {update_count} 条重复设备已更新', 'info')
        if error_count > 0:
            flash(f'导入失败：{error_count}条，请查看详细错误信息', 'warning')
            for detail in error_details[:5]:
                flash(detail, 'warning')
            if len(error_details) > 5:
                flash(f'... 还有{len(error_details)-5}条错误信息', 'warning')
    except Exception as e:
        db.session.rollback()
        flash(f'导入失败：{str(e)}，请检查Excel文件格式', 'danger')
    
    return redirect(url_for('warehouse_outbound_list'))


@app.route('/api/check_serial')
@login_required
def check_serial_duplicate():
    """检查设备串号是否重复"""
    serial = request.args.get('serial', '').strip()
    if not serial:
        return jsonify({'exists': False})
    
    # 检查设备串号是否已存在
    existing_device = WarehouseInboundDevice.query.filter_by(device_serial=serial).first()
    
    return jsonify({
        'exists': existing_device is not None,
        'device_info': {
            'board_type': existing_device.board_type if existing_device else None,
            'manufacturer': existing_device.manufacturer if existing_device else None,
            'device_model': existing_device.device_model if existing_device else None
        } if existing_device else None
    })


@app.route('/warehouse/inbound/import', methods=['POST'])
@login_required
@module_write_required('warehouse')
def warehouse_inbound_import():
    """导入Excel文件添加入库设备（批量提交优化版）"""
    BATCH_SIZE = 200
    
    if 'file' not in request.files:
        flash('请选择文件', 'danger')
        return redirect(url_for('warehouse_inbound_list'))
    
    file = request.files['file']
    if file.filename == '':
        flash('请选择文件', 'danger')
        return redirect(url_for('warehouse_inbound_list'))
    
    if not file.filename.endswith(('.xlsx', '.xls')):
        flash('请上传Excel文件（.xlsx或.xls格式）', 'danger')
        return redirect(url_for('warehouse_inbound_list'))
    
    try:
        df = pd.read_excel(file, dtype=str)
        
        required_columns = ['设备类型', '厂家', '设备型号', '设备串号']
        missing_columns = [col for col in required_columns if col not in df.columns]
        if missing_columns:
            flash(f'Excel文件缺少必要的列：{missing_columns}', 'danger')
            return redirect(url_for('warehouse_inbound_list'))
        
        # 批量校验所有设备型号
        device_models_in_excel = []
        for _, row in df.iterrows():
            model = row.get('设备型号', '')
            if pd.notna(model) and str(model).strip():
                device_models_in_excel.append(str(model).strip())
        
        invalid_models = validate_device_models_batch(device_models_in_excel)
        if invalid_models:
            models_str = '、'.join(invalid_models)
            flash(f'以下设备型号不在基础信息库中：{models_str}，请找管理员添加此型号！导入已取消。', 'danger')
            return redirect(url_for('warehouse_inbound_list'))
        
        # 预加载所有已存在的设备串号，避免逐行查询
        existing_serials = set(
            r[0] for r in db.session.query(WarehouseInboundDevice.device_serial).all()
        )
        
        success_count = 0
        update_count = 0
        error_count = 0
        error_details = []
        duplicate_details = []
        batch_rows = 0
        
        for row in df.itertuples(index=False):
            try:
                board_type = str(getattr(row, '设备类型', '')).strip()
                manufacturer = str(getattr(row, '厂家', '')).strip()
                device_model = str(getattr(row, '设备型号', '')).strip()
                device_serial = str(getattr(row, '设备串号', '')).strip()
                
                if not board_type or not manufacturer or not device_model or not device_serial:
                    error_count += 1
                    if len(error_details) < 50:
                        error_details.append(f"必填字段不能为空")
                    continue
                
                # 处理入库时间
                inbound_time_str = getattr(row, '入库时间', '')
                if inbound_time_str and str(inbound_time_str).strip():
                    try:
                        inbound_time = datetime.strptime(str(inbound_time_str).strip(), '%Y-%m-%d')
                    except:
                        inbound_time = beijing_now()
                else:
                    inbound_time = beijing_now()
                
                if device_serial in existing_serials:
                    # 更新现有设备
                    existing_device = WarehouseInboundDevice.query.filter_by(device_serial=device_serial).first()
                    if existing_device:
                        existing_device.board_type = board_type
                        existing_device.manufacturer = manufacturer
                        existing_device.device_model = device_model
                        existing_device.device_type = str(getattr(row, '制式', '')).strip() if pd.notna(getattr(row, '制式', '')) else ''
                        existing_device.asset_code = str(getattr(row, '资产编码', '')).strip() if pd.notna(getattr(row, '资产编码', '')) else ''
                        existing_device.remarks = str(getattr(row, '备注', '')).strip() if pd.notna(getattr(row, '备注', '')) else ''
                        existing_device.is_good = '是' if str(getattr(row, '是否好件', '是')).strip() in ['是', '1', 'true', 'True', 'Y', 'y'] else '否'
                        existing_device.inbound_site = str(getattr(row, '入库退网站点', '')).strip() if pd.notna(getattr(row, '入库退网站点', '')) else ''
                        existing_device.inbound_person = str(getattr(row, '入库人', '')).strip() if pd.notna(getattr(row, '入库人', '')) else current_user.username
                        existing_device.inbound_time = inbound_time
                        existing_device.updated_at = beijing_now()
                        update_count += 1
                        if len(duplicate_details) < 50:
                            duplicate_details.append(f"设备串号 {device_serial} 已存在，已覆盖更新")
                else:
                    new_device = WarehouseInboundDevice(
                        board_type=board_type,
                        manufacturer=manufacturer,
                        device_model=device_model,
                        device_serial=device_serial,
                        device_type=str(getattr(row, '制式', '')).strip() if pd.notna(getattr(row, '制式', '')) else '',
                        asset_code=str(getattr(row, '资产编码', '')).strip() if pd.notna(getattr(row, '资产编码', '')) else '',
                        remarks=str(getattr(row, '备注', '')).strip() if pd.notna(getattr(row, '备注', '')) else '',
                        is_good='是' if str(getattr(row, '是否好件', '是')).strip() in ['是', '1', 'true', 'True', 'Y', 'y'] else '否',
                        inbound_site=str(getattr(row, '入库退网站点', '')).strip() if pd.notna(getattr(row, '入库退网站点', '')) else '',
                        inbound_person=str(getattr(row, '入库人', '')).strip() if pd.notna(getattr(row, '入库人', '')) else current_user.username,
                        inbound_time=inbound_time
                    )
                    db.session.add(new_device)
                    existing_serials.add(device_serial)
                    success_count += 1
                
                batch_rows += 1
                if batch_rows >= BATCH_SIZE:
                    db.session.commit()
                    db.session.expunge_all()
                    batch_rows = 0
                    gc.collect()
            except Exception as e:
                error_count += 1
                if len(error_details) < 50:
                    error_details.append(str(e))
        
        if batch_rows > 0:
            db.session.commit()
        
        if success_count > 0:
            flash(f'导入完成：新增{success_count}条', 'success')
        if update_count > 0:
            flash(f'导入完成：更新{update_count}条重复设备', 'info')
            if len(duplicate_details) > 5:
                flash(f'共 {update_count} 条重复设备已更新', 'info')
        if error_count > 0:
            flash(f'导入失败：{error_count}条，请查看详细错误信息', 'warning')
            for detail in error_details[:5]:
                flash(detail, 'warning')
            if len(error_details) > 5:
                flash(f'... 还有{len(error_details)-5}条错误信息', 'warning')
        sync_decommission_status()
    except Exception as e:
        db.session.rollback()
        flash(f'导入失败：{str(e)}，请检查Excel文件格式', 'danger')
    
    return redirect(url_for('warehouse_inbound_list'))


# ==================== 在网设备管理模块 ====================

@app.route('/online_device')
@login_required
def online_device_list():
    """在网设备列表页面——支持搜索和分页"""
    manufacturer = request.args.get('manufacturer', '')
    ne_name = request.args.get('ne_name', '')
    site_name = request.args.get('site_name', '')
    cell_name = request.args.get('cell_name', '')
    device_serial = request.args.get('device_serial', '')
    
    page = request.args.get('page', 1, type=int)
    per_page = 20
    
    query = OnlineDevice.query
    if manufacturer:
        query = query.filter(OnlineDevice.manufacturer.like(f'%{manufacturer}%'))
    if ne_name:
        query = query.filter(OnlineDevice.ne_name.like(f'%{ne_name}%'))
    if site_name:
        query = query.filter(OnlineDevice.site_name.like(f'%{site_name}%'))
    if cell_name:
        query = query.filter(OnlineDevice.cell_name.like(f'%{cell_name}%'))
    if device_serial:
        query = query.filter(OnlineDevice.device_serial.like(f'%{device_serial}%'))
    
    query = query.order_by(OnlineDevice.data_update_date.desc())
    pagination = query.paginate(page=page, per_page=per_page, error_out=False)
    device_list = pagination.items
    
    return render_template('online_device_list.html', device_list=device_list, pagination=pagination,
                           manufacturer=manufacturer, ne_name=ne_name, site_name=site_name,
                           cell_name=cell_name, device_serial=device_serial)


@app.route('/online_device/add', methods=['GET', 'POST'])
@login_required
@module_write_required('online_device')
def online_device_add():
    """新增在网设备"""
    if request.method == 'POST':
        new_device = OnlineDevice(
            manufacturer=request.form.get('manufacturer', '').strip(),
            network_mode=request.form.get('network_mode', '').strip(),
            device_type=request.form.get('device_type', '').strip(),
            ne_name=request.form.get('ne_name', '').strip(),
            site_name=request.form.get('site_name', '').strip(),
            cell_name=request.form.get('cell_name', '').strip(),
            device_name=request.form.get('device_name', '').strip(),
            device_model=request.form.get('device_model', '').strip(),
            device_serial=request.form.get('device_serial', '').strip(),
            data_update_date=beijing_now()
        )
        db.session.add(new_device)
        db.session.commit()
        flash('在网设备添加成功', 'success')
        sync_decommission_status()
        return redirect(url_for('online_device_list'))
    
    return render_template('online_device_form.html', title='新增在网设备', device=None)


@app.route('/online_device/edit/<int:id>', methods=['GET', 'POST'])
@login_required
@module_write_required('online_device')
def online_device_edit(id):
    """编辑在网设备"""
    device = OnlineDevice.query.get_or_404(id)
    
    if request.method == 'POST':
        device.manufacturer = request.form.get('manufacturer', '').strip()
        device.network_mode = request.form.get('network_mode', '').strip()
        device.device_type = request.form.get('device_type', '').strip()
        device.ne_name = request.form.get('ne_name', '').strip()
        device.site_name = request.form.get('site_name', '').strip()
        device.cell_name = request.form.get('cell_name', '').strip()
        device.device_name = request.form.get('device_name', '').strip()
        device.device_model = request.form.get('device_model', '').strip()
        device.device_serial = request.form.get('device_serial', '').strip()
        device.data_update_date = beijing_now()
        device.updated_at = beijing_now()
        
        db.session.commit()
        flash('在网设备编辑成功', 'success')
        sync_decommission_status()
        return redirect(url_for('online_device_list'))
    
    return render_template('online_device_form.html', title='编辑在网设备', device=device)


@app.route('/online_device/delete/<int:id>')
@login_required
@module_write_required('online_device')
def online_device_delete(id):
    """删除单个在网设备"""
    device = OnlineDevice.query.get_or_404(id)
    try:
        db.session.delete(device)
        db.session.commit()
        flash('删除成功', 'success')
        sync_decommission_status()
    except Exception as e:
        db.session.rollback()
        flash(f'删除失败：{str(e)}', 'danger')
    return redirect(url_for('online_device_list'))


@app.route('/online_device/delete_all', methods=['POST'])
@login_required
@module_write_required('online_device')
def online_device_delete_all():
    """一键删除所有在网设备数据"""
    try:
        count = OnlineDevice.query.count()
        OnlineDevice.query.delete()
        db.session.commit()
        sync_decommission_status()
        flash(f'已成功删除全部 {count} 条在网设备数据', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'删除失败：{str(e)}', 'danger')
    return redirect(url_for('online_device_list'))


@app.route('/online_device/export')
@login_required
def online_device_export():
    """导出在网设备列表为Excel（流式写入，节省内存）"""
    output = io.BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '在网设备'
    headers = ['厂家', '制式', '设备类型', '网元名称', '中文站名', '归属小区名称', '设备名称', '设备型号', '设备串号', '数据更新日期']
    ws.append(headers)
    for d in OnlineDevice.query.order_by(OnlineDevice.data_update_date.desc()).yield_per(500):
        ws.append([
            d.manufacturer, d.network_mode or '', d.device_type,
            d.ne_name or '', d.site_name or '', d.cell_name or '',
            d.device_name or '', d.device_model, d.device_serial,
            d.data_update_date.strftime('%Y-%m-%d %H:%M:%S') if d.data_update_date else ''
        ])
    wb.save(output)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name=f'在网设备_{datetime.now().strftime("%Y%m%d")}.xlsx',
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


@app.route('/online_device/import', methods=['POST'])
@login_required
@module_write_required('online_device')
def online_device_import():
    """导入Excel文件添加在网设备（批量提交优化版）"""
    BATCH_SIZE = 200
    
    if 'file' not in request.files:
        flash('请选择文件', 'danger')
        return redirect(url_for('online_device_list'))
    
    file = request.files['file']
    if file.filename == '':
        flash('请选择文件', 'danger')
        return redirect(url_for('online_device_list'))
    
    if not file.filename.endswith(('.xlsx', '.xls')):
        flash('请上传Excel文件（.xlsx或.xls格式）', 'danger')
        return redirect(url_for('online_device_list'))
    
    try:
        df = pd.read_excel(file, dtype=str)
        required_columns = ['厂家', '设备类型', '设备型号', '设备串号']
        missing_columns = [col for col in required_columns if col not in df.columns]
        if missing_columns:
            flash(f'Excel文件缺少必要的列：{missing_columns}', 'danger')
            return redirect(url_for('online_device_list'))
        
        success_count = 0
        error_count = 0
        batch_rows = 0
        
        for row in df.itertuples(index=False):
            try:
                manufacturer = str(getattr(row, '厂家', '')).strip()
                device_type = str(getattr(row, '设备类型', '')).strip()
                device_model = str(getattr(row, '设备型号', '')).strip()
                device_serial = str(getattr(row, '设备串号', '')).strip()
                
                if not manufacturer or not device_type or not device_model or not device_serial:
                    error_count += 1
                    continue
                
                new_device = OnlineDevice(
                    manufacturer=manufacturer,
                    network_mode=str(getattr(row, '制式', '')).strip() if pd.notna(getattr(row, '制式', '')) else '',
                    device_type=device_type,
                    ne_name=str(getattr(row, '网元名称', '')).strip() if pd.notna(getattr(row, '网元名称', '')) else '',
                    site_name=str(getattr(row, '中文站名', '')).strip() if pd.notna(getattr(row, '中文站名', '')) else '',
                    cell_name=str(getattr(row, '归属小区名称', '')).strip() if pd.notna(getattr(row, '归属小区名称', '')) else '',
                    device_name=str(getattr(row, '设备名称', '')).strip() if pd.notna(getattr(row, '设备名称', '')) else '',
                    device_model=device_model,
                    device_serial=device_serial,
                    data_update_date=beijing_now()
                )
                db.session.add(new_device)
                success_count += 1
                
                batch_rows += 1
                if batch_rows >= BATCH_SIZE:
                    db.session.commit()
                    db.session.expunge_all()
                    batch_rows = 0
                    gc.collect()
            except Exception:
                error_count += 1
        
        if batch_rows > 0:
            db.session.commit()
        sync_decommission_status()
        flash(f'导入完成：成功{success_count}条，失败{error_count}条', 'success')
    except Exception as e:
        flash(f'导入失败：{str(e)}，请检查Excel文件格式', 'danger')
    
    return redirect(url_for('online_device_list'))


# ==================== 退网设备管理模块 ====================

@app.route('/decommissioning')
@login_required
def decommissioning_list():
    """退网设备列表页面——支持搜索和分页"""
    # 高效获取在线/入库设备串号集合（不写库，只读）
    online_serials = set()
    for row in db.session.query(OnlineDevice.device_serial).filter(OnlineDevice.device_serial.isnot(None)).all():
        if row[0]:
            online_serials.add(row[0].strip())
    inbound_serials = set()
    for row in db.session.query(WarehouseInboundDevice.device_serial).filter(WarehouseInboundDevice.device_serial.isnot(None)).all():
        if row[0]:
            inbound_serials.add(row[0].strip())
    
    # 搜索参数
    start_date = request.args.get('start_date', '')
    end_date = request.args.get('end_date', '')
    province_name = request.args.get('province_name', '')
    manufacturer = request.args.get('manufacturer', '')
    device_model = request.args.get('device_model', '')
    device_serial = request.args.get('device_serial', '')
    current_status = request.args.get('current_status', '')
    
    page = request.args.get('page', 1, type=int)
    per_page = 20
    
    query = DecommissionedDevice.query
    
    if start_date:
        try:
            sd = datetime.strptime(start_date, '%Y-%m-%d')
            query = query.filter(DecommissionedDevice.decommission_time >= sd)
        except ValueError:
            pass
    if end_date:
        try:
            ed = datetime.strptime(end_date, '%Y-%m-%d')
            query = query.filter(DecommissionedDevice.decommission_time <= ed)
        except ValueError:
            pass
    if province_name:
        query = query.filter(DecommissionedDevice.province_name.like(f'%{province_name}%'))
    if manufacturer:
        query = query.filter(DecommissionedDevice.manufacturer.like(f'%{manufacturer}%'))
    if device_model:
        query = query.filter(DecommissionedDevice.device_model.like(f'%{device_model}%'))
    if device_serial:
        query = query.filter(DecommissionedDevice.device_serial.like(f'%{device_serial}%'))
    if current_status:
        query = query.filter(DecommissionedDevice.current_status.like(f'%{current_status}%'))
    
    query = query.order_by(DecommissionedDevice.created_at.desc())
    pagination = query.paginate(page=page, per_page=per_page, error_out=False)
    device_list = pagination.items
    
    return render_template('decommissioning_list.html', device_list=device_list, pagination=pagination,
                           start_date=start_date, end_date=end_date, province_name=province_name,
                           manufacturer=manufacturer, device_model=device_model, device_serial=device_serial,
                           current_status=current_status,
                           online_serials=online_serials, inbound_serials=inbound_serials)


@app.route('/decommissioning/add', methods=['GET', 'POST'])
@login_required
@module_write_required('decommissioning')
def decommissioning_add():
    """新增退网设备"""
    if request.method == 'POST':
        decommission_time = None
        dt_str = request.form.get('decommission_time', '')
        if dt_str:
            try:
                decommission_time = datetime.strptime(dt_str, '%Y-%m-%d')
            except ValueError:
                pass
        
        new_device = DecommissionedDevice(
            decommission_type=request.form.get('decommission_type', '').strip(),
            device_type=request.form.get('device_type', '').strip(),
            district=request.form.get('district', '').strip(),
            category=request.form.get('category', '').strip(),
            decommission_time=decommission_time,
            ne_name=request.form.get('ne_name', '').strip(),
            province_name=request.form.get('province_name', '').strip(),
            manufacturer=request.form.get('manufacturer', '').strip(),
            decommission_evaluation=request.form.get('decommission_evaluation', '').strip(),
            platform_number=request.form.get('platform_number', '').strip(),
            asset_work_order=request.form.get('asset_work_order', '').strip(),
            device_model=request.form.get('device_model', '').strip(),
            device_serial=request.form.get('device_serial', '').strip(),
            current_status='退网待拆-未派单'
        )
        db.session.add(new_device)
        db.session.commit()
        flash('退网设备添加成功', 'success')
        return redirect(url_for('decommissioning_list'))
    
    return render_template('decommissioning_form.html', title='新增退网设备', device=None)


@app.route('/decommissioning/edit/<int:id>', methods=['GET', 'POST'])
@login_required
@module_write_required('decommissioning')
def decommissioning_edit(id):
    """编辑退网设备"""
    device = DecommissionedDevice.query.get_or_404(id)
    
    if request.method == 'POST':
        device.decommission_type = request.form.get('decommission_type', '').strip()
        device.device_type = request.form.get('device_type', '').strip()
        device.district = request.form.get('district', '').strip()
        device.category = request.form.get('category', '').strip()
        dt_str = request.form.get('decommission_time', '')
        if dt_str:
            try:
                device.decommission_time = datetime.strptime(dt_str, '%Y-%m-%d')
            except ValueError:
                pass
        device.ne_name = request.form.get('ne_name', '').strip()
        device.province_name = request.form.get('province_name', '').strip()
        device.manufacturer = request.form.get('manufacturer', '').strip()
        device.decommission_evaluation = request.form.get('decommission_evaluation', '').strip()
        device.platform_number = request.form.get('platform_number', '').strip()
        device.asset_work_order = request.form.get('asset_work_order', '').strip()
        device.device_model = request.form.get('device_model', '').strip()
        device.device_serial = request.form.get('device_serial', '').strip()
        device.updated_at = beijing_now()
        
        db.session.commit()
        flash('退网设备编辑成功', 'success')
        return redirect(url_for('decommissioning_list'))
    
    return render_template('decommissioning_form.html', title='编辑退网设备', device=device)


@app.route('/decommissioning/delete/<int:id>')
@login_required
@module_write_required('decommissioning')
def decommissioning_delete(id):
    """删除单个退网设备"""
    device = DecommissionedDevice.query.get_or_404(id)
    try:
        db.session.delete(device)
        db.session.commit()
        flash('删除成功', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'删除失败：{str(e)}', 'danger')
    return redirect(url_for('decommissioning_list'))


@app.route('/decommissioning/delete_all', methods=['POST'])
@login_required
@module_write_required('decommissioning')
def decommissioning_delete_all():
    """一键删除所有退网设备"""
    try:
        count = DecommissionedDevice.query.count()
        DecommissionedDevice.query.delete()
        db.session.commit()
        flash(f'已成功删除全部 {count} 条退网设备数据', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'删除失败：{str(e)}', 'danger')
    return redirect(url_for('decommissioning_list'))


@app.route('/decommissioning/batch_edit', methods=['POST'])
@login_required
@module_write_required('decommissioning')
def decommissioning_batch_edit():
    """批量编辑退网设备"""
    device_ids = request.form.getlist('device_ids')
    if not device_ids:
        flash('请选择要编辑的设备', 'danger')
        return redirect(url_for('decommissioning_list'))
    
    field = request.form.get('field')
    value = request.form.get('value', '')
    
    if not field:
        flash('请选择要编辑的字段', 'danger')
        return redirect(url_for('decommissioning_list'))
    
    try:
        for device_id in device_ids:
            device = DecommissionedDevice.query.get(int(device_id))
            if device:
                if hasattr(device, field):
                    if field == 'decommission_time':
                        if value:
                            try:
                                setattr(device, field, datetime.strptime(value, '%Y-%m-%d'))
                            except ValueError:
                                pass
                    else:
                        setattr(device, field, value)
                    device.updated_at = beijing_now()
        db.session.commit()
        flash(f'成功批量编辑 {len(device_ids)} 条记录', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'批量编辑失败：{str(e)}', 'danger')
    
    return redirect(url_for('decommissioning_list'))


@app.route('/decommissioning/batch_delete', methods=['POST'])
@login_required
@module_write_required('decommissioning')
def decommissioning_batch_delete():
    """批量删除退网设备"""
    raw_ids = request.form.get('device_ids', '')
    if ',' in raw_ids:
        device_ids = [x.strip() for x in raw_ids.split(',') if x.strip()]
    else:
        device_ids = request.form.getlist('device_ids')
    if not device_ids:
        flash('请选择要删除的设备', 'danger')
        return redirect(url_for('decommissioning_list'))
    
    try:
        for device_id in device_ids:
            device = DecommissionedDevice.query.get(int(device_id))
            if device:
                db.session.delete(device)
        db.session.commit()
        flash(f'成功批量删除 {len(device_ids)} 条记录', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'批量删除失败：{str(e)}', 'danger')
    
    return redirect(url_for('decommissioning_list'))


@app.route('/decommissioning/export')
@login_required
def decommissioning_export():
    """导出退网设备列表为Excel（流式写入，节省内存）"""
    output = io.BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '退网设备列表'
    headers = ['退网类型', '设备类型', '区县', '制式', '退网时间', '网管中网元名称（小区/基站）', '省内名称（小区/基站）',
               '厂家', '退网评估', '中台编号', '资管退网工单', '设备型号', '设备串号', '当前设备状态']
    ws.append(headers)
    for d in DecommissionedDevice.query.order_by(DecommissionedDevice.created_at.desc()).yield_per(500):
        ws.append([
            d.decommission_type or '', d.device_type or '', d.district or '', d.category or '',
            d.decommission_time.strftime('%Y-%m-%d') if d.decommission_time else '',
            d.ne_name or '', d.province_name or '', d.manufacturer or '',
            d.decommission_evaluation or '', d.platform_number or '',
            d.asset_work_order or '', d.device_model or '', d.device_serial or '', d.current_status or ''
        ])
    wb.save(output)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name=f'退网设备列表_{datetime.now().strftime("%Y%m%d")}.xlsx',
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


@app.route('/decommissioning/import', methods=['POST'])
@login_required
@module_write_required('decommissioning')
def decommissioning_import():
    """导入Excel文件添加退网设备（批量提交优化版）"""
    BATCH_SIZE = 200
    
    if 'file' not in request.files:
        flash('请选择文件', 'danger')
        return redirect(url_for('decommissioning_list'))
    
    file = request.files['file']
    if file.filename == '':
        flash('请选择文件', 'danger')
        return redirect(url_for('decommissioning_list'))
    
    if not file.filename.endswith(('.xlsx', '.xls')):
        flash('请上传Excel文件（.xlsx或.xls格式）', 'danger')
        return redirect(url_for('decommissioning_list'))
    
    try:
        df = pd.read_excel(file, dtype=str)
        success_count = 0
        error_count = 0
        batch_rows = 0
        
        for row in df.itertuples(index=False):
            try:
                decommission_time = None
                dt_val = getattr(row, '退网时间', '')
                if dt_val and str(dt_val).strip():
                    try:
                        decommission_time = datetime.strptime(str(dt_val).strip(), '%Y-%m-%d')
                    except:
                        pass
                
                new_device = DecommissionedDevice(
                    decommission_type=str(getattr(row, '退网类型', '')).strip() if pd.notna(getattr(row, '退网类型', '')) else '',
                    device_type=str(getattr(row, '设备类型', '')).strip() if pd.notna(getattr(row, '设备类型', '')) else '',
                    district=str(getattr(row, '区县', '')).strip() if pd.notna(getattr(row, '区县', '')) else '',
                    category=str(getattr(row, '制式', '')).strip() if pd.notna(getattr(row, '制式', '')) else '',
                    decommission_time=decommission_time,
                    ne_name=str(getattr(row, '网管中网元名称（小区/基站）', '')).strip() if pd.notna(getattr(row, '网管中网元名称（小区/基站）', '')) else '',
                    province_name=str(getattr(row, '省内名称（小区/基站）', '')).strip() if pd.notna(getattr(row, '省内名称（小区/基站）', '')) else '',
                    manufacturer=str(getattr(row, '厂家', '')).strip() if pd.notna(getattr(row, '厂家', '')) else '',
                    decommission_evaluation=str(getattr(row, '退网评估', '')).strip() if pd.notna(getattr(row, '退网评估', '')) else '',
                    platform_number=str(getattr(row, '中台编号', '')).strip() if pd.notna(getattr(row, '中台编号', '')) else '',
                    asset_work_order=str(getattr(row, '资管退网工单', '')).strip() if pd.notna(getattr(row, '资管退网工单', '')) else '',
                    device_model=str(getattr(row, '设备型号', '')).strip() if pd.notna(getattr(row, '设备型号', '')) else '',
                    device_serial=str(getattr(row, '设备串号', '')).strip() if pd.notna(getattr(row, '设备串号', '')) else '',
                    current_status='退网待拆-未派单'
                )
                db.session.add(new_device)
                success_count += 1
                
                batch_rows += 1
                if batch_rows >= BATCH_SIZE:
                    db.session.commit()
                    db.session.expunge_all()
                    batch_rows = 0
                    gc.collect()
            except Exception:
                error_count += 1
        
        if batch_rows > 0:
            db.session.commit()
        sync_decommission_status()
        flash(f'导入完成：成功{success_count}条，失败{error_count}条', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'导入失败：{str(e)}，请检查Excel文件格式', 'danger')
    
    return redirect(url_for('decommissioning_list'))


# ==================== 派单/代办/审核工作流 ====================

@app.route('/decommissioning/dispatch', methods=['POST'])
@login_required
@module_write_required('decommissioning')
def decommissioning_dispatch():
    """派单——将选中的退网设备派发给维护账号"""
    # 处理逗号分隔的ID字符串（批量派单时用逗号拼接）
    raw_ids = request.form.get('device_ids', '')
    if ',' in raw_ids:
        device_ids = [x.strip() for x in raw_ids.split(',') if x.strip()]
    else:
        device_ids = request.form.getlist('device_ids')
    demolition_unit = request.form.get('demolition_unit', '')
    
    if not device_ids:
        flash('请选择要派单的设备', 'danger')
        return redirect(url_for('decommissioning_list'))
    
    if not demolition_unit:
        flash('请选择拆除单位', 'danger')
        return redirect(url_for('decommissioning_list'))
    
    try:
        # 创建工单
        dispatch_time = beijing_now()
        title = f'【{demolition_unit}】退网设备拆除工单 - {dispatch_time.strftime("%Y-%m-%d %H:%M")}'
        
        work_order = WorkOrder(
            title=title,
            demolition_unit=demolition_unit,
            dispatch_time=dispatch_time,
            status='pending_maintenance',
            created_by=current_user.id,
            assigned_to_role='maintenance'
        )
        db.session.add(work_order)
        db.session.flush()
        
        # 创建工作单项
        for device_id in device_ids:
            device = DecommissionedDevice.query.get(int(device_id))
            if device:
                item = WorkOrderItem(
                    work_order_id=work_order.id,
                    decommissioned_device_id=device.id
                )
                db.session.add(item)
                # 更新设备状态
                device.current_status = f'已派单-{demolition_unit}'
                device.updated_at = beijing_now()
        
        db.session.commit()
        flash(f'派单成功！工单已派发给维护账号，共 {len(device_ids)} 条设备', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'派单失败：{str(e)}', 'danger')
    
    return redirect(url_for('decommissioning_list'))


@app.route('/decommissioning/todo')
@login_required
def decommissioning_todo():
    """代办列表——维护/仓库管理员查看待办工单"""
    role = current_user.role
    
    if role in ('maintenance', 'warehouse_admin'):
        if role == 'maintenance':
            work_orders = WorkOrder.query.filter_by(
                status='pending_maintenance', assigned_to_role='maintenance'
            ).order_by(WorkOrder.dispatch_time.desc()).all()
        else:
            work_orders = WorkOrder.query.filter_by(
                status='pending_review', assigned_to_role='warehouse_admin'
            ).order_by(WorkOrder.dispatch_time.desc()).all()
    else:
        work_orders = WorkOrder.query.order_by(WorkOrder.dispatch_time.desc()).all()
    
    return render_template('decommissioning_todo.html', work_orders=work_orders)


@app.route('/decommissioning/todo/<int:work_order_id>')
@login_required
def decommissioning_todo_detail(work_order_id):
    """代办详情——显示工单中的设备列表"""
    work_order = WorkOrder.query.get_or_404(work_order_id)
    items = work_order.items.all()
    
    return render_template('decommissioning_todo_detail.html', work_order=work_order, items=items)


@app.route('/decommissioning/todo/process', methods=['POST'])
@login_required
@module_write_required('decommissioning')
def decommissioning_todo_process():
    """维护人员处理工单——填写是否拆除/是否入库"""
    work_order_id = request.form.get('work_order_id')
    device_id = request.form.get('device_id')
    is_demolished = request.form.get('is_demolished', '')
    is_inbound = request.form.get('is_inbound', '')
    is_good = request.form.get('is_good', '')
    inbound_person = request.form.get('inbound_person', '')
    inbound_time_str = request.form.get('inbound_time', '')
    remark = request.form.get('remark', '')
    
    work_order = WorkOrder.query.get_or_404(int(work_order_id))
    device = DecommissionedDevice.query.get_or_404(int(device_id))
    
    # 查找或创建工单项
    item = WorkOrderItem.query.filter_by(
        work_order_id=work_order.id, decommissioned_device_id=device.id
    ).first()
    
    if not item:
        flash('未找到对应工单项', 'danger')
        return redirect(url_for('decommissioning_todo_detail', work_order_id=work_order.id))
    
    item.is_demolished = is_demolished
    item.is_inbound = is_inbound
    
    # 处理入库时间
    if inbound_time_str:
        try:
            item.inbound_time = datetime.strptime(inbound_time_str, '%Y-%m-%d')
        except ValueError:
            pass
    
    if is_demolished == '是' and is_inbound == '是':
        item.is_good = is_good
        item.inbound_person = inbound_person
        item.remark = remark
        device.current_status = '已派单-已拆除-已入库'
    elif is_demolished == '是' and is_inbound == '否':
        item.remark = remark
        device.current_status = f'已派单-已拆除-未入库-{remark}' if remark else '已派单-已拆除-未入库'
    elif is_demolished == '否' and is_inbound == '是':
        item.remark = remark
        device.current_status = f'已派单-未拆除-已入库-{remark}' if remark else '已派单-未拆除-已入库'
    elif is_demolished == '否' and is_inbound == '否':
        item.remark = remark
        device.current_status = f'已派单-未拆除-未入库-{remark}' if remark else '已派单-未拆除-未入库'
    
    device.updated_at = beijing_now()
    item.updated_at = beijing_now()
    
    # 检查是否所有工单项都已处理
    all_processed = True
    for wi in work_order.items.all():
        if not wi.is_demolished:
            all_processed = False
            break
    
    if all_processed:
        # 流转到仓库管理员审核
        work_order.status = 'pending_review'
        work_order.assigned_to_role = 'warehouse_admin'
        work_order.updated_at = beijing_now()
        flash('工单处理完成，已提交仓库管理员审核', 'success')
    else:
        flash('该设备处理完成', 'success')
    
    db.session.commit()
    return redirect(url_for('decommissioning_todo_detail', work_order_id=work_order.id))


@app.route('/decommissioning/todo/submit_all', methods=['POST'])
@login_required
@module_write_required('decommissioning')
def decommissioning_todo_submit_all():
    """维护人员提交全部工单项，流转到仓库管理员审核"""
    work_order_id = request.form.get('work_order_id')
    work_order = WorkOrder.query.get_or_404(int(work_order_id))
    
    all_processed = True
    for item in work_order.items.all():
        if not item.is_demolished:
            all_processed = False
            break
    
    if not all_processed:
        flash('请先处理所有设备后再提交', 'warning')
        return redirect(url_for('decommissioning_todo_detail', work_order_id=work_order.id))
    
    work_order.status = 'pending_review'
    work_order.assigned_to_role = 'warehouse_admin'
    work_order.updated_at = beijing_now()
    db.session.commit()
    
    flash('工单已提交仓库管理员审核', 'success')
    return redirect(url_for('decommissioning_todo'))


@app.route('/decommissioning/review/approve', methods=['POST'])
@login_required
@module_write_required('decommissioning')
def decommissioning_review_approve():
    """仓库管理员审核通过——归档工单"""
    work_order_id = request.form.get('work_order_id')
    if not work_order_id:
        flash('缺少工单ID', 'danger')
        return redirect(url_for('decommissioning_todo'))
    
    try:
        work_order = WorkOrder.query.get_or_404(int(work_order_id))
        
        work_order.status = 'approved'
        work_order.updated_at = beijing_now()
        
        # 归档：更新设备状态
        for item in work_order.items.all():
            device = item.decommissioned_device
            if not device:
                continue
            
            if item.is_demolished == '是' and item.is_inbound == '是':
                device.current_status = '已派单-已拆除-已入库'
            elif item.is_demolished == '是' and item.is_inbound == '否':
                device.current_status = f'已派单-已拆除-未入库-{item.remark}' if item.remark else '已派单-已拆除-未入库'
            elif item.is_demolished == '否' and item.is_inbound == '是':
                device.current_status = f'已派单-未拆除-已入库-{item.remark}' if item.remark else '已派单-未拆除-已入库'
            elif item.is_demolished == '否' and item.is_inbound == '否':
                device.current_status = f'已派单-未拆除-未入库-{item.remark}' if item.remark else '已派单-未拆除-未入库'
            device.updated_at = beijing_now()
        
        db.session.commit()
        # 同步状态（在网设备/入库设备匹配优先）
        sync_decommission_status()
        
        flash('审核通过，工单已归档', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'审核失败：{str(e)}', 'danger')
    
    return redirect(url_for('decommissioning_todo'))


@app.route('/decommissioning/todo/reject', methods=['POST'])
@login_required
@module_write_required('decommissioning')
def decommissioning_todo_reject():
    """驳回工单——退回维护人员重新处理"""
    work_order_id = request.form.get('work_order_id')
    work_order = WorkOrder.query.get_or_404(int(work_order_id))
    
    work_order.status = 'pending_maintenance'
    work_order.assigned_to_role = 'maintenance'
    work_order.updated_at = beijing_now()
    db.session.commit()
    
    flash('工单已驳回，请维护人员重新处理', 'info')
    return redirect(url_for('decommissioning_todo'))


@app.route('/decommissioning/todo/delete/<int:work_order_id>')
@login_required
@module_write_required('decommissioning')
def decommissioning_todo_delete(work_order_id):
    """删除工单"""
    work_order = WorkOrder.query.get_or_404(work_order_id)
    try:
        db.session.delete(work_order)
        db.session.commit()
        flash('工单已删除', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'删除失败：{str(e)}', 'danger')
    return redirect(url_for('decommissioning_todo'))


@app.context_processor
def inject_todo_count():
    """注入代办工单数量到所有模板"""
    if current_user.is_authenticated:
        role = current_user.role
        if role == 'maintenance':
            count = WorkOrder.query.filter_by(status='pending_maintenance', assigned_to_role='maintenance').count()
        elif role == 'warehouse_admin':
            count = WorkOrder.query.filter_by(status='pending_review', assigned_to_role='warehouse_admin').count()
        else:
            count = WorkOrder.query.filter(WorkOrder.status.in_(['pending_maintenance', 'pending_review'])).count()
        return {'todo_count': count}
    return {'todo_count': 0}


# ==================== 透视图模块 ====================

@app.route('/perspective')
@login_required
def perspective_index():
    """透视图主页——聚合入库/出库/退网/在网设备数据"""
    DEVICE_TYPES = ['主控板', '基带板', 'AAU', 'PRRU', 'RRU']
    
    # ========== 1. 入库设备透视表 ==========
    all_inbound = WarehouseInboundDevice.query.all()
    
    def build_pivot(records, mode_filter, common_manufacturers, device_type_attr='board_type'):
        """构建透视表：行=设备类型，列=厂家（统一列），值=计数"""
        filtered = [r for r in records if getattr(r, 'device_type', '') == mode_filter]
        pivot = {}
        for dt in DEVICE_TYPES:
            row = {}
            for mfr in common_manufacturers:
                row[mfr] = sum(1 for r in filtered if getattr(r, device_type_attr) == dt and r.manufacturer == mfr)
            row['_total'] = sum(row.values())
            pivot[dt] = row
        col_totals = {}
        for mfr in common_manufacturers:
            col_totals[mfr] = sum(pivot[dt][mfr] for dt in DEVICE_TYPES)
        col_totals['_total'] = sum(col_totals.values())
        return {'manufacturers': common_manufacturers, 'pivot': pivot, 'col_totals': col_totals, 'count': len(filtered)}
    
    # 入库设备：取4G+5G的厂家并集，保证两张表列对齐
    inbound_manufacturers = sorted(set(r.manufacturer for r in all_inbound))
    inbound_4g = build_pivot(all_inbound, '4G', inbound_manufacturers)
    inbound_5g = build_pivot(all_inbound, '5G', inbound_manufacturers)
    
    # ========== 2. 出库调拨透视表 ==========
    all_outbound = WarehouseOutboundDevice.query.all()
    # 每位项目经理的总出库数量
    pm_total = {}
    for d in all_outbound:
        pm = d.project_manager or '未知'
        pm_total[pm] = pm_total.get(pm, 0) + 1
    # 未调拨数量
    pm_counts = {}
    for d in all_outbound:
        if d.transfer_status == '未调拨':
            pm = d.project_manager or '未知'
            pm_counts[pm] = pm_counts.get(pm, 0) + 1
    # 按未调拨数量降序排列，附带总出库数量
    outbound_pm_list = []
    for pm in sorted(pm_total.keys(), key=lambda x: pm_counts.get(x, 0), reverse=True):
        cnt = pm_counts.get(pm, 0)
        total = pm_total.get(pm, 0)
        outbound_pm_list.append((pm, cnt, total))
    outbound_total = sum(v for v in pm_counts.values())
    
    # ========== 3. 退网设备扇形图 ==========
    # 扇形图1：退网待拆未派单，按区域计数
    pending_undispatched = DecommissionedDevice.query.filter(
        DecommissionedDevice.current_status == '退网待拆-未派单'
    ).all()
    district_counts_1 = {}
    for d in pending_undispatched:
        dist = d.district or '未知'
        district_counts_1[dist] = district_counts_1.get(dist, 0) + 1
    
    # 扇形图2：已派单待处理，按区域计数
    dispatched_statuses = [
        '已派单-中时讯-天宁', '已派单-中时讯-钟楼', '已派单-中时讯-经开',
        '已派单-南京嘉环-新北', '已派单-南京嘉环-金坛',
        '已派单-浙江和勤-武进', '已派单-浙江和勤-溧阳',
        '已派单-零星'
    ]
    dispatched_pending = DecommissionedDevice.query.filter(
        DecommissionedDevice.current_status.in_(dispatched_statuses)
    ).all()
    district_counts_2 = {}
    for d in dispatched_pending:
        dist = d.district or '未知'
        district_counts_2[dist] = district_counts_2.get(dist, 0) + 1
    
    # ========== 4. 在网设备透视表 ==========
    all_online = OnlineDevice.query.all()
    
    def build_online_pivot(records, mode_filter, common_manufacturers):
        """构建在网设备透视表"""
        filtered = [r for r in records if r.network_mode == mode_filter]
        pivot = {}
        for dt in DEVICE_TYPES:
            row = {}
            for mfr in common_manufacturers:
                row[mfr] = sum(1 for r in filtered if r.device_type == dt and r.manufacturer == mfr)
            row['_total'] = sum(row.values())
            pivot[dt] = row
        col_totals = {}
        for mfr in common_manufacturers:
            col_totals[mfr] = sum(pivot[dt][mfr] for dt in DEVICE_TYPES)
        col_totals['_total'] = sum(col_totals.values())
        return {'manufacturers': common_manufacturers, 'pivot': pivot, 'col_totals': col_totals, 'count': len(filtered)}
    
    # 在网设备：取4G+5G的厂家并集，保证两张表列对齐
    online_manufacturers = sorted(set(r.manufacturer for r in all_online))
    online_4g = build_online_pivot(all_online, '4G', online_manufacturers)
    online_5g = build_online_pivot(all_online, '5G', online_manufacturers)
    
    return render_template('perspective.html',
        DEVICE_TYPES=DEVICE_TYPES,
        inbound_4g=inbound_4g, inbound_5g=inbound_5g,
        outbound_pm_list=outbound_pm_list, outbound_total=outbound_total,
        district_counts_1=district_counts_1, district_counts_2=district_counts_2,
        dispatched_count=len(dispatched_pending),
        online_4g=online_4g, online_5g=online_5g)


if __name__ == '__main__':
    init_db()
    app.run(debug=True, host='0.0.0.0', port=5000)