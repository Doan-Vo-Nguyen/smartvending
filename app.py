from flask import Flask, render_template, request, jsonify, Response, send_from_directory
from flask_sqlalchemy import SQLAlchemy
import os
from urllib.parse import urlencode, quote_plus
import json
import re
import traceback
from datetime import datetime, timedelta, timezone
import threading
import time
import csv
import io
from queue import Queue
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from werkzeug.utils import secure_filename
import logging
from logging.handlers import RotatingFileHandler
import shutil
from robot_control import vend_product

app = Flask(__name__)

# SQLite database
basedir = os.path.abspath(os.path.dirname(__file__))
app.config['SQLALCHEMY_DATABASE_URI'] = os.environ.get(
    'DATABASE_URL',
    f'sqlite:///{os.path.join(basedir, "smartvending.db")}'
)
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

db = SQLAlchemy(app)

order_queue = Queue()
queue_lock = threading.Lock()

def process_order_queue():
    while True:
        order_id = None
        try:
            order_id = order_queue.get()
            if order_id is None:
                break
                        
            with app.app_context():
                order = Order.query.filter_by(order_id=order_id).first()
                if not order:
                    log_error("process_order_queue", Exception(f"Order {order_id} not found"), {"order_id": order_id})
                    continue
                
                if order.status != "PAID":
                    continue
                
                try:
                    order_items = OrderItem.query.filter_by(order_id=order.id).all()
                    if order_items:
                        total_items = sum(item.quantity for item in order_items)
                        
                        total_quantity = 0
                        for order_item in order_items:
                            total_quantity += order_item.quantity
                        
                        current_count = 0
                        item_index = 0
                        for order_item in order_items:
                            item_index += 1
                            
                            product = Product.query.filter_by(code=order_item.item_code).first()
                            if product:
                                product.stock = max(0, product.stock - order_item.quantity)
                                if product.stock <= 0:
                                    product.is_active = False
                                db.session.commit()
                            else:
                                log_error("process_order_queue - product not found", Exception(f"Product {order_item.item_code} not found"), {"item_code": order_item.item_code})
                            
                            for qty_index in range(order_item.quantity):
                                current_count += 1
                                is_last_item = (current_count == total_quantity)
                                
                                try:
                                    vend_drink(order_item.item_code, return_home=is_last_item)
                                    
                                    if qty_index < order_item.quantity - 1:
                                        time.sleep(2)
                                except Exception as e:
                                    log_error(f"process_order_queue - vend_drink failed for {order_item.item_code}", e, {
                                        "order_id": order_id,
                                        "item_code": order_item.item_code,
                                        "quantity_index": qty_index + 1
                                    })
                            
                            if item_index < len(order_items):
                                time.sleep(1)
                        
                    else:
                        product = Product.query.filter_by(code=order.item_code).first()
                        if product:
                            product.stock = max(0, product.stock - 1)
                            if product.stock <= 0:
                                product.is_active = False
                            db.session.commit()
                        vend_drink(order.item_code)
                    
                    order.status = "DONE"
                    order.done_at = datetime.now(timezone.utc)
                    db.session.commit()
                    
                except Exception as robot_error:
                    db.session.rollback()
                    log_error("process_order_queue - robot error", robot_error, {"order_id": order_id})
                    try:
                        order.status = "ROBOT_ERROR"
                        order.robot_error = str(robot_error)
                        db.session.commit()
                    except Exception as e:
                        db.session.rollback()
                        log_error("process_order_queue - save ROBOT_ERROR", e, {"order_id": order_id})
            
        except Exception as e:
            log_error("process_order_queue", e, {"order_id": order_id})
            time.sleep(1)
        finally:
            if order_id is not None:
                order_queue.task_done()

order_worker_thread = None

def start_order_worker():
    global order_worker_thread
    if order_worker_thread is None or not order_worker_thread.is_alive():
        order_worker_thread = threading.Thread(target=process_order_queue, daemon=True)
        order_worker_thread.start()


logs_dir = os.path.join(basedir, 'logs')
os.makedirs(logs_dir, exist_ok=True)

class SafeStreamHandler(logging.StreamHandler):
    def emit(self, record):
        try:
            msg = self.format(record)
            stream = self.stream
            try:
                stream.write(msg + self.terminator)
                self.flush()
            except UnicodeEncodeError:
                if hasattr(stream, 'buffer'):
                    try:
                        stream.buffer.write(msg.encode('utf-8', errors='replace'))
                        stream.buffer.write(self.terminator.encode('utf-8'))
                        stream.buffer.flush()
                    except Exception:
                        safe_msg = msg.encode('ascii', errors='replace').decode('ascii')
                        stream.write(safe_msg + self.terminator)
                        self.flush()
                else:
                    safe_msg = msg.encode('ascii', errors='replace').decode('ascii')
                    stream.write(safe_msg + self.terminator)
                    self.flush()
        except Exception:
            self.handleError(record)

log_file = os.path.join(logs_dir, 'app.log')
file_handler = RotatingFileHandler(log_file, maxBytes=10*1024*1024, backupCount=5, encoding='utf-8')
file_handler.setLevel(logging.INFO)
file_handler.setFormatter(logging.Formatter(
    '%(asctime)s [%(levelname)s] %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'
))

console_handler = SafeStreamHandler()
console_handler.setLevel(logging.INFO)
console_handler.setFormatter(logging.Formatter(
    '%(asctime)s [%(levelname)s] %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'
))

app.logger.addHandler(file_handler)
app.logger.addHandler(console_handler)
app.logger.setLevel(logging.INFO)

for handler in app.logger.handlers[:]:
    if isinstance(handler, logging.StreamHandler) and not isinstance(handler, SafeStreamHandler):
        app.logger.removeHandler(handler)

SEPAY_VA = os.environ.get("SEPAY_VA", "96247245T")  
SEPAY_BANK = "BIDV"
SEPAY_TEMPLATE = "compact"

SEPAY_QR_BASE = "https://qr.sepay.vn/img"


class Product(db.Model):
    __tablename__ = 'products'

    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    code = db.Column(db.String(50), unique=True, nullable=False, index=True)
    name_vi = db.Column(db.String(200), nullable=False)
    name_en = db.Column(db.String(200), nullable=False)
    price = db.Column(db.Integer, nullable=False)
    volume = db.Column(db.String(50), nullable=True)  # 350m, 250m
    image_path = db.Column(db.String(500), nullable=True)
    stock = db.Column(db.Integer, default=999, nullable=False)  # Số lượng tồn kho
    is_active = db.Column(db.Boolean, default=True, nullable=False, index=True)
    display_order = db.Column(db.Integer, default=0, nullable=False)  # Thứ tự hiển thị
    
    created_at = db.Column(db.DateTime, nullable=False, default=lambda: datetime.now(timezone.utc))
    updated_at = db.Column(db.DateTime, nullable=False, default=lambda: datetime.now(timezone.utc), onupdate=lambda: datetime.now(timezone.utc))

    def to_dict(self):
        return {
            "code": self.code,
            "name_vi": self.name_vi,
            "name_en": self.name_en,
            "price": self.price,
            "volume": self.volume,
            "image_path": self.image_path,
            "stock": self.stock,
            "is_active": self.is_active,
            "display_order": self.display_order,
        }


class Order(db.Model):
    __tablename__ = 'orders'

    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    order_id = db.Column(db.String(20), unique=True, nullable=False, index=True)
    item_code = db.Column(db.String(50), nullable=False)
    item_name = db.Column(db.String(200), nullable=True)
    amount = db.Column(db.Integer, nullable=False)
    status = db.Column(db.String(50), nullable=False, default='PENDING_PAYMENT', index=True)
    pay_url = db.Column(db.Text, nullable=True)
    qr_base = db.Column(db.String(500), nullable=True)
    add_info = db.Column(db.String(200), nullable=False, index=True)
    
    # Payment tracking
    paid_amount = db.Column(db.Integer, nullable=True)
    paid_at = db.Column(db.DateTime, nullable=True)
    done_at = db.Column(db.DateTime, nullable=True)
    mismatch_at = db.Column(db.DateTime, nullable=True)
    
    # Error tracking
    robot_error = db.Column(db.Text, nullable=True)
    
    # Timestamps
    created_at = db.Column(db.DateTime, nullable=False, default=lambda: datetime.now(timezone.utc), index=True)
    updated_at = db.Column(db.DateTime, nullable=False, default=lambda: datetime.now(timezone.utc), onupdate=lambda: datetime.now(timezone.utc))
    
    items = db.relationship('OrderItem', backref='order', lazy=True, cascade='all, delete-orphan')

    def to_dict(self, include_items=True):
        result = {
            "order_id": self.order_id,
            "item_code": self.item_code,
            "item_name": self.item_name,
            "amount": self.amount,
            "status": self.status,
            "pay_url": self.pay_url,
            "qr_base": self.qr_base,
            "add_info": self.add_info,
            "paid_amount": self.paid_amount,
            "paid_at": self.paid_at.isoformat() if self.paid_at else None,
            "done_at": self.done_at.isoformat() if self.done_at else None,
            "mismatch_at": self.mismatch_at.isoformat() if self.mismatch_at else None,
            "robot_error": self.robot_error,
            "created_at": self.created_at.isoformat() if self.created_at else None,
            "updated_at": self.updated_at.isoformat() if self.updated_at else None,
        }
        if include_items and self.items:
            result["items"] = [item.to_dict() for item in self.items]
        return result


class OrderItem(db.Model):
    __tablename__ = 'order_items'

    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    order_id = db.Column(db.Integer, db.ForeignKey('orders.id'), nullable=False, index=True)
    
    item_code = db.Column(db.String(50), nullable=False, index=True)
    item_name_vi = db.Column(db.String(200), nullable=True)
    item_name_en = db.Column(db.String(200), nullable=True)
    price = db.Column(db.Integer, nullable=False)
    quantity = db.Column(db.Integer, nullable=False, default=1)
    subtotal = db.Column(db.Integer, nullable=False)  # price * quantity
    
    created_at = db.Column(db.DateTime, nullable=False, default=lambda: datetime.now(timezone.utc))

    def to_dict(self):
        return {
            "item_code": self.item_code,
            "item_name_vi": self.item_name_vi,
            "item_name_en": self.item_name_en,
            "price": self.price,
            "quantity": self.quantity,
            "subtotal": self.subtotal,
        }


class ProductPosition(db.Model):
    __tablename__ = 'product_positions'

    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    product_code = db.Column(db.String(50), unique=True, nullable=False, index=True)
    
    joint_pos = db.Column(db.String(500), nullable=True)
    desc_pos = db.Column(db.String(500), nullable=True)
    
    created_at = db.Column(db.DateTime, nullable=False, default=lambda: datetime.now(timezone.utc))
    updated_at = db.Column(db.DateTime, nullable=False, default=lambda: datetime.now(timezone.utc), onupdate=lambda: datetime.now(timezone.utc))

    def to_dict(self):
        import json
        return {
            "product_code": self.product_code,
            "joint_pos": json.loads(self.joint_pos) if self.joint_pos else None,
            "desc_pos": json.loads(self.desc_pos) if self.desc_pos else None,
            "created_at": self.created_at.isoformat() if self.created_at else None,
            "updated_at": self.updated_at.isoformat() if self.updated_at else None,
        }

def init_database():
    try:
        with app.app_context():
            db.create_all()
    except Exception as e:
        log_error("init_database", e)
        raise


def get_next_order_number() -> int:
    try:
        last_order = db.session.query(Order).order_by(Order.id.desc()).first()
        if last_order:
            match = re.search(r'ORD_(\d+)', last_order.order_id)
            if match:
                return int(match.group(1)) + 1
        return 1
    except Exception as e:
        log_error("get_next_order_number", e)
        count = db.session.query(Order).count()
        return count + 1

def log_error(context: str, error: Exception, details: dict = None):
    error_msg = f"[ERROR] {context}: {str(error)}"
    print(error_msg)
    app.logger.error(error_msg)
    
    if details:
        details_str = json.dumps(details, ensure_ascii=False, indent=2)
        print(f"[ERROR DETAILS] {details_str}")
        app.logger.error(f"[ERROR DETAILS] {details_str}")
    
    traceback_str = traceback.format_exc()
    print(f"[ERROR TRACEBACK]\n{traceback_str}")
    app.logger.error(f"[ERROR TRACEBACK]\n{traceback_str}")

def log_info(message: str, details: dict = None):
    print(f"[INFO] {message}")
    app.logger.info(message)
    if details:
        details_str = json.dumps(details, ensure_ascii=False, indent=2)
        app.logger.info(f"[INFO DETAILS] {details_str}")


def vend_drink(item_code: str, return_home: bool = True): #hàm gọi rb
    try:
        success = vend_product(item_code, return_home=return_home, app_instance=app)
        if success:
            log_info(f"Hoàn thành lấy đồ uống: {item_code}")
        else:
            log_info(f"Lỗi khi lấy đồ uống: {item_code}")
    except Exception as e:
        log_error("vend_drink", e, {"item_code": item_code})
        raise


def cancel_order_timeout(order_id: str, timeout_seconds: int = 120):
    try:
        with app.app_context():
            order = Order.query.filter_by(order_id=order_id).first()
            if order and order.status == "PENDING_PAYMENT":
                order.status = "TIMEOUT"
                db.session.commit()
                log_info(f"Order {order_id} đã bị cancel do timeout ({timeout_seconds}s)")
    except Exception as e:
        log_error("cancel_order_timeout", e, {"order_id": order_id})


def schedule_order_timeout(order_id: str, seconds: int = 120):
    def timeout_task():
        time.sleep(seconds)
        cancel_order_timeout(order_id, seconds)
    
    thread = threading.Thread(target=timeout_task, daemon=True)
    thread.start()


@app.route("/favicon.ico")
def favicon():
    return send_from_directory(os.path.join(basedir, 'static', 'img'), 'favicon_fwd.ico', mimetype='image/vnd.microsoft.icon')

@app.route("/")
def index():
    try:
        return render_template("index.html")
    except Exception as e:
        log_error("index", e)
        return jsonify({"error": "Lỗi tải trang chủ"}), 500


@app.route("/api/create_order", methods=["POST"])
def create_order():
    try:
        if not request.is_json:
            return jsonify({"error": "Request phải là JSON"}), 400

        data = request.get_json(force=True) or {}
        cart_items = data.get("cart_items", [])
        price_raw = data.get("price")

        if not cart_items or len(cart_items) == 0:
            return jsonify({"error": "cart_items không được rỗng"}), 400

        if price_raw is None:
            return jsonify({"error": "price là bắt buộc"}), 400

        try:
            price = int(price_raw)
        except (ValueError, TypeError):
            return jsonify({"error": "price phải là số nguyên hợp lệ"}), 400

        if price <= 0:
            return jsonify({"error": "price phải lớn hơn 0"}), 400

        if price > 100000000:
            return jsonify({"error": "price quá lớn (tối đa 100,000,000₫)"}), 400

        total_calculated = 0
        validated_items = []
        for item in cart_items:
            item_code = item.get("code")
            if not item_code:
                return jsonify({"error": "item_code trong cart_items là bắt buộc"}), 400
            
            if not re.match(r'^[A-Z0-9_]+$', item_code.upper()):
                return jsonify({"error": f"item_code không hợp lệ: {item_code}"}), 400

            product = Product.query.filter_by(code=item_code.upper(), is_active=True).first()
            if not product:
                return jsonify({"error": f"Sản phẩm {item_code} không tồn tại hoặc đã bị vô hiệu hóa"}), 400
            
            if product.stock <= 0:
                return jsonify({"error": f"Sản phẩm {product.name_vi} đã hết hàng"}), 400

            item_price = int(item.get("price", 0))
            quantity = int(item.get("qty", 1))
            
            if item_price <= 0:
                return jsonify({"error": f"price phải > 0 cho item: {item_code}"}), 400
            if quantity <= 0:
                return jsonify({"error": f"quantity phải > 0 cho item: {item_code}"}), 400
            
            if quantity > product.stock:
                return jsonify({
                    "error": f"Số lượng yêu cầu ({quantity}) vượt quá tồn kho ({product.stock}) cho sản phẩm {product.name_vi}"
                }), 400

            subtotal = item_price * quantity
            total_calculated += subtotal

            validated_items.append({
                "code": item_code.upper(),
                "name_vi": item.get("nameVi", ""),
                "name_en": item.get("nameEn", ""),
                "price": item_price,
                "quantity": quantity,
                "subtotal": subtotal,
            })

        if abs(total_calculated - price) > 0:
            return jsonify({
                "error": f"Số tiền không khớp. Calculated: {total_calculated}, Provided: {price}"
            }), 400

        order_number = get_next_order_number()
        order_id = f"ORD_{order_number:06d}"

        first_item_code = validated_items[0]["code"]
        item_name = validated_items[0]["name_vi"] if validated_items[0]["name_vi"] else first_item_code

        add_info = f"{order_id}-{first_item_code}"

        # Generate QR URL
        try:
            base_qr_url = f"https://qr.sepay.vn/img?acc={SEPAY_VA}&bank={SEPAY_BANK}"
            pay_url = (
                f"{base_qr_url}"
                f"&amount={price}"
                f"&des={quote_plus(add_info)}"
                f"&template={SEPAY_TEMPLATE}"
            )
        except Exception as e:
            log_error("create_order - generate QR URL", e, {"add_info": add_info, "price": price})
            return jsonify({"error": "Lỗi tạo QR code"}), 500

        try:
            new_order = Order(
                order_id=order_id,
                item_code=first_item_code,  
                item_name=item_name,
                amount=price,
                status="PENDING_PAYMENT",
                pay_url=pay_url,
                qr_base=base_qr_url,
                add_info=add_info,
            )
            db.session.add(new_order)
            db.session.flush()

            for item in validated_items:
                order_item = OrderItem(
                    order_id=new_order.id,
                    item_code=item["code"],
                    item_name_vi=item["name_vi"],
                    item_name_en=item["name_en"],
                    price=item["price"],
                    quantity=item["quantity"],
                    subtotal=item["subtotal"],
                )
                db.session.add(order_item)

            db.session.commit()
            
            items_summary = ", ".join([f"{i['code']} x{i['quantity']}" for i in validated_items])
            log_info(f"Tạo order mới: {order_id} - {items_summary} - {price}₫", {
                "order_id": order_id,
                "items": items_summary,
                "price": price
            })
            
            schedule_order_timeout(order_id, 120)
            
        except Exception as e:
            db.session.rollback()
            log_error("create_order - save to database", e, {"order_id": order_id})
            return jsonify({"error": "Lỗi lưu order vào database"}), 500

        return jsonify({
            "order_id": order_id,
            "pay_url": pay_url,
            "status": "PENDING_PAYMENT",
        })

    except Exception as e:
        log_error("create_order", e, {"request_data": str(request.get_json())})
        return jsonify({"error": "Lỗi server khi tạo order"}), 500


@app.route("/api/orders/<order_id>", methods=["GET"])
def get_order(order_id):
    try:
        if not order_id or not re.match(r'^ORD_\d{6}$', order_id):
            return jsonify({"error": "Order ID không hợp lệ"}), 400

        order = Order.query.filter_by(order_id=order_id).first()
        if not order:
            return jsonify({"error": "Order không tồn tại"}), 404

        return jsonify(order.to_dict())

    except Exception as e:
        log_error("get_order", e, {"order_id": order_id})
        return jsonify({"error": "Lỗi server khi lấy thông tin order"}), 500


@app.route("/api/products", methods=["GET"])
def get_products():
    try:
        products = Product.query.filter_by(is_active=True).order_by(Product.display_order, Product.id).all()
        return jsonify([p.to_dict() for p in products])
    except Exception as e:
        log_error("get_products", e)
        return jsonify({"error": "Lỗi server khi lấy danh sách sản phẩm"}), 500


@app.route("/api/products/<product_code>", methods=["GET"])
def get_product(product_code):
    try:
        product = Product.query.filter_by(code=product_code.upper()).first()
        if not product:
            return jsonify({"error": "Sản phẩm không tồn tại"}), 404
        return jsonify(product.to_dict())
    except Exception as e:
        log_error("get_product", e, {"product_code": product_code})
        return jsonify({"error": "Lỗi server khi lấy thông tin sản phẩm"}), 500


def find_order_by_description(description: str) -> tuple:
    if not description:
        return None, 0

    normalized_desc = re.sub(r'[^A-Z0-9_]', '', description.upper())
    
    best_match = None
    best_score = 0

    order_id_pattern_with_underscore = r'ORD_\d{6}'
    order_id_pattern_no_underscore = r'ORD\d{6}'
    
    order_id_match = re.search(order_id_pattern_with_underscore, description.upper())
    if order_id_match:
        found_order_id = order_id_match.group()
        order = Order.query.filter_by(order_id=found_order_id).first()
        if order:
            score = 100
            best_match = order
            best_score = score
            print(f"[MATCH] Exact order_id match: {found_order_id} (score={score})")
            return best_match, best_score
    
    order_id_match = re.search(order_id_pattern_no_underscore, description.upper())
    if order_id_match:
        found_order_id_raw = order_id_match.group()
        if len(found_order_id_raw) >= 9 and found_order_id_raw.startswith('ORD'):
            number_part = found_order_id_raw[3:]
            if number_part.isdigit() and len(number_part) == 6:
                found_order_id = f"ORD_{number_part}"
                order = Order.query.filter_by(order_id=found_order_id).first()
                if order:
                    score = 100
                    best_match = order
                    best_score = score
                    print(f"[MATCH] Exact order_id match (converted): {found_order_id_raw} -> {found_order_id} (score={score})")
                    return best_match, best_score

    pending_orders = Order.query.filter_by(status='PENDING_PAYMENT').all()
    all_orders = pending_orders if pending_orders else Order.query.all()

    for order in all_orders:
        order_id = order.order_id
        add_info = order.add_info or ""
        item_code = order.item_code or ""

        normalized_add_info = re.sub(r'[^A-Z0-9_]', '', add_info.upper())
        normalized_item_code = re.sub(r'[^A-Z0-9_]', '', item_code.upper())
        normalized_order_id = re.sub(r'[^A-Z0-9_]', '', order_id.upper())

        score = 0

        if normalized_add_info and normalized_add_info in normalized_desc:
            score = 80
            if score > best_score:
                best_match = order
                best_score = score
                print(f"[MATCH] Full add_info match: {order_id} (score={score})")

        elif normalized_order_id in normalized_desc and normalized_item_code in normalized_desc:
            score = 60
            if score > best_score:
                best_match = order
                best_score = score
                print(f"[MATCH] Partial match (order_id + item_code): {order_id} (score={score})")

        elif normalized_order_id in normalized_desc:
            score = 40
            if score > best_score:
                best_match = order
                best_score = score
                print(f"[MATCH] Order_id only match: {order_id} (score={score})")

    return best_match, best_score


@app.route("/api/sepay/webhook", methods=["POST"])
def sepay_webhook():
    try:
        if not request.is_json:
            return jsonify({"error": "Request phải là JSON"}), 400

        data = request.get_json(force=True) or {}
        log_info("Nhận POST từ SePay", {"data": data})

        # 1) Extract và validate thông tin từ webhook
        amount_raw = data.get("transferAmount") or data.get("amount") or data.get("transfer_amount")
        description = (data.get("description") or data.get("content") or data.get("note") or "").strip()

        # Validate amount
        if amount_raw is None:
            log_info("SePay webhook: Thiếu amount trong payload")
            return jsonify({"error": "Thiếu amount trong payload"}), 400

        try:
            amount = int(amount_raw)
        except (ValueError, TypeError):
            log_info(f"SePay webhook: Amount không hợp lệ: {amount_raw}")
            return jsonify({"error": "Amount không hợp lệ"}), 400

        if amount <= 0:
            log_info(f"SePay webhook: Amount phải > 0: {amount}")
            return jsonify({"error": "Amount phải lớn hơn 0"}), 400

        # Validate description
        if not description:
            log_info("SePay webhook: Thiếu description trong payload")
            return jsonify({"error": "Thiếu description trong payload"}), 400

        # 2) Tìm order bằng matching
        matched_order, match_score = find_order_by_description(description)

        if not matched_order:
            log_info(f"SePay webhook: Không tìm thấy order khớp. Description: {description}")
            order_count = Order.query.count()
            log_info(f"SePay DEBUG: Số orders hiện tại: {order_count}")
            if order_count > 0:
                recent_orders = Order.query.order_by(Order.id.desc()).limit(5).all()
                orders_info = [f"{o.order_id}: {o.add_info}" for o in recent_orders]
                log_info("SePay DEBUG: Danh sách 5 orders gần nhất", {"orders": orders_info})
            return jsonify({"error": "Không tìm thấy order khớp với description"}), 404

        order_id = matched_order.order_id
        expected_amount = matched_order.amount

        log_info(f"SePay webhook: Tìm thấy order: {order_id} (match_score={match_score})")

        # 3) Kiểm tra số tiền
        if amount != expected_amount:
            log_info(f"Order {order_id}: SAI SỐ TIỀN! expected={expected_amount}₫, actual={amount}₫")
            try:
                matched_order.status = "AMOUNT_MISMATCH"
                matched_order.paid_amount = amount
                matched_order.mismatch_at = datetime.now(timezone.utc)
                db.session.commit()
            except Exception as e:
                db.session.rollback()
                log_error("sepay_webhook - update AMOUNT_MISMATCH", e, {"order_id": order_id})
            
            return jsonify({
                "message": "AMOUNT_MISMATCH",
                "order": matched_order.to_dict(),
                "expected": expected_amount,
                "received": amount
            }), 200

        # 4) Xử lý thanh toán thành công -> đưa vào queue
        if matched_order.status == "PENDING_PAYMENT":
            try:
                matched_order.status = "PAID"
                matched_order.paid_at = datetime.now(timezone.utc)
                matched_order.paid_amount = amount
                db.session.commit()
                log_info(f"Order {order_id}: Đã nhận thanh toán, đưa vào queue xử lý...")

                order_queue.put(order_id)
                log_info(f"Order {order_id}: Đã thêm vào queue (queue size: {order_queue.qsize()})")

            except Exception as e:
                db.session.rollback()
                log_error("sepay_webhook - update to PAID", e, {"order_id": order_id})
                return jsonify({"error": "Lỗi cập nhật trạng thái order"}), 500

        elif matched_order.status in ["PAID", "DONE"]:
            log_info(f"Order {order_id}: Trạng thái hiện tại: {matched_order.status} (đã xử lý rồi, bỏ qua)")
            return jsonify({
                "message": "ALREADY_PROCESSED",
                "order": matched_order.to_dict()
            }), 200

        else:
            log_info(f"Order {order_id}: Trạng thái không hợp lệ: {matched_order.status}")
            return jsonify({
                "message": "INVALID_STATUS",
                "order": matched_order.to_dict()
            }), 200

        # Return success nếu đã xử lý thành công (status PENDING_PAYMENT -> DONE)
        return jsonify({"message": "OK", "order": matched_order.to_dict()})

    except ValueError as ve:
        log_error("sepay_webhook - validation error", ve, {"data": str(data)})
        return jsonify({"error": f"Lỗi validate dữ liệu: {str(ve)}"}), 400

    except Exception as e:
        log_error("sepay_webhook", e, {"data": str(data)})
        return jsonify({
            "error": "Lỗi xử lý webhook",
            "message": "Đã ghi nhận lỗi, vui lòng kiểm tra logs"
        }), 200
#----------------------------------------------------------------------------------------------------------------------------------
# ADMIN WEB
@app.route("/api/stats", methods=["GET"])
def get_stats():
    try:
        today_start = datetime.now(timezone.utc).replace(hour=0, minute=0, second=0, microsecond=0)
        today_end = today_start + timedelta(days=1)
        
        total_revenue = db.session.query(db.func.sum(Order.amount)).filter(
            Order.status == "DONE",
            Order.done_at >= today_start,
            Order.done_at < today_end
        ).scalar() or 0
        
        successful_orders = Order.query.filter(
            Order.status == "DONE",
            Order.done_at >= today_start,
            Order.done_at < today_end
        ).count()
        
        timeout_orders = Order.query.filter(
            Order.status == "TIMEOUT",
            Order.created_at >= today_start,
            Order.created_at < today_end
        ).count()
        
        total_orders_today = Order.query.filter(
            Order.created_at >= today_start,
            Order.created_at < today_end
        ).count()
        
        week_start = today_start - timedelta(days=7)
        week_revenue = db.session.query(db.func.sum(Order.amount)).filter(
            Order.status == "DONE",
            Order.done_at >= week_start,
            Order.done_at < today_end
        ).scalar() or 0
        week_orders = Order.query.filter(
            Order.status == "DONE",
            Order.done_at >= week_start,
            Order.done_at < today_end
        ).count()
        
        month_start = today_start - timedelta(days=30)
        month_revenue = db.session.query(db.func.sum(Order.amount)).filter(
            Order.status == "DONE",
            Order.done_at >= month_start,
            Order.done_at < today_end
        ).scalar() or 0
        month_orders = Order.query.filter(
            Order.status == "DONE",
            Order.done_at >= month_start,
            Order.done_at < today_end
        ).count()
        
        top_products = db.session.query(
            OrderItem.item_code,
            OrderItem.item_name_vi,
            db.func.sum(OrderItem.quantity).label('total_qty'),
            db.func.sum(OrderItem.subtotal).label('total_revenue')
        ).join(Order).filter(
            Order.status == "DONE",
            Order.done_at >= week_start,
            Order.done_at < today_end
        ).group_by(
            OrderItem.item_code,
            OrderItem.item_name_vi
        ).order_by(
            db.func.sum(OrderItem.quantity).desc()
        ).limit(10).all()
        
        top_products_list = [{
            "code": p.item_code,
            "name": p.item_name_vi,
            "quantity": p.total_qty,
            "revenue": p.total_revenue
        } for p in top_products]
        
        return jsonify({
            "today": {
                "revenue": total_revenue,
                "successful_orders": successful_orders,
                "timeout_orders": timeout_orders,
                "total_orders": total_orders_today
            },
            "week": {
                "revenue": week_revenue,
                "orders": week_orders
            },
            "month": {
                "revenue": month_revenue,
                "orders": month_orders
            },
            "top_products": top_products_list
        })
    except Exception as e:
        log_error("get_stats", e)
        return jsonify({"error": "Lỗi server khi lấy thống kê"}), 500


@app.route("/admin", methods=["GET"])
def admin_page():
    return render_template("admin.html")


@app.route("/api/admin/products", methods=["GET"])
def admin_get_products():
    try:
        products = Product.query.order_by(Product.display_order, Product.id).all()
        return jsonify([p.to_dict() for p in products])
    except Exception as e:
        log_error("admin_get_products", e)
        return jsonify({"error": "Lỗi server"}), 500


@app.route("/api/admin/products", methods=["POST"])
def admin_create_product():
    try:
        if not request.is_json:
            return jsonify({"error": "Request phải là JSON"}), 400
        
        data = request.get_json()
        
        code = data.get("code", "").upper().strip()
        if not code:
            return jsonify({"error": "Mã sản phẩm (code) là bắt buộc"}), 400
        
        existing = Product.query.filter_by(code=code).first()
        if existing:
            return jsonify({"error": f"Mã sản phẩm {code} đã tồn tại"}), 400
        
        if not re.match(r'^[A-Z0-9_]+$', code):
            return jsonify({"error": "Mã sản phẩm chỉ được chứa chữ cái in hoa, số và dấu gạch dưới"}), 400
        
        name_vi = data.get("name_vi", "").strip()
        name_en = data.get("name_en", "").strip()
        if not name_vi:
            return jsonify({"error": "Tên tiếng Việt là bắt buộc"}), 400
        
        price = data.get("price")
        if price is None:
            return jsonify({"error": "Giá là bắt buộc"}), 400
        try:
            price = int(price)
            if price <= 0:
                return jsonify({"error": "Giá phải lớn hơn 0"}), 400
        except (ValueError, TypeError):
            return jsonify({"error": "Giá phải là số nguyên hợp lệ"}), 400
        
        new_product = Product(
            code=code,
            name_vi=name_vi,
            name_en=name_en or name_vi,
            price=price,
            stock=data.get("stock", 0) or 0,
            volume=data.get("volume", ""),
            image_path=data.get("image_path", f"/static/drinks/{code.lower()}.png"),
            is_active=bool(data.get("is_active", True)),
            display_order=int(data.get("display_order", 0))
        )
        
        db.session.add(new_product)
        db.session.commit()
        
        return jsonify({"message": "Tạo sản phẩm thành công", "product": new_product.to_dict()}), 201
    except Exception as e:
        db.session.rollback()
        log_error("admin_create_product", e, {"data": str(data)})
        return jsonify({"error": "Lỗi server khi tạo sản phẩm"}), 500


@app.route("/api/admin/products/<product_code>", methods=["PUT"])
def admin_update_product(product_code):
    try:
        if not request.is_json:
            return jsonify({"error": "Request phải là JSON"}), 400
        
        product = Product.query.filter_by(code=product_code.upper()).first()
        if not product:
            return jsonify({"error": "Sản phẩm không tồn tại"}), 404
        
        data = request.get_json()
        
        if "price" in data:
            product.price = int(data["price"])
        if "stock" in data:
            product.stock = int(data["stock"])
            if product.stock > 0:
                product.is_active = True
        if "is_active" in data:
            product.is_active = bool(data["is_active"])
        if "display_order" in data:
            product.display_order = int(data["display_order"])
        if "name_vi" in data:
            product.name_vi = str(data["name_vi"])
        if "name_en" in data:
            product.name_en = str(data["name_en"])
        if "volume" in data:
            product.volume = str(data["volume"])
        if "image_path" in data:
            product.image_path = str(data["image_path"])
        
        product.updated_at = datetime.now(timezone.utc)
        db.session.commit()
        
        return jsonify({"message": "Cập nhật thành công", "product": product.to_dict()})
    except Exception as e:
        db.session.rollback()
        log_error("admin_update_product", e, {"product_code": product_code})
        return jsonify({"error": "Lỗi server khi cập nhật sản phẩm"}), 500


@app.route("/api/admin/products/<product_code>/upload-image", methods=["POST"])
def admin_upload_product_image(product_code):
    try:
        product = Product.query.filter_by(code=product_code.upper()).first()
        if not product:
            return jsonify({"error": "Sản phẩm không tồn tại"}), 404
        
        if 'image' not in request.files:
            return jsonify({"error": "Không có file hình ảnh"}), 400
        
        file = request.files['image']
        if file.filename == '':
            return jsonify({"error": "Không có file được chọn"}), 400
        
        allowed_extensions = {'png', 'jpg', 'jpeg', 'gif', 'webp'}
        filename = secure_filename(file.filename)
        if '.' not in filename or filename.rsplit('.', 1)[1].lower() not in allowed_extensions:
            return jsonify({"error": "Định dạng file không hợp lệ. Chỉ chấp nhận: PNG, JPG, JPEG, GIF, WEBP"}), 400
        
        file_ext = filename.rsplit('.', 1)[1].lower()
        new_filename = f"{product.code.lower()}.{file_ext}"
        
        upload_folder = os.path.join(basedir, 'static', 'drinks')
        os.makedirs(upload_folder, exist_ok=True)
        file_path = os.path.join(upload_folder, new_filename)
        
        file.save(file_path)
        
        product.image_path = f"/static/drinks/{new_filename}"
        product.updated_at = datetime.now(timezone.utc)
        db.session.commit()
        
        return jsonify({
            "message": "Upload hình ảnh thành công",
            "image_path": product.image_path
        })
    except Exception as e:
        db.session.rollback()
        log_error("admin_upload_product_image", e, {"product_code": product_code})
        return jsonify({"error": "Lỗi server khi upload hình ảnh"}), 500


@app.route("/api/admin/orders", methods=["GET"])
def admin_get_orders():
    try:
        limit = request.args.get("limit", 50, type=int)
        status_filter = request.args.get("status", None)
        search = request.args.get("search", None)
        page = request.args.get("page", 1, type=int)
        per_page = request.args.get("per_page", 50, type=int)
        
        query = Order.query.order_by(Order.id.desc())
        
        if status_filter:
            query = query.filter_by(status=status_filter)
        
        if search:
            search_term = f"%{search}%"
            query = query.filter(
                db.or_(
                    Order.order_id.like(search_term),
                    Order.item_name.like(search_term),
                    Order.add_info.like(search_term)
                )
            )
        
        pagination = query.paginate(page=page, per_page=per_page, error_out=False)
        
        return jsonify({
            "orders": [o.to_dict(include_items=True) for o in pagination.items],
            "pagination": {
                "page": page,
                "per_page": per_page,
                "total": pagination.total,
                "pages": pagination.pages
            }
        })
    except Exception as e:
        log_error("admin_get_orders", e)
        return jsonify({"error": "Lỗi server"}), 500


@app.route("/api/admin/export/all", methods=["GET"])
def admin_export_all():
    try:
        wb = Workbook()
        
        # Sheet 1: Products
        ws_products = wb.active
        ws_products.title = "Sản phẩm"
        ws_products.append(["Mã", "Tên (VI)", "Tên (EN)", "Giá", "Dung tích", "Tồn kho", "Hoạt động", "Thứ tự", "Ảnh"])
        
        products = Product.query.order_by(Product.display_order.asc()).all()
        for p in products:
            ws_products.append([
                p.code,
                p.name_vi,
                p.name_en or "",
                p.price,
                p.volume or "",
                p.stock,
                "Có" if p.is_active else "Không",
                p.display_order,
                p.image_path or ""
            ])
        
        header_fill = PatternFill(start_color="22c55e", end_color="22c55e", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF")
        for cell in ws_products[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")
        
        # Sheet 2: Orders
        ws_orders = wb.create_sheet("Đơn hàng")
        ws_orders.append([
            "Order ID", "Trạng thái", "Số tiền", "Ngày tạo", "Ngày thanh toán", 
            "Ngày hoàn thành", "Số tiền đã trả", "Thông tin thêm"
        ])
        
        orders = Order.query.order_by(Order.id.desc()).all()
        for o in orders:
            ws_orders.append([
                o.order_id,
                o.status,
                o.amount,
                o.created_at.isoformat() if o.created_at else "",
                o.paid_at.isoformat() if o.paid_at else "",
                o.done_at.isoformat() if o.done_at else "",
                o.paid_amount or "",
                o.add_info or ""
            ])
        
        for cell in ws_orders[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")
        
        # Sheet 3: Order Items
        ws_items = wb.create_sheet("Chi tiết đơn hàng")
        ws_items.append([
            "Order ID", "Mã SP", "Tên SP (VI)", "Tên SP (EN)", "Số lượng", "Giá", "Tổng"
        ])
        
        items = OrderItem.query.join(Order).order_by(OrderItem.id.desc()).all()
        for item in items:
            ws_items.append([
                item.order.order_id,
                item.item_code,
                item.item_name_vi,
                item.item_name_en or "",
                item.quantity,
                item.price, 
                item.subtotal
            ])
        
        for cell in ws_items[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")
        
        for ws in [ws_products, ws_orders, ws_items]:
            for column in ws.columns:
                max_length = 0
                column_letter = get_column_letter(column[0].column)
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column_letter].width = adjusted_width
        
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        
        filename = f"export_all_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        
        file_data = output.read()
        output.close()
        
        response = Response(
            file_data,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={
                'Content-Disposition': f'attachment; filename="{filename}"',
                'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            }
        )
        
        return response
    except Exception as e:
        log_error("admin_export_all", e)
        return jsonify({"error": "Lỗi server khi export"}), 500


@app.route("/api/admin/export/orders", methods=["GET"])
def admin_export_orders():
    try:
        status_filter = request.args.get("status", None)
        date_from = request.args.get("date_from", None)
        date_to = request.args.get("date_to", None)
        search = request.args.get("search", None)
        
        query = Order.query.order_by(Order.id.desc())
        
        if status_filter:
            query = query.filter_by(status=status_filter)
        
        if search:
            search_term = f"%{search}%"
            query = query.filter(
                db.or_(
                    Order.order_id.like(search_term),
                    Order.item_name.like(search_term),
                    Order.add_info.like(search_term)
                )
            )
        
        if date_from:
            try:
                date_from_obj = datetime.fromisoformat(date_from.replace('Z', '+00:00'))
                query = query.filter(Order.created_at >= date_from_obj)
            except:
                pass
        
        if date_to:
            try:
                date_to_obj = datetime.fromisoformat(date_to.replace('Z', '+00:00'))
                query = query.filter(Order.created_at <= date_to_obj)
            except:
                pass
        
        orders = query.all()
        
        wb = Workbook()
        ws = wb.active
        ws.title = "Orders"
        
        header_fill = PatternFill(start_color="22C55E", end_color="22C55E", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_alignment = Alignment(horizontal="center", vertical="center")
        
        headers = [
            'Order ID', 'Sản phẩm', 'Số tiền (₫)', 'Trạng thái', 
            'Thời gian tạo', 'Thời gian thanh toán', 'Thời gian hoàn tất',
            'Số tiền đã thanh toán', 'Ghi chú'
        ]
        
        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_num, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_alignment
        
        def format_vn_time(dt):
            if not dt:
                return ''
            vn_time = dt + timedelta(hours=7)
            return vn_time.strftime('%Y-%m-%d %H:%M:%S')
        
        for row_num, order in enumerate(orders, 2):
            items_str = order.item_name or order.item_code
            if order.items:
                items_list = [f"{item.item_name_vi or item.item_code} x{item.quantity}" for item in order.items]
                items_str = ', '.join(items_list)
            
            status_map = {
                'PENDING_PAYMENT': 'Chờ thanh toán',
                'PAID': 'Đã thanh toán',
                'DONE': 'Hoàn tất',
                'TIMEOUT': 'Timeout',
                'AMOUNT_MISMATCH': 'Sai số tiền',
                'ROBOT_ERROR': 'Lỗi robot'
            }
            status_vi = status_map.get(order.status, order.status)
            
            ws.cell(row=row_num, column=1, value=order.order_id)
            ws.cell(row=row_num, column=2, value=items_str)
            ws.cell(row=row_num, column=3, value=order.amount)
            ws.cell(row=row_num, column=4, value=status_vi)
            ws.cell(row=row_num, column=5, value=format_vn_time(order.created_at))
            ws.cell(row=row_num, column=6, value=format_vn_time(order.paid_at))
            ws.cell(row=row_num, column=7, value=format_vn_time(order.done_at))
            ws.cell(row=row_num, column=8, value=order.paid_amount or '')
            ws.cell(row=row_num, column=9, value=order.robot_error or '')
        
        for col_num, header in enumerate(headers, 1):
            max_length = len(header)
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=col_num, max_col=col_num):
                if row[0].value:
                    max_length = max(max_length, len(str(row[0].value)))
            ws.column_dimensions[get_column_letter(col_num)].width = min(max_length + 2, 50)
        
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        
        filename = f'orders_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
        response = Response(
            output.getvalue(),
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            headers={
                'Content-Disposition': f'attachment; filename={filename}'
            }
        )
        
        return response
    except Exception as e:
        log_error("admin_export_orders", e)
        return jsonify({"error": "Lỗi server khi export"}), 500


@app.route("/api/admin/import/products", methods=["POST"])
def admin_import_products():
    try:
        if 'file' not in request.files:
            return jsonify({"error": "Không có file"}), 400
        
        file = request.files['file']
        if file.filename == '':
            return jsonify({"error": "Chưa chọn file"}), 400
        
        if not file.filename.endswith(('.xlsx', '.xls')):
            return jsonify({"error": "File phải là Excel (.xlsx hoặc .xls)"}), 400
        
        wb = load_workbook(file, data_only=True)
        ws = wb.active
        
        headers = [cell.value for cell in ws[1]]
        
        col_map = {}
        for idx, header in enumerate(headers, 1):
            if header:
                header_lower = str(header).lower()
                if 'mã' in header_lower or 'code' in header_lower:
                    col_map['code'] = idx
                elif 'tên vi' in header_lower or 'name vi' in header_lower or 'tên' in header_lower:
                    col_map['name_vi'] = idx
                elif 'tên en' in header_lower or 'name en' in header_lower:
                    col_map['name_en'] = idx
                elif 'giá' in header_lower or 'price' in header_lower:
                    col_map['price'] = idx
                elif 'dung tích' in header_lower or 'volume' in header_lower:
                    col_map['volume'] = idx
                elif 'tồn kho' in header_lower or 'stock' in header_lower:
                    col_map['stock'] = idx
                elif 'hoạt động' in header_lower or 'active' in header_lower:
                    col_map['is_active'] = idx
                elif 'thứ tự' in header_lower or 'order' in header_lower or 'display' in header_lower:
                    col_map['display_order'] = idx
        
        if 'code' not in col_map or 'name_vi' not in col_map:
            return jsonify({"error": "File Excel phải có cột 'Mã' và 'Tên (VI)'"}), 400
        
        imported = 0
        updated = 0
        errors = []
        
        for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=False), 2):
            try:
                code = str(row[col_map['code'] - 1].value).strip().upper() if row[col_map['code'] - 1].value else None
                if not code or code == 'None':
                    continue
                
                name_vi = str(row[col_map['name_vi'] - 1].value).strip() if row[col_map['name_vi'] - 1].value else ""
                if not name_vi:
                    errors.append(f"Dòng {row_idx}: Thiếu tên sản phẩm")
                    continue
                
                product = Product.query.filter_by(code=code).first()
                
                name_en_raw = None
                has_name_en = False
                if col_map.get('name_en'):
                    cell_value = row[col_map['name_en'] - 1].value
                    if cell_value is not None:
                        name_en_raw = str(cell_value).strip()
                        has_name_en = True
                
                name_en = name_en_raw if (has_name_en and name_en_raw) else ""
                
                price = int(row[col_map['price'] - 1].value) if col_map.get('price') and row[col_map['price'] - 1].value else 0
                volume = str(row[col_map.get('volume', 0) - 1].value).strip() if col_map.get('volume') and row[col_map['volume'] - 1].value else None
                stock = int(row[col_map.get('stock', 0) - 1].value) if col_map.get('stock') and row[col_map['stock'] - 1].value else 0
                is_active = True
                if col_map.get('is_active'):
                    active_val = str(row[col_map['is_active'] - 1].value).lower() if row[col_map['is_active'] - 1].value else ""
                    is_active = active_val in ['có', 'yes', 'true', '1', 'active']
                display_order = int(row[col_map.get('display_order', 0) - 1].value) if col_map.get('display_order') and row[col_map['display_order'] - 1].value else 0
                
                if product:
                    product.name_vi = name_vi
                    if has_name_en:
                        product.name_en = name_en
                    product.price = price
                    if volume:
                        product.volume = volume
                    product.stock = stock
                    product.is_active = is_active
                    if display_order > 0:
                        product.display_order = display_order
                    updated += 1
                else:
                    new_product = Product(
                        code=code,
                        name_vi=name_vi,
                        name_en=name_en,
                        price=price,
                        volume=volume,
                        stock=stock,
                        is_active=is_active,
                        display_order=display_order if display_order > 0 else 999
                    )
                    db.session.add(new_product)
                    imported += 1
            except Exception as e:
                errors.append(f"Dòng {row_idx}: {str(e)}")
                continue
        
        db.session.commit()
        
        return jsonify({
            "message": "Import thành công",
            "imported": imported,
            "updated": updated,
            "errors": errors[:10] 
        })
    except Exception as e:
        db.session.rollback()
        log_error("admin_import_products", e)
        return jsonify({"error": f"Lỗi server khi import: {str(e)}"}), 500


@app.route("/api/admin/products/<product_code>", methods=["DELETE"])
def admin_delete_product(product_code):
    try:
        product = Product.query.filter_by(code=product_code.upper()).first()
        if not product:
            return jsonify({"error": "Sản phẩm không tồn tại"}), 404
        
        if product.image_path:
            try:
                image_path = product.image_path.replace('/static/', '')
                full_path = os.path.join(basedir, image_path)
                if os.path.exists(full_path):
                    os.remove(full_path)
            except Exception as e:
                print(f"[WARNING] Không thể xóa file ảnh: {e}")
        
        db.session.delete(product)
        db.session.commit()
        
        return jsonify({"message": "Xóa sản phẩm thành công"})
    except Exception as e:
        db.session.rollback()
        log_error("admin_delete_product", e, {"product_code": product_code})
        return jsonify({"error": "Lỗi server khi xóa sản phẩm"}), 500


@app.route("/api/admin/products/low-stock", methods=["GET"])
def admin_get_low_stock():
    try:
        threshold = request.args.get("threshold", 5, type=int)
        products = Product.query.filter(
            Product.stock <= threshold,
            Product.is_active == True
        ).order_by(Product.stock.asc()).all()
        
        return jsonify([p.to_dict() for p in products])
    except Exception as e:
        log_error("admin_get_low_stock", e)
        return jsonify({"error": "Lỗi server"}), 500


@app.route("/api/admin/robot/position", methods=["GET"])
def admin_get_robot_position():
    try:
        from robot_control import connect_robot, robot
        
        if robot is None:
            connect_robot()
        
        if robot is None:
            return jsonify({"error": "Không thể kết nối với robot"}), 500
        
        error_joint, joint_pos = robot.GetActualJointPosDegree(0)
        if error_joint != 0:
            return jsonify({"error": f"Lỗi lấy joint position: {error_joint}"}), 500
        
        error_desc, desc_pos = robot.GetActualTCPPose(0)
        if error_desc != 0:
            return jsonify({"error": f"Lỗi lấy cartesian position: {error_desc}"}), 500
        
        return jsonify({
            "joint_pos": list(joint_pos) if joint_pos else None,
            "desc_pos": list(desc_pos) if desc_pos else None
        })
    except Exception as e:
        log_error("admin_get_robot_position", e)
        return jsonify({"error": f"Lỗi server: {str(e)}"}), 500


@app.route("/api/admin/products/positions", methods=["GET"])
def admin_get_product_positions():
    try:
        positions = ProductPosition.query.all()
        return jsonify([p.to_dict() for p in positions])
    except Exception as e:
        log_error("admin_get_product_positions", e)
        return jsonify({"error": "Lỗi server"}), 500


@app.route("/api/admin/products/<product_code>/position", methods=["GET"])
def admin_get_product_position(product_code):
    try:
        product_code_upper = product_code.upper()
        
        pos_record = ProductPosition.query.filter_by(product_code=product_code_upper).first()
        if pos_record and pos_record.joint_pos and pos_record.desc_pos:
            try:
                import json
                joint_pos = json.loads(pos_record.joint_pos)
                desc_pos = json.loads(pos_record.desc_pos)
                if isinstance(joint_pos, list) and len(joint_pos) == 6 and \
                   isinstance(desc_pos, list) and len(desc_pos) == 6:
                    log_info(f"admin_get_product_position - Lấy từ DATABASE: {product_code_upper}")
                    return jsonify({
                        "joint_pos": joint_pos,
                        "desc_pos": desc_pos,
                        "source": "database"
                    })
            except json.JSONDecodeError as e:
                log_error("admin_get_product_position - JSON decode error", e, {"product_code": product_code_upper})
        
        from robot_control import get_product_position
        pos = get_product_position(product_code_upper)
        if pos:
            log_info(f"admin_get_product_position - Lấy từ HARDCODE: {product_code_upper}")
            return jsonify(pos)
        else:
            return jsonify({
                "joint_pos": None,
                "desc_pos": None,
                "source": None
            })
    except Exception as e:
        log_error("admin_get_product_position", e, {"product_code": product_code})
        return jsonify({
            "joint_pos": None,
            "desc_pos": None,
            "error": str(e)
        }), 500


@app.route("/api/admin/products/<product_code>/position", methods=["PUT"])
def admin_update_product_position(product_code):
    try:
        if not request.is_json:
            return jsonify({"error": "Request phải là JSON"}), 400
        
        data = request.get_json()
        joint_pos = data.get("joint_pos")
        desc_pos = data.get("desc_pos")
        
        log_info(f"admin_update_product_position - Nhận request: product_code={product_code}, joint_pos={joint_pos}, desc_pos={desc_pos}")
        
        if not joint_pos or not desc_pos:
            log_error("admin_update_product_position", Exception("Thiếu joint_pos hoặc desc_pos"), {"data": data})
            return jsonify({"error": "Thiếu joint_pos hoặc desc_pos"}), 400
        
        if not isinstance(joint_pos, list) or len(joint_pos) != 6:
            log_error("admin_update_product_position", Exception(f"joint_pos không hợp lệ: {joint_pos}"), {"joint_pos": joint_pos})
            return jsonify({"error": "joint_pos phải là mảng 6 phần tử"}), 400
        
        if not isinstance(desc_pos, list) or len(desc_pos) != 6:
            log_error("admin_update_product_position", Exception(f"desc_pos không hợp lệ: {desc_pos}"), {"desc_pos": desc_pos})
            return jsonify({"error": "desc_pos phải là mảng 6 phần tử"}), 400
        
        product = Product.query.filter_by(code=product_code.upper()).first()
        if not product:
            log_error("admin_update_product_position", Exception(f"Sản phẩm không tồn tại: {product_code}"), {"product_code": product_code})
            return jsonify({"error": "Sản phẩm không tồn tại"}), 404
        
        import json
        from datetime import datetime, timezone
        
        pos_record = ProductPosition.query.filter_by(product_code=product_code.upper()).first()
        
        joint_pos_str = json.dumps(joint_pos)
        desc_pos_str = json.dumps(desc_pos)
        
        if pos_record:
            log_info(f"admin_update_product_position - Cập nhật vị trí hiện có: product_code={product_code}")
            pos_record.joint_pos = joint_pos_str
            pos_record.desc_pos = desc_pos_str
            pos_record.updated_at = datetime.now(timezone.utc)
        else:
            log_info(f"admin_update_product_position - Tạo vị trí mới: product_code={product_code}")
            pos_record = ProductPosition(
                product_code=product_code.upper(),
                joint_pos=joint_pos_str,
                desc_pos=desc_pos_str
            )
            db.session.add(pos_record)
        
        try:
            db.session.commit()
            log_info(f"admin_update_product_position - Commit thành công: product_code={product_code}")
            
            db.session.refresh(pos_record)
            
            verify_record = ProductPosition.query.filter_by(product_code=product_code.upper()).first()
            if verify_record:
                verify_joint = json.loads(verify_record.joint_pos) if verify_record.joint_pos else None
                verify_desc = json.loads(verify_record.desc_pos) if verify_record.desc_pos else None
                log_info(f"admin_update_product_position - Verify: product_code={product_code}, joint={verify_joint}, desc={verify_desc}")
            
            log_info(f"Đã cập nhật vị trí cho sản phẩm {product_code}: joint={joint_pos}, desc={desc_pos}")
            return jsonify({"message": "Cập nhật vị trí thành công", "saved": True})
        except Exception as commit_error:
            db.session.rollback()
            log_error("admin_update_product_position - commit", commit_error, {
                "product_code": product_code,
                "joint_pos": joint_pos,
                "desc_pos": desc_pos
            })
            return jsonify({"error": f"Không thể cập nhật vị trí: {str(commit_error)}"}), 500
            
    except Exception as e:
        db.session.rollback()
        log_error("admin_update_product_position", e, {
            "product_code": product_code,
            "request_data": str(request.get_json()) if request.is_json else None
        })
        return jsonify({"error": f"Lỗi server: {str(e)}"}), 500


@app.route("/api/admin/products/<product_code>/position", methods=["DELETE"])
def admin_delete_product_position(product_code):
    try:
        pos_record = ProductPosition.query.filter_by(product_code=product_code.upper()).first()
        if pos_record:
            db.session.delete(pos_record)
            db.session.commit()
            log_info(f"Đã xóa vị trí custom của sản phẩm {product_code}")
            return jsonify({"message": "Đã xóa vị trí custom"})
        else:
            return jsonify({"message": "Không có vị trí custom để xóa"}), 404
    except Exception as e:
        db.session.rollback()
        log_error("admin_delete_product_position", e)
        return jsonify({"error": "Lỗi server"}), 500


@app.route("/api/admin/products/<product_code>/test-position", methods=["POST"])
def admin_test_product_position(product_code):
    try:
        from robot_control import test_position, connect_robot, robot
        
        if not request.is_json:
            return jsonify({"error": "Request phải là JSON"}), 400
        
        data = request.get_json()
        joint_pos = data.get("joint_pos")
        desc_pos = data.get("desc_pos")
        
        if not joint_pos or not desc_pos:
            return jsonify({"error": "Thiếu joint_pos hoặc desc_pos"}), 400
        
        if not isinstance(joint_pos, list) or len(joint_pos) != 6:
            return jsonify({"error": "joint_pos phải là mảng 6 phần tử"}), 400
        
        if not isinstance(desc_pos, list) or len(desc_pos) != 6:
            return jsonify({"error": "desc_pos phải là mảng 6 phần tử"}), 400
        
        if robot is None:
            connect_robot()
        
        if robot is None:
            return jsonify({"error": "Không thể kết nối với robot"}), 500
        
        error_code = test_position(joint_pos, desc_pos)
        
        if error_code == 0:
            log_info(f"Đã test vị trí cho sản phẩm {product_code} thành công")
            return jsonify({
                "message": "Robot đã di chuyển đến vị trí test thành công",
                "error_code": error_code
            })
        else:
            log_error(f"admin_test_product_position - {product_code}", f"Error code: {error_code}")
            return jsonify({
                "error": f"Lỗi khi di chuyển robot (error code: {error_code})",
                "error_code": error_code
            }), 500
            
    except Exception as e:
        log_error("admin_test_product_position", e)
        return jsonify({"error": f"Lỗi server: {str(e)}"}), 500


@app.route("/api/admin/products/rename", methods=["POST"])
def admin_rename_product_code():
    try:
        if not request.is_json:
            return jsonify({"error": "Request phải là JSON"}), 400
        
        data = request.get_json()
        old_code = data.get("old_code")
        new_code = data.get("new_code")
        
        if not old_code or not new_code:
            return jsonify({"error": "Thiếu old_code hoặc new_code"}), 400
        
        old_code = old_code.upper()
        new_code = new_code.upper()
        
        if old_code == new_code:
            return jsonify({"error": "Mã cũ và mã mới giống nhau"}), 400
        
        old_product = Product.query.filter_by(code=old_code).first()
        if not old_product:
            return jsonify({"error": f"Sản phẩm với mã {old_code} không tồn tại"}), 404
        
        existing = Product.query.filter_by(code=new_code).first()
        if existing:
            return jsonify({"error": f"Mã {new_code} đã tồn tại"}), 400
        
        old_product.code = new_code
        db.session.commit()
        
        pos_record = ProductPosition.query.filter_by(product_code=old_code).first()
        if pos_record:
            pos_record.product_code = new_code
            db.session.commit()
        
        from app import OrderItem
        OrderItem.query.filter_by(item_code=old_code).update({"item_code": new_code})
        db.session.commit()
        
        log_info(f"Đã đổi mã sản phẩm từ {old_code} sang {new_code}")
        return jsonify({"message": f"Đã đổi mã sản phẩm từ {old_code} sang {new_code}"})
        
    except Exception as e:
        db.session.rollback()
        log_error("admin_rename_product_code", e)
        return jsonify({"error": "Lỗi server"}), 500


@app.route("/api/admin/logs", methods=["GET"])
def admin_get_logs():
    try:
        lines = request.args.get("lines", 100, type=int)
        log_type = request.args.get("type", "all")  # all, error, info
        date_filter = request.args.get("date", None)  # YYYY-MM-DD
        
        log_file_path = os.path.join(logs_dir, 'app.log')
        
        if not os.path.exists(log_file_path):
            return jsonify({"logs": [], "total": 0})
        
        with open(log_file_path, 'r', encoding='utf-8') as f:
            all_lines = f.readlines()
        
        filtered_lines = []
        for line in all_lines:
            if log_type == "error" and "[ERROR]" not in line:
                continue
            if log_type == "info" and "[ERROR]" in line:
                continue
            
            if date_filter:
                if date_filter not in line[:10]:  
                    continue
            
            filtered_lines.append(line.strip())
        
        logs = filtered_lines[-lines:] if len(filtered_lines) > lines else filtered_lines
        
        return jsonify({
            "logs": logs,
            "total": len(filtered_lines),
            "showing": len(logs)
        })
    except Exception as e:
        log_error("admin_get_logs", e)
        return jsonify({"error": "Lỗi server khi đọc logs"}), 500


backups_dir = os.path.join(basedir, 'backups')
os.makedirs(backups_dir, exist_ok=True)

@app.route("/api/admin/backup", methods=["POST"])
def admin_backup_database():
    try:
        db_path = os.path.join(basedir, "smartvending.db")
        if not os.path.exists(db_path):
            return jsonify({"error": "Database không tồn tại"}), 404
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_filename = f"smartvending_backup_{timestamp}.db"
        backup_path = os.path.join(backups_dir, backup_filename)
        
        shutil.copy2(db_path, backup_path)
        
        log_info(f"Database backup created: {backup_filename}")
        
        backups = []
        for f in os.listdir(backups_dir):
            if f.endswith('.db') and f.startswith('smartvending_backup_'):
                file_path = os.path.join(backups_dir, f)
                file_size = os.path.getsize(file_path)
                file_time = datetime.fromtimestamp(os.path.getmtime(file_path))
                backups.append({
                    "filename": f,
                    "size": file_size,
                    "created_at": file_time.isoformat()
                })
        
        backups.sort(key=lambda x: x["created_at"], reverse=True)
        
        return jsonify({
            "message": "Backup thành công",
            "backup_file": backup_filename,
            "backups": backups[:10] 
        })
    except Exception as e:
        log_error("admin_backup_database", e)
        return jsonify({"error": "Lỗi server khi backup"}), 500


@app.route("/api/admin/backups", methods=["GET"])
def admin_list_backups():
    try:
        backups = []
        for f in os.listdir(backups_dir):
            if f.endswith('.db') and f.startswith('smartvending_backup_'):
                file_path = os.path.join(backups_dir, f)
                file_size = os.path.getsize(file_path)
                file_time = datetime.fromtimestamp(os.path.getmtime(file_path))
                backups.append({
                    "filename": f,
                    "size": file_size,
                    "created_at": file_time.isoformat()
                })
        
        backups.sort(key=lambda x: x["created_at"], reverse=True)
        return jsonify({"backups": backups})
    except Exception as e:
        log_error("admin_list_backups", e)
        return jsonify({"error": "Lỗi server"}), 500


@app.route("/api/admin/restore", methods=["POST"])
def admin_restore_database():
    try:
        if not request.is_json:
            return jsonify({"error": "Request phải là JSON"}), 400
        
        data = request.get_json()
        backup_filename = data.get("filename")
        
        if not backup_filename:
            return jsonify({"error": "Thiếu tên file backup"}), 400
        
        backup_path = os.path.join(backups_dir, backup_filename)
        if not os.path.exists(backup_path):
            return jsonify({"error": "File backup không tồn tại"}), 404
        
        current_db = os.path.join(basedir, "smartvending.db")
        if os.path.exists(current_db):
            pre_restore_backup = f"pre_restore_{datetime.now().strftime('%Y%m%d_%H%M%S')}.db"
            shutil.copy2(current_db, os.path.join(backups_dir, pre_restore_backup))
        
        shutil.copy2(backup_path, current_db)
        
        log_info(f"Database restored from: {backup_filename}")
        
        return jsonify({"message": "Khôi phục database thành công"})
    except Exception as e:
        log_error("admin_restore_database", e)
        return jsonify({"error": "Lỗi server khi restore"}), 500


@app.route("/api/admin/logs/clear", methods=["POST"])
def admin_clear_logs():
    try:
        log_file_path = os.path.join(logs_dir, 'app.log')
        abs_log_path = os.path.abspath(log_file_path)
        
        handlers_to_remove = []
        for handler in app.logger.handlers[:]:
            if isinstance(handler, RotatingFileHandler):
                handler_path = os.path.abspath(handler.baseFilename) if hasattr(handler, 'baseFilename') else None
                if handler_path == abs_log_path:
                    handler.close()
                    handlers_to_remove.append(handler)
        
        for handler in handlers_to_remove:
            app.logger.removeHandler(handler)
        
        if os.path.exists(log_file_path):
            backup_name = f"app_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
            backup_path = os.path.join(logs_dir, backup_name)
            shutil.copy2(log_file_path, backup_path)
        
        with open(log_file_path, 'w', encoding='utf-8') as f:
            f.write('')
        
        new_file_handler = RotatingFileHandler(log_file_path, maxBytes=10*1024*1024, backupCount=5, encoding='utf-8')
        new_file_handler.setLevel(logging.INFO)
        new_file_handler.setFormatter(logging.Formatter(
            '%(asctime)s [%(levelname)s] %(message)s',
            datefmt='%Y-%m-%d %H:%M:%S'
        ))
        app.logger.addHandler(new_file_handler)
        
        log_info("Logs đã được xóa")
        return jsonify({"message": "Đã xóa logs thành công"})
    except Exception as e:
        log_error("admin_clear_logs", e)
        return jsonify({"error": "Lỗi server khi xóa logs"}), 500


def auto_backup_database():
    last_backup_date = None
    while True:
        try:
            now = datetime.now()
            today = now.date()
            
            if now.hour == 2 and now.minute < 1 and last_backup_date != today:
                db_path = os.path.join(basedir, "smartvending.db")
                if os.path.exists(db_path):
                    timestamp = now.strftime("%Y%m%d_%H%M%S")
                    backup_filename = f"smartvending_auto_{timestamp}.db"
                    backup_path = os.path.join(backups_dir, backup_filename)
                    shutil.copy2(db_path, backup_path)
                    log_info(f"Tự động backup database: {backup_filename}")
                    last_backup_date = today
                
                time.sleep(60)
            else:
                time.sleep(30)
        except Exception as e:
            log_error("auto_backup_database", e)
            time.sleep(60)


@app.route("/api/stats/daily", methods=["GET"])
def get_daily_stats():
    try:
        days = request.args.get("days", 7, type=int)
        today = datetime.now(timezone.utc).replace(hour=0, minute=0, second=0, microsecond=0)
        
        daily_stats = []
        for i in range(days - 1, -1, -1):
            day_start = today - timedelta(days=i)
            day_end = day_start + timedelta(days=1)
            
            revenue = db.session.query(db.func.sum(Order.amount)).filter(
                Order.status == "DONE",
                Order.done_at >= day_start,
                Order.done_at < day_end
            ).scalar() or 0
            
            orders = Order.query.filter(
                Order.status == "DONE",
                Order.done_at >= day_start,
                Order.done_at < day_end
            ).count()
            
            daily_stats.append({
                "date": day_start.strftime("%Y-%m-%d"),
                "date_display": day_start.strftime("%d/%m"),
                "revenue": revenue,
                "orders": orders
            })
        
        return jsonify({"daily_stats": daily_stats})
    except Exception as e:
        log_error("get_daily_stats", e)
        return jsonify({"error": "Lỗi server"}), 500


@app.route("/api/stats/advanced", methods=["GET"])
def get_advanced_stats():
    try:
        period = request.args.get("period", "week")  # week, month
        today = datetime.now(timezone.utc).replace(hour=0, minute=0, second=0, microsecond=0)
        
        if period == "week":
            current_start = today - timedelta(days=today.weekday())
            current_end = current_start + timedelta(days=7)
            previous_start = current_start - timedelta(days=7)
            previous_end = current_start
            
            current_revenue = db.session.query(db.func.sum(Order.amount)).filter(
                Order.status == "DONE",
                Order.done_at >= current_start,
                Order.done_at < current_end
            ).scalar() or 0
            current_orders = Order.query.filter(
                Order.status == "DONE",
                Order.done_at >= current_start,
                Order.done_at < current_end
            ).count()
            
            previous_revenue = db.session.query(db.func.sum(Order.amount)).filter(
                Order.status == "DONE",
                Order.done_at >= previous_start,
                Order.done_at < previous_end
            ).scalar() or 0
            previous_orders = Order.query.filter(
                Order.status == "DONE",
                Order.done_at >= previous_start,
                Order.done_at < previous_end
            ).count()
            
            revenue_change = 0
            orders_change = 0
            if previous_revenue > 0:
                revenue_change = ((current_revenue - previous_revenue) / previous_revenue) * 100
            if previous_orders > 0:
                orders_change = ((current_orders - previous_orders) / previous_orders) * 100
            
            days_passed = (today - current_start).days
            if days_passed > 0:
                avg_daily_revenue = current_revenue / days_passed
                forecast_revenue = avg_daily_revenue * 7
            else:
                forecast_revenue = 0
            
            trend_data = []
            for i in range(6, -1, -1):
                day_start = today - timedelta(days=i)
                day_end = day_start + timedelta(days=1)
                revenue = db.session.query(db.func.sum(Order.amount)).filter(
                    Order.status == "DONE",
                    Order.done_at >= day_start,
                    Order.done_at < day_end
                ).scalar() or 0
                trend_data.append({
                    "date": day_start.strftime("%Y-%m-%d"),
                    "date_display": day_start.strftime("%d/%m"),
                    "revenue": revenue
                })
            
            return jsonify({
                "period": "week",
                "current": {
                    "revenue": current_revenue,
                    "orders": current_orders,
                    "start_date": current_start.strftime("%Y-%m-%d"),
                    "end_date": current_end.strftime("%Y-%m-%d")
                },
                "previous": {
                    "revenue": previous_revenue,
                    "orders": previous_orders,
                    "start_date": previous_start.strftime("%Y-%m-%d"),
                    "end_date": previous_end.strftime("%Y-%m-%d")
                },
                "change": {
                    "revenue_percent": round(revenue_change, 2),
                    "orders_percent": round(orders_change, 2)
                },
                "forecast": {
                    "revenue": int(forecast_revenue)
                },
                "trend": trend_data
            })
        
        elif period == "month":
            current_start = today.replace(day=1)
            if today.month == 12:
                next_month = current_start.replace(year=today.year + 1, month=1)
            else:
                next_month = current_start.replace(month=today.month + 1)
            current_end = next_month
            
            if current_start.month == 1:
                previous_start = current_start.replace(year=current_start.year - 1, month=12)
            else:
                previous_start = current_start.replace(month=current_start.month - 1)
            previous_end = current_start
            
            current_revenue = db.session.query(db.func.sum(Order.amount)).filter(
                Order.status == "DONE",
                Order.done_at >= current_start,
                Order.done_at < current_end
            ).scalar() or 0
            current_orders = Order.query.filter(
                Order.status == "DONE",
                Order.done_at >= current_start,
                Order.done_at < current_end
            ).count()
            
            previous_revenue = db.session.query(db.func.sum(Order.amount)).filter(
                Order.status == "DONE",
                Order.done_at >= previous_start,
                Order.done_at < previous_end
            ).scalar() or 0
            previous_orders = Order.query.filter(
                Order.status == "DONE",
                Order.done_at >= previous_start,
                Order.done_at < previous_end
            ).count()
            
            revenue_change = 0
            orders_change = 0
            if previous_revenue > 0:
                revenue_change = ((current_revenue - previous_revenue) / previous_revenue) * 100
            if previous_orders > 0:
                orders_change = ((current_orders - previous_orders) / previous_orders) * 100
            
            days_passed = (today - current_start).days
            days_in_month = (current_end - current_start).days
            if days_passed > 0:
                avg_daily_revenue = current_revenue / days_passed
                forecast_revenue = avg_daily_revenue * days_in_month
            else:
                forecast_revenue = 0
            
            trend_data = []
            for i in range(3, -1, -1):
                week_start = today - timedelta(days=i*7 + today.weekday())
                week_end = week_start + timedelta(days=7)
                revenue = db.session.query(db.func.sum(Order.amount)).filter(
                    Order.status == "DONE",
                    Order.done_at >= week_start,
                    Order.done_at < week_end
                ).scalar() or 0
                trend_data.append({
                    "date": week_start.strftime("%Y-%m-%d"),
                    "date_display": f"Tuần {i+1}",
                    "revenue": revenue
                })
            
            return jsonify({
                "period": "month",
                "current": {
                    "revenue": current_revenue,
                    "orders": current_orders,
                    "start_date": current_start.strftime("%Y-%m-%d"),
                    "end_date": current_end.strftime("%Y-%m-%d")
                },
                "previous": {
                    "revenue": previous_revenue,
                    "orders": previous_orders,
                    "start_date": previous_start.strftime("%Y-%m-%d"),
                    "end_date": previous_end.strftime("%Y-%m-%d")
                },
                "change": {
                    "revenue_percent": round(revenue_change, 2),
                    "orders_percent": round(orders_change, 2)
                },
                "forecast": {
                    "revenue": int(forecast_revenue)
                },
                "trend": trend_data
            })
        
        return jsonify({"error": "Period không hợp lệ"}), 400
    except Exception as e:
        log_error("get_advanced_stats", e)
        return jsonify({"error": "Lỗi server"}), 500


if __name__ == "__main__":
    init_database()
    
    start_order_worker()
    
    backup_thread = threading.Thread(target=auto_backup_database, daemon=True)
    backup_thread.start()
    
    debug_mode = os.environ.get("FLASK_DEBUG", "False").lower() == "true"
    app.run(host="0.0.0.0", port=5000, debug=debug_mode)
