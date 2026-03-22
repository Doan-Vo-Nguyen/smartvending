from fairino import Robot
import time
import json
from flask import has_app_context, current_app

ROBOT_IP = "192.168.58.2"  
ROBOT_TOOL = 0  
ROBOT_USER = 0 
ROBOT_VEL = 20.0  
ROBOT_ACC = 100.0  
ROBOT_OVL = 100.0  
BLEND_T = -1.0  
BLEND_R = -1.0  
OFFSET_FLAG = 1  
OFFSET_NONE = [0, 0, 0, 0, 0, 0]  
OFFSET_UP_50 = [0, 0, 50, 0, 0, 0] 
OFFSET_DOWN_50 = [0, 0, -50, 0, 0, 0] 

GRIPPER_INDEX = 1  
GRIPPER_TYPE = 0  
GRIPPER_MAX_TIME = 30000  
GRIPPER_BLOCK = 0  
GRIPPER_OPEN_POS = 90  
GRIPPER_CLOSE_POS = 30  
GRIPPER_VEL = 50  
GRIPPER_FORCE = 50  

robot = None

def connect_robot():
    global robot
    try:
        if robot is None:
            robot = Robot.RPC(ROBOT_IP)
            print(f"[ROBOT] Đã kết nối với robot tại {ROBOT_IP}")
        return robot
    except Exception as e:
        print(f"[ROBOT ERROR] Không thể kết nối với robot: {e}")
        raise


def disconnect_robot():
    global robot
    try:
        if robot:
            robot.CloseRPC()
            robot = None
            print("[ROBOT] Đã ngắt kết nối với robot")
    except Exception as e:
        print(f"[ROBOT ERROR] Lỗi khi ngắt kết nối: {e}")


def get_product_position(item_code, app_instance=None):
    """
    Lấy vị trí sản phẩm từ database (ưu tiên) hoặc hardcode (fallback)
    Ưu tiên: Database > Hardcode
    
    Args:
        item_code: Mã sản phẩm
        app_instance: Flask app instance (để tạo app context nếu cần)
    """
    item_code_upper = item_code.upper()
    
    try:
        if app_instance:
            with app_instance.app_context():
                from flask import current_app
                db = current_app.extensions.get('sqlalchemy')
                if db:
                    from app import ProductPosition
                    pos_record = db.session.query(ProductPosition).filter_by(product_code=item_code_upper).first()
                    if pos_record and pos_record.joint_pos and pos_record.desc_pos:
                        try:
                            joint_pos = json.loads(pos_record.joint_pos)
                            desc_pos = json.loads(pos_record.desc_pos)
                            if isinstance(joint_pos, list) and len(joint_pos) == 6 and \
                               isinstance(desc_pos, list) and len(desc_pos) == 6:
                                print(f"[ROBOT] Lấy vị trí từ DATABASE cho {item_code_upper}")
                                return {
                                    'joint_pos': joint_pos,
                                    'desc_pos': desc_pos,
                                    'source': 'database'
                                }
                        except json.JSONDecodeError as e:
                            print(f"[ROBOT WARNING] Lỗi parse JSON từ database cho {item_code_upper}: {e}")
        elif has_app_context():
            from flask import current_app
            from app import ProductPosition
            pos_record = ProductPosition.query.filter_by(product_code=item_code_upper).first()
            if pos_record and pos_record.joint_pos and pos_record.desc_pos:
                try:
                    joint_pos = json.loads(pos_record.joint_pos)
                    desc_pos = json.loads(pos_record.desc_pos)
                    if isinstance(joint_pos, list) and len(joint_pos) == 6 and \
                       isinstance(desc_pos, list) and len(desc_pos) == 6:
                        print(f"[ROBOT] Lấy vị trí từ DATABASE cho {item_code_upper}")
                        return {
                            'joint_pos': joint_pos,
                            'desc_pos': desc_pos,
                            'source': 'database'
                        }
                except json.JSONDecodeError as e:
                    print(f"[ROBOT WARNING] Lỗi parse JSON từ database cho {item_code_upper}: {e}")
    except Exception as e:
        print(f"[ROBOT WARNING] Không thể lấy từ database cho {item_code_upper}: {e}")
        import traceback
        print(f"[ROBOT WARNING] Traceback: {traceback.format_exc()}")
    
    positions = {
        'CA_PHE': { 
            'joint_pos': [21.65699005126953,-41.08342742919922,80.62920379638672,-122.85499572753906,-87.92064666748047,-5.702230453491211],
            'desc_pos': [-625.7759399414062,-361.5435485839844,69.15520477294922,173.5416717529297,2.7188174724578857,117.08423614501953]
        },
        'NUOC_CAM': {
            'joint_pos': [31.067596435546875,-47.03823471069336,90.04307556152344,-126.7430648803711,-86.85638427734375,3.657468318939209],
            'desc_pos': [-518.2003173828125,-437.0362854003906,83.7500991821289,173.5432586669922,2.7192962169647217,117.08472442626953]
        },
        'NUOC_SUOI': {
            'joint_pos': [15.276869773864746,-54.955352783203125,105.76483917236328,-133.9307403564453,-88.67620086669922,-12.04079818725586],
            'desc_pos': [-535.3309936523438,-253.78411865234375,82.88973999023438,173.54196166992188,2.7177770137786865,117.08474731445312]
        },
        'NUOC_TANG_LUC': {
            'joint_pos': [27.543703079223633,-37.37984085083008,73.11608123779297,-119.29346466064453,-87.24776458740234,0.15032777190208435],
            'desc_pos': [-614.9230346679688,-440.5373229980469,69.09268188476562,173.54273986816406,2.7179462909698486,117.08509063720703]
        },
        'SODA': {
            'joint_pos': [14.057496070861816,-44.505287170410156,86.85725402832031,-125.44602966308594,-88.82152557373047,-13.252557754516602],
            'desc_pos': [-639.0213012695312,-266.7176513671875,72.80301666259766,173.54144287109375,2.718811511993408,117.08574676513672]
        },
        'TRA_XANH': {
            'joint_pos': [23.397615432739258,-52.732635498046875,100.83208465576172,-131.47328186035156,-87.71897888183594,-3.9713945388793945],
            'desc_pos': [-519.1661987304688,-339.5146789550781,85.74624633789062,173.54042053222656,2.7186639308929443,117.08350372314453]
        }
    }
    
    hardcode_pos = positions.get(item_code_upper)
    if hardcode_pos:
        print(f"[ROBOT] Lấy vị trí từ HARDCODE cho {item_code_upper}")
        hardcode_pos['source'] = 'hardcode'
        return hardcode_pos
    
    return None


def move_to_product(item_code, app_instance=None):
    try:
        if robot is None:
            connect_robot()
        
        pos = get_product_position(item_code, app_instance=app_instance)
        
        if pos is None:
            return -1
        
        joint_pos = pos['joint_pos']
        desc_pos = pos['desc_pos']
        
        print(f"[ROBOT] Bắt đầu di chuyển đến sản phẩm: {item_code}")
        
        # Bước 1: Di chuyển đến vị trí sản phẩm 
        rtn = robot.MoveJ(
            joint_pos=joint_pos,
            tool=ROBOT_TOOL,
            user=ROBOT_USER,
            vel=ROBOT_VEL,
            acc=ROBOT_ACC,
            ovl=ROBOT_OVL,
            blendT=BLEND_T,
            offset_flag=1,
            offset_pos=[0, 0, 100, 0, 0, 0]
        )
        
        if rtn != 0:
            print(f"[ROBOT ERROR] MoveJ failed with error code: {rtn}")
            return rtn
        
        time.sleep(0.5)  
        
        # Bước 2: Di chuyển lấy sản phẩm
        rtn = robot.MoveL(
            desc_pos=desc_pos,
            tool=ROBOT_TOOL,
            user=ROBOT_USER,
            vel=ROBOT_VEL,
            acc=ROBOT_ACC,
            ovl=ROBOT_OVL,
            blendR=BLEND_R,
            offset_flag=OFFSET_FLAG,
            offset_pos=OFFSET_NONE
        )
        
        if rtn != 0:
            print(f"[ROBOT ERROR] MoveL failed với error code: {rtn}")
            return rtn
        
        time.sleep(0.5) 
        
        # Bước 3: Mở gripper để chuẩn bị kẹp sản phẩm
        # rtn = open_gripper()
        # if rtn != 0:
        #     print(f"[ROBOT ERROR] Không thể mở gripper: {rtn}")
        #     return rtn
        # 
        # time.sleep(0.3)  # Chờ gripper mở
        # 
        # # Bước 4: Đóng gripper để kẹp sản phẩm
        # rtn = close_gripper()
        # if rtn != 0:
        #     print(f"[ROBOT ERROR] Không thể đóng gripper: {rtn}")
        #     return rtn
        # 
        # time.sleep(0.5)  # Chờ gripper đóng và kẹp chặt
        
        # Bước 4: Di chuyển lên một chút để lấy sản phẩm ra
        rtn = robot.MoveL(
            desc_pos=desc_pos,
            tool=ROBOT_TOOL,
            user=ROBOT_USER,
            vel=ROBOT_VEL,
            acc=ROBOT_ACC,
            ovl=ROBOT_OVL,
            blendR=BLEND_R,
            offset_flag=1,
            offset_pos=OFFSET_UP_50
        )
        
        if rtn != 0:
            print(f"[ROBOT ERROR] MoveL (lift up) failed với error code: {rtn}")
            return rtn
        
        print(f"[ROBOT] Đã lấy sản phẩm {item_code} thành công")
        return 0
        
    except Exception as e:
        print(f"[ROBOT ERROR] Lỗi khi di chuyển đến sản phẩm {item_code}: {e}")
        return -1


def place_product():
    # Vị trí đặt sản phẩm xuống
    PLACE_POSITION_JOINT = [-8.338949203491211,-78.97059631347656,126.8290023803711,-136.96926879882812,-89.71044158935547,-35.3929443359375]  # Vị trí joint để đặt xuống
    PLACE_POSITION_DESC = [-456.999755859375,-36.068504333496094,175.3232421875,179.44284057617188,0.7509885430335999,117.048095703125]  # Vị trí cartesian để đặt xuống

    try:
        if robot is None:
            connect_robot()
        
        print("[ROBOT] Bắt đầu đặt sản phẩm xuống vị trí lấy hàng")
        # Bước 1: Di chuyển đến trên vị trí đặt
        rtn = robot.MoveJ(
            joint_pos=PLACE_POSITION_JOINT,
            tool=ROBOT_TOOL,
            user=ROBOT_USER,
            vel=ROBOT_VEL,
            acc=ROBOT_ACC,
            ovl=ROBOT_OVL,
            blendT=BLEND_R,
            offset_flag=OFFSET_FLAG,
            offset_pos=OFFSET_NONE
        )
        
        if rtn != 0:
            print(f"[ROBOT ERROR] MoveJ to place position failed với error code: {rtn}")
            return rtn
        
        time.sleep(0.3)  
        
        # Bước 2: Di chuyển xuống vị trí đặt
        rtn = robot.MoveL(
            desc_pos=PLACE_POSITION_DESC,
            tool=ROBOT_TOOL,
            user=ROBOT_USER,
            vel=ROBOT_VEL,
            acc=ROBOT_ACC,
            ovl=ROBOT_OVL,
            blendR=BLEND_R,
            offset_flag=OFFSET_FLAG,
            offset_pos=OFFSET_DOWN_50
        )
        
        if rtn != 0:
            print(f"[ROBOT ERROR] MoveL to place position (high) failed với error code: {rtn}")
            return rtn
        
        time.sleep(0.3)
        
        # Bước 3: Mở gripper để thả sản phẩm 
        # open_gripper()
        
        # Bước 4: Nhấc lên sau khi đặt xong
        rtn = robot.MoveL(
            desc_pos=PLACE_POSITION_DESC,
            tool=ROBOT_TOOL,
            user=ROBOT_USER,
            vel=ROBOT_VEL,
            acc=ROBOT_ACC,
            ovl=ROBOT_OVL,
            blendR=BLEND_R,
            offset_flag=OFFSET_FLAG,
            offset_pos=OFFSET_UP_50
        )
        
        if rtn != 0:
            print(f"[ROBOT ERROR] MoveL (lift up after place) failed với error code: {rtn}")
            return rtn
        
        print("[ROBOT] Đã đặt sản phẩm xuống thành công và nhấc lên")
        return 0
        
    except Exception as e:
        print(f"[ROBOT ERROR] Lỗi khi đặt sản phẩm xuống: {e}")
        return -1


def return_to_home():
    try:
        if robot is None:
            connect_robot()
        
        # Vị trí home
        home_joint = [-12.121726989746094,-95.84429168701172,146.31396484375,-139.57009887695312,-89.770263671875,-39.17180633544922]
        
        print("[ROBOT] Di chuyển về vị trí home")
        
        rtn = robot.MoveJ(
            joint_pos=home_joint,
            tool=ROBOT_TOOL,
            user=ROBOT_USER,
            vel=ROBOT_VEL,
            acc=ROBOT_ACC,
            ovl=ROBOT_OVL,
            blendT=BLEND_T,
            offset_flag=OFFSET_FLAG,
            offset_pos=OFFSET_NONE
        )
        
        if rtn != 0:
            print(f"[ROBOT ERROR] Return to home failed với error code: {rtn}")
            return rtn
        
        print("[ROBOT] Đã về vị trí home")
        return 0
        
    except Exception as e:
        print(f"[ROBOT ERROR] Lỗi khi về vị trí home: {e}")
        return -1


def test_position(joint_pos, desc_pos):
    try:
        if robot is None:
            connect_robot()
        
        if not joint_pos or not desc_pos:
            print("[ROBOT ERROR] Thiếu joint_pos hoặc desc_pos")
            return -1
        
        if not isinstance(joint_pos, list) or len(joint_pos) != 6:
            print("[ROBOT ERROR] joint_pos phải là mảng 6 phần tử")
            return -1
        
        if not isinstance(desc_pos, list) or len(desc_pos) != 6:
            print("[ROBOT ERROR] desc_pos phải là mảng 6 phần tử")
            return -1
        
        print("[ROBOT] Bắt đầu test vị trí")
        
        rtn = robot.MoveJ(
            joint_pos=joint_pos,
            tool=ROBOT_TOOL,
            user=ROBOT_USER,
            vel=ROBOT_VEL,
            acc=ROBOT_ACC,
            ovl=ROBOT_OVL,
            blendT=BLEND_T,
            offset_flag=OFFSET_FLAG,
            offset_pos=OFFSET_NONE
        )
        
        if rtn != 0:
            print(f"[ROBOT ERROR] MoveJ failed với error code: {rtn}")
            return rtn
        
        print("[ROBOT] Đã đến vị trí joint")
        time.sleep(0.5)
        
        rtn = robot.MoveL(
            desc_pos=desc_pos,
            tool=ROBOT_TOOL,
            user=ROBOT_USER,
            vel=ROBOT_VEL,
            acc=ROBOT_ACC,
            ovl=ROBOT_OVL,
            blendR=BLEND_R,
            offset_flag=OFFSET_FLAG,
            offset_pos=OFFSET_NONE
        )
        
        if rtn != 0:
            print(f"[ROBOT ERROR] MoveL failed với error code: {rtn}")
            return rtn
        
        print("[ROBOT] Đã đến vị trí test thành công")
        return 0
        
    except Exception as e:
        print(f"[ROBOT ERROR] Lỗi khi test vị trí: {e}")
        return -1


def vend_product(item_code, return_home=True, app_instance=None):
    try:
        # Bước 1: Di chuyển đến sản phẩm và lấy
        error_code = move_to_product(item_code, app_instance=app_instance)
        
        if error_code == 0:
            # Bước 2: Đặt sản phẩm xuống vị trí lấy hàng cho khách
            place_error = place_product()
            
            if place_error != 0:
                print(f"[ROBOT WARNING] Lỗi khi đặt sản phẩm xuống: {place_error}")
            
            # Bước 3: Về vị trí home sau khi đặt xong (chỉ nếu return_home=True)
            if return_home:
                return_to_home()
            
            return True
        else:
            return False
            
    except Exception as e:
        print(f"[ROBOT ERROR] Lỗi khi lấy sản phẩm {item_code}: {e}")
        return False


def update_product_position(item_code, joint_pos, desc_pos):
    if not has_app_context():
        print(f"[ROBOT ERROR] Không có Flask app context để cập nhật vị trí")
        return False
    
    try:
        from app import db, ProductPosition

        pos_record = ProductPosition.query.filter_by(product_code=item_code.upper()).first()
        
        if pos_record:
            pos_record.joint_pos = json.dumps(joint_pos)
            pos_record.desc_pos = json.dumps(desc_pos)
        else:
            pos_record = ProductPosition(
                product_code=item_code.upper(),
                joint_pos=json.dumps(joint_pos),
                desc_pos=json.dumps(desc_pos)
            )
            db.session.add(pos_record)
        
        db.session.commit()
        print(f"[ROBOT] Đã cập nhật vị trí cho sản phẩm {item_code} vào database")
        return True
    except Exception as e:
        print(f"[ROBOT ERROR] Không thể cập nhật vị trí vào database: {e}")
        try:
            db.session.rollback()
        except:
            pass
        return False


def open_gripper():
    try:
        if robot is None:
            connect_robot()
                
        error = robot.MoveGripper(
            index=GRIPPER_INDEX,
            pos=GRIPPER_OPEN_POS,
            vel=GRIPPER_VEL,
            force=GRIPPER_FORCE,
            maxtime=GRIPPER_MAX_TIME,
            block=GRIPPER_BLOCK,
            type=GRIPPER_TYPE,
            rotNum=0,
            rotVel=0,
            rotTorque=0
        )
        
        if error != 0:
            print(f"[GRIPPER ERROR] Lỗi khi mở gripper: {error}")
            return error
        
        time.sleep(0.5)
        error, [fault, status] = robot.GetGripperMotionDone()
        
        if error != 0:
            print(f"[GRIPPER ERROR] Lỗi khi kiểm tra trạng thái: {error}")
            return error
        
        if fault != 0:
            print(f"[GRIPPER ERROR] Lỗi gripper: fault={fault}")
            return fault
        
        print("[GRIPPER] Gripper đã mở")
        return 0
        
    except Exception as e:
        print(f"[GRIPPER ERROR] Lỗi khi mở gripper: {e}")
        return -1


def close_gripper():
    try:
        if robot is None:
            connect_robot()
        
        error = robot.MoveGripper(
            index=GRIPPER_INDEX,
            pos=GRIPPER_CLOSE_POS,
            vel=GRIPPER_VEL,
            force=GRIPPER_FORCE,
            maxtime=GRIPPER_MAX_TIME,
            block=GRIPPER_BLOCK,
            type=GRIPPER_TYPE,
            rotNum=0,
            rotVel=0,
            rotTorque=0
        )
        
        if error != 0:
            print(f"[GRIPPER ERROR] Lỗi khi đóng gripper: {error}")
            return error
        
        time.sleep(0.5)
        error, [fault, status] = robot.GetGripperMotionDone()
        
        if error != 0:
            print(f"[GRIPPER ERROR] Lỗi khi kiểm tra trạng thái: {error}")
            return error
        
        if fault != 0:
            print(f"[GRIPPER ERROR] Lỗi gripper: fault={fault}")
            return fault
        
        print("[GRIPPER] Gripper đã đóng")
        return 0
        
    except Exception as e:
        print(f"[GRIPPER ERROR] Lỗi khi đóng gripper: {e}")
        return -1


def move_gripper(position, velocity=None, force=None):
    try:
        if robot is None:
            connect_robot()
        
        vel = velocity if velocity is not None else GRIPPER_VEL
        frc = force if force is not None else GRIPPER_FORCE
        
        error = robot.MoveGripper(
            index=GRIPPER_INDEX,
            pos=position,
            vel=vel,
            force=frc,
            maxtime=GRIPPER_MAX_TIME,
            block=GRIPPER_BLOCK,
            type=GRIPPER_TYPE,
            rotNum=0,
            rotVel=0,
            rotTorque=0
        )
        
        if error != 0:
            print(f"[GRIPPER ERROR] Lỗi khi di chuyển gripper: {error}")
            return error
        
        time.sleep(0.5)
        error, [fault, status] = robot.GetGripperMotionDone()
        
        if error != 0:
            print(f"[GRIPPER ERROR] Lỗi khi kiểm tra trạng thái: {error}")
            return error
        
        if fault != 0:
            print(f"[GRIPPER ERROR] Lỗi gripper: fault={fault}")
            return fault
        
        print(f"[GRIPPER] Gripper đã di chuyển đến vị trí {position}%")
        return 0
        
    except Exception as e:
        print(f"[GRIPPER ERROR] Lỗi khi di chuyển gripper: {e}")
        return -1


def get_gripper_status():
    try:
        if robot is None:
            connect_robot()
        
        error, [motion_fault, motion_status] = robot.GetGripperMotionDone()
        if error != 0:
            print(f"[GRIPPER ERROR] Lỗi khi lấy trạng thái motion: {error}")
            return None
        
        error, [activate_fault, activate_status] = robot.GetGripperActivateStatus()
        if error != 0:
            print(f"[GRIPPER ERROR] Lỗi khi lấy trạng thái activation: {error}")
            return None
        
        return {
            'motion_fault': motion_fault,
            'motion_status': motion_status,
            'activate_fault': activate_fault,
            'activate_status': activate_status
        }
        
    except Exception as e:
        print(f"[GRIPPER ERROR] Lỗi khi lấy trạng thái gripper: {e}")
        return None

