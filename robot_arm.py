import numpy as np

def inverse_kinematics(x, y, z, l_se, l_ew):
    # =========================
    # 1. BASE (q1)
    # =========================
    q1 = np.arctan2(y, x)  # rad

    # =========================
    # 2. TÍNH KHOẢNG CÁCH
    # =========================
    w = np.sqrt(x**2 + y**2)   # khoảng ngang
    h = z                      # chiều cao

    # khoảng từ shoulder → wrist
    l_sw = np.sqrt(w**2 + h**2)

    # =========================
    # 3. KIỂM TRA KHẢ NĂNG VỚI TỚI
    # =========================
    if l_sw > (l_se + l_ew):
        print("Không với tới")
        return None

    # =========================
    # 4. COSINE LAW
    # =========================
    # clamp để tránh lỗi acos
    def clamp(val):
        return max(-1, min(1, val))

    acos_a = clamp((l_se**2 + l_sw**2 - l_ew**2) / (2*l_se*l_sw))
    acos_e = clamp((l_se**2 + l_ew**2 - l_sw**2) / (2*l_se*l_ew))

    angle_a = np.arccos(acos_a)
    angle_e = np.arccos(acos_e)

    # =========================
    # 5. SHOULDER (q2)
    # =========================
    # atan2(h, w) đúng mặt phẳng
    q2 = np.arctan2(h, w) + angle_a

    # =========================
    # 6. ELBOW (q3)
    # =========================
    q3 = np.pi - angle_e

    # =========================
    # 7. ĐỔI SANG ĐỘ
    # =========================
    q1 = np.degrees(q1)
    q2 = np.degrees(q2)
    q3 = np.degrees(q3)

    # =========================
    # 8. MAP THEO SERVO CỦA M
    # =========================

    # Base:
    # 90 là giữa → chỉnh offset
    q1_servo = 90 - q1   # vì X+ là trái

    # Shoulder:
    # 0 gập, 110 duỗi
    q2_servo = q2

    # Elbow:
    # 0 gập, 75 duỗi
    q3_servo = q3

    return q1_servo, q2_servo, q3_servo


l_se = 25
l_ew = 15

angles = inverse_kinematics(30, 20, 15, l_se, l_ew)

print(angles)