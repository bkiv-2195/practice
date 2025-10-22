import os
import openpyxl
import dearpygui.dearpygui as dpg

# ------------- APP STATE -------------
dataset = []          # rows to export
set_counter = 1       # Set tabs numbering
image_memory = {}     # {img_key: {field:value}}

FIELDS = [
    ("Source", "Source"),
    ("Fluids", "Fluids"),
    ("Diameter(mm)", "Diameter"),
    ("G(kg/m2-s)", "G"),
    ("q(kW/m2-s)", "q"),
    ("HTCmethod", "HTCmethod"),
    ("Heat", "Heat"),
]

# Per-tab digitizer state keyed by set_id
# Keeps overlay draw item ids so we can undo/clear
digitizer = {}  # {
#   set_id: {
#     'img_w','img_h','texture','mode','img_item','overlay',
#     'img_key',
#     'x1','x2','x1_val','x2_val','y1','y2','y1_val','y2_val',
#     'slope_x','offset_x','slope_y','offset_y',
#     'points':[(ix,iy,x,y)],
#     'point_ids':[draw_id,...],
#     'x1_id','x2_id','y1_id','y2_id'
#   }
# }

# ------------- HELPERS -------------

def resize_textbox(tag):
    text = dpg.get_value(tag) or ""
    lines = text.count("\n") + 1
    dpg.configure_item(tag, height=min(30*lines, 220))

def parse_csv_like(text):
    rows = []
    if not text:
        return rows
    for ln in text.splitlines():
        s = ln.strip()
        if not s:
            continue
        parts = s.split(",") if "," in s else s.split()
        if len(parts) < 2: 
            continue
        try:
            x = float(parts[0]); y = float(parts[1])
            rows.append((x, y))
        except:
            pass
    return rows

def add_rows_to_dataset(set_id, img_key, xy_rows):
    values = {key: (dpg.get_value(f"{key}_{set_id}") or "") for _, key in FIELDS}
    for (x_val, y_val) in xy_rows:
        dataset.append([
            values["Source"], values["Fluids"], set_id, values["Diameter"],
            x_val, y_val, values["G"], values["q"], values["HTCmethod"], values["Heat"]
        ])
    print(f"[set {set_id}] added {len(xy_rows)} rows. dataset now {len(dataset)} rows.")

def export_to_excel():
    if not dataset:
        print("dataset is empty. nothing to export.")
        return
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "Results"
    ws.append(["Source","Fluids","Set","Diameter(mm)","X","Y","G(kg/m2-s)","q(kW/m2-s)","HTCmethod","Heat"])
    for row in dataset:
        ws.append(row)
    save_path = os.path.join(os.path.expanduser("~"), "Downloads", "test_excel.xlsx")
    wb.save(save_path)
    print(f"exported {len(dataset)} rows to {save_path}")

def img_local_rect(item_tag):
    """(xmin, ymin, xmax, ymax) in screen coordinates for the image widget."""
    pmin = dpg.get_item_rect_min(item_tag)
    pmax = dpg.get_item_rect_max(item_tag)
    return pmin[0], pmin[1], pmax[0], pmax[1]

#allows for the methods clicking and it returns the bit son teh screen 
def screen_to_image_xy(item_tag, img_w, img_h, sx, sy):
    xmin, ymin, xmax, ymax = img_local_rect(item_tag)
    u = (sx - xmin) / max(1, (xmax - xmin))
    v = (sy - ymin) / max(1, (ymax - ymin))
    ix = u * img_w
    iy = v * img_h
    return (ix, iy)

def image_to_screen(item_tag, img_w, img_h, ix, iy):
    """Inverse of screen_to_image_xy -> place a dot on top of the image."""
    xmin, ymin, xmax, ymax = img_local_rect(item_tag)
    sx = xmin + (ix / max(1, img_w)) * (xmax - xmin)
    sy = ymin + (iy / max(1, img_h)) * (ymax - ymin)
    return (sx, sy)

def draw_dot(set_id, ix, iy, color=(255,255,255,255), radius=4):
    """Draw a dot on the overlay at image pixel (ix,iy). Returns draw item id."""
    st = digitizer.get(set_id); 
    if not st: return None
    sx, sy = image_to_screen(st["img_item"], st["img_w"], st["img_h"], ix, iy)
    return dpg.draw_circle(center=(sx, sy), radius=radius, color=color, fill=color, parent=st["overlay"])

def clear_draw_item(draw_id):
    if draw_id is not None and dpg.does_item_exist(draw_id):
        dpg.delete_item(draw_id)

def has_full_calibration(st):
    return all(k in st and st[k] is not None for k in ("x1","x1_val","x2","x2_val","y1","y1_val","y2","y2_val"))

def compute_mapping(st):
    (ix1, _), x1v = st["x1"], st["x1_val"]
    (ix2, _), x2v = st["x2"], st["x2_val"]
    (_, iy1), y1v = st["y1"], st["y1_val"]
    (_, iy2), y2v = st["y2"], st["y2_val"]

    if abs(ix2 - ix1) < 1e-9:
        raise ValueError("X calibration points have the same X position.")
    slope_x = (x2v - x1v) / (ix2 - ix1)
    offset_x = x1v - slope_x * ix1

    if abs(iy2 - iy1) < 1e-9:
        raise ValueError("Y calibration points have the same Y position.")
    slope_y = (y2v - y1v) / (iy2 - iy1)
    offset_y = y1v - slope_y * iy1

    st["slope_x"], st["offset_x"] = slope_x, offset_x
    st["slope_y"], st["offset_y"] = slope_y, offset_y
    return slope_x, offset_x, slope_y, offset_y

def image_to_data(st, ix, iy):
    x = st["slope_x"] * ix + st["offset_x"]
    y = st["slope_y"] * iy + st["offset_y"]
    return x, y

# ------------- DIGITIZER UI ACTIONS -------------

def set_mode(set_id, mode):
    st = digitizer.get(set_id)
    if not st: return
    st["mode"] = mode
    dpg.set_value(f"ModeLabel_{set_id}", f"Mode: {mode}")

def click_on_image(sender, app_data, user_data):
    set_id = user_data["set_id"]
    st = digitizer.get(set_id)
    if not st: return
    sx, sy = dpg.get_mouse_pos()
    loc = screen_to_image_xy(st["img_item"], st["img_w"], st["img_h"], sx, sy)
    if not loc:
        return
    ix, iy = loc

    mode = st["mode"]
    if mode == "Calibrate X - pick first":
        st["x1"] = (ix, iy)
        clear_draw_item(st.get("x1_id"))
        st["x1_id"] = draw_dot(set_id, ix, iy, color=(255, 64, 64, 255))  # red
        dpg.set_value(f"X1Label_{set_id}", f"X1 picked @ ({int(ix)}, {int(iy)}). Enter X1 value:")
        set_mode(set_id, "Calibrate X - enter X1 value")

    elif mode == "Calibrate X - pick second":
        st["x2"] = (ix, iy)
        clear_draw_item(st.get("x2_id"))
        st["x2_id"] = draw_dot(set_id, ix, iy, color=(64, 128, 255, 255))   # blue
        dpg.set_value(f"X2Label_{set_id}", f"X2 picked @ ({int(ix)}, {int(iy)}). Enter X2 value:")
        set_mode(set_id, "Calibrate X - enter X2 value")

    elif mode == "Calibrate Y - pick first":
        st["y1"] = (ix, iy)
        clear_draw_item(st.get("y1_id"))
        st["y1_id"] = draw_dot(set_id, ix, iy, color=(64, 220, 64, 255))    # green
        dpg.set_value(f"Y1Label_{set_id}", f"Y1 picked @ ({int(ix)}, {int(iy)}). Enter Y1 value:")
        set_mode(set_id, "Calibrate Y - enter Y1 value")

    elif mode == "Calibrate Y - pick second":
        st["y2"] = (ix, iy)
        clear_draw_item(st.get("y2_id"))
        st["y2_id"] = draw_dot(set_id, ix, iy, color=(240, 220, 64, 255))   # yellow
        dpg.set_value(f"Y2Label_{set_id}", f"Y2 picked @ ({int(ix)}, {int(iy)}). Enter Y2 value:")
        set_mode(set_id, "Calibrate Y - enter Y2 value")

    elif mode == "Pick Points":
        if not has_full_calibration(st) or "slope_x" not in st:
            print("finish calibration first.")
            return
        x, y = image_to_data(st, ix, iy)
        st["points"].append((ix, iy, x, y))
        pid = draw_dot(set_id, ix, iy, color=(255, 0, 0, 0), radius=3)  # white
        st["point_ids"].append(pid)
        # append to Data box and dataset
        data_tag = f"Data_{set_id}"
        old = dpg.get_value(data_tag) or ""
        line = f"{x:.6g}, {y:.6g}"
        new = (old + "\n" + line).strip() if old else line
        dpg.set_value(data_tag, new)
        resize_textbox(data_tag)
        add_rows_to_dataset(set_id, st["img_key"], [(x, y)])

def start_calibrate_x(sender, app_data, user_data):
    set_id = user_data["set_id"]
    st = digitizer.get(set_id); 
    if not st: return
    # reset X state + dots
    st["x1"] = st["x2"] = st["x1_val"] = st["x2_val"] = None
    clear_draw_item(st.get("x1_id")); st["x1_id"] = None
    clear_draw_item(st.get("x2_id")); st["x2_id"] = None
    dpg.set_value(f"X1Value_{set_id}", ""); dpg.set_value(f"X2Value_{set_id}", "")
    dpg.set_value(f"X1Label_{set_id}", "Click X1 (left tick) on the image")
    dpg.set_value(f"X2Label_{set_id}", "Click X2 (right tick) on the image")
    set_mode(set_id, "Calibrate X - pick first")

def confirm_x1_value(sender, app_data, user_data):
    set_id = user_data["set_id"]; st = digitizer.get(set_id)
    if not st or st.get("x1") is None: 
        print("Pick X1 on image first.")
        return
    try:
        st["x1_val"] = float(dpg.get_value(f"X1Value_{set_id}"))
        set_mode(set_id, "Calibrate X - pick second")
    except:
        print("enter a valid number for X1 value")

def confirm_x2_value(sender, app_data, user_data):
    set_id = user_data["set_id"]; st = digitizer.get(set_id)
    if not st or st.get("x2") is None: 
        print("Pick X2 on image first.")
        return
    try:
        st["x2_val"] = float(dpg.get_value(f"X2Value_{set_id}"))
        dpg.set_value(f"X1Label_{set_id}", "X axis done.")
        dpg.set_value(f"X2Label_{set_id}", "")
        try_finalize_mapping(set_id)
    except:
        print("enter a valid number for X2 value")

def start_calibrate_y(sender, app_data, user_data):
    set_id = user_data["set_id"]; st = digitizer.get(set_id)
    if not st: return
    st["y1"] = st["y2"] = st["y1_val"] = st["y2_val"] = None
    clear_draw_item(st.get("y1_id")); st["y1_id"] = None
    clear_draw_item(st.get("y2_id")); st["y2_id"] = None
    dpg.set_value(f"Y1Value_{set_id}", ""); dpg.set_value(f"Y2Value_{set_id}", "")
    dpg.set_value(f"Y1Label_{set_id}", "Click Y1 (bottom tick) on the image")
    dpg.set_value(f"Y2Label_{set_id}", "Click Y2 (top tick) on the image")
    set_mode(set_id, "Calibrate Y - pick first")

def confirm_y1_value(sender, app_data, user_data):
    set_id = user_data["set_id"]; st = digitizer.get(set_id)
    if not st or st.get("y1") is None: 
        print("Pick Y1 on image first.")
        return
    try:
        st["y1_val"] = float(dpg.get_value(f"Y1Value_{set_id}"))
        set_mode(set_id, "Calibrate Y - pick second")
    except:
        print("enter a valid number for Y1 value")

def confirm_y2_value(sender, app_data, user_data):
    set_id = user_data["set_id"]; st = digitizer.get(set_id)
    if not st or st.get("y2") is None:
        print("Pick Y2 on image first.")
        return
    try:
        st["y2_val"] = float(dpg.get_value(f"Y2Value_{set_id}"))
        dpg.set_value(f"Y1Label_{set_id}", "Y axis done.")
        dpg.set_value(f"Y2Label_{set_id}", "")
        try_finalize_mapping(set_id)
    except:
        print("enter a valid number for Y2 value")

def try_finalize_mapping(set_id):
    st = digitizer.get(set_id)
    if not st: return
    if has_full_calibration(st):
        try:
            compute_mapping(st)
            set_mode(set_id, "Pick Points")
            dpg.set_value(f"CalibStatus_{set_id}", "Calibration complete. Start clicking data points.")
        except Exception as e:
            dpg.set_value(f"CalibStatus_{set_id}", f"Calibration error: {e}")

def undo_last_point(sender, app_data, user_data):
    set_id = user_data["set_id"]; st = digitizer.get(set_id)
    if not st or not st["points"]:
        return
    st["points"].pop()
    if st["point_ids"]:
        last_id = st["point_ids"].pop()
        clear_draw_item(last_id)
    lines = [f"{x:.6g}, {y:.6g}" for (_,_,x,y) in st["points"]]
    tag = f"Data_{set_id}"
    dpg.set_value(tag, "\n".join(lines))
    resize_textbox(tag)
    print(f"[set {set_id}] removed last point. {len(st['points'])} remain.")

def clear_points(sender, app_data, user_data):
    set_id = user_data["set_id"]; st = digitizer.get(set_id)
    if not st: return
    st["points"].clear()
    for pid in st["point_ids"]:
        clear_draw_item(pid)
    st["point_ids"].clear()
    tag = f"Data_{set_id}"
    dpg.set_value(tag, "")
    resize_textbox(tag)
    print(f"[set {set_id}] cleared points.")

# ------------- SAVE CALLBACK -------------

def save_callback(sender, app_data, user_data):
    set_id = user_data["set_id"]; img_key = user_data["img_key"]
    data_text = dpg.get_value(f"Data_{set_id}") or ""
    xy_rows = parse_csv_like(data_text)
    add_rows_to_dataset(set_id, img_key, xy_rows)
    mem = image_memory.setdefault(img_key, {})
    for _, key in FIELDS:
        if dpg.get_value(f"Keep_{key}_{set_id}"):
            mem[key] = dpg.get_value(f"{key}_{set_id}") or ""

# ------------- FILE -> TAB CREATION -------------

def on_pick_file(sender, app_data):
    """Create a new Set tab with the image and digitizer controls."""
    global set_counter
    file_path = app_data.get("file_path_name")
    if not file_path:
        return

    img_key = os.path.basename(file_path)
    w, h, ch, data = dpg.load_image(file_path)
    tex_tag = f"Texture_{set_counter}"
    with dpg.texture_registry():
        dpg.add_static_texture(w, h, data, tag=tex_tag)

    if dpg.does_item_exist("WelcomeTab"):
        dpg.delete_item("WelcomeTab")

    with dpg.tab(label=f"Set {set_counter}: {img_key}", parent="TabBar"):
        # IMAGE
        img_item = dpg.add_image(tex_tag)

        # OVERLAY drawlist (on top of the image)
        overlay = dpg.add_drawlist(width=1, height=1)  # size ignored for absolute coords

        # Click handler
        with dpg.item_handler_registry(tag=f"Handler_{set_counter}"):
            dpg.add_item_clicked_handler(callback=click_on_image, user_data={"set_id": set_counter})
        dpg.bind_item_handler_registry(img_item, f"Handler_{set_counter}")

        # init digitizer state
        digitizer[set_counter] = {
            "img_w": w, "img_h": h, "texture": tex_tag, "mode": "Idle",
            "x1": None, "x2": None, "x1_val": None, "x2_val": None,
            "y1": None, "y2": None, "y1_val": None, "y2_val": None,
            "points": [], "point_ids": [],
            "x1_id": None, "x2_id": None, "y1_id": None, "y2_id": None,
            "img_item": img_item, "overlay": overlay, "img_key": img_key
        }

        # FIELDS
        for label, key in FIELDS:
            with dpg.group(horizontal=True):
                dpg.add_input_text(label=label, tag=f"{key}_{set_counter}", default_value=image_memory.get(img_key, {}).get(key, ""))
                dpg.add_checkbox(label="Keep", tag=f"Keep_{key}_{set_counter}", default_value=(key in image_memory.get(img_key, {})))

        # DATA text box
        dpg.add_input_text(label="Data", tag=f"Data_{set_counter}", multiline=True, tab_input=True, width=520, height=80)

        # ACTIONS
        with dpg.group(horizontal=True):
            dpg.add_button(label="Save (Add to Dataset)", callback=save_callback, user_data={"set_id": set_counter, "img_key": img_key})
            dpg.add_button(label="Export Dataset to Excel", callback=lambda s,a,u: export_to_excel())

        # DIGITIZER CONTROLS
        dpg.add_separator()
        dpg.add_text(f"Mode: Idle", tag=f"ModeLabel_{set_counter}")
        dpg.add_text("", tag=f"CalibStatus_{set_counter}")

        # X calibration row
        dpg.add_text("", tag=f"X1Label_{set_counter}")
        with dpg.group(horizontal=True):
            dpg.add_button(label="Start X Calibration", callback=start_calibrate_x, user_data={"set_id": set_counter})
            dpg.add_input_text(hint="X1 value", width=120, tag=f"X1Value_{set_counter}")
            dpg.add_button(label="Confirm X1", callback=confirm_x1_value, user_data={"set_id": set_counter})
        dpg.add_text("", tag=f"X2Label_{set_counter}")
        with dpg.group(horizontal=True):
            dpg.add_input_text(hint="X2 value", width=120, tag=f"X2Value_{set_counter}")
            dpg.add_button(label="Confirm X2", callback=confirm_x2_value, user_data={"set_id": set_counter})

        # Y calibration row
        dpg.add_spacer(height=6)
        dpg.add_text("", tag=f"Y1Label_{set_counter}")
        with dpg.group(horizontal=True):
            dpg.add_button(label="Start Y Calibration", callback=start_calibrate_y, user_data={"set_id": set_counter})
            dpg.add_input_text(hint="Y1 value", width=120, tag=f"Y1Value_{set_counter}")
            dpg.add_button(label="Confirm Y1", callback=confirm_y1_value, user_data={"set_id": set_counter})
        dpg.add_text("", tag=f"Y2Label_{set_counter}")
        with dpg.group(horizontal=True):
            dpg.add_input_text(hint="Y2 value", width=120, tag=f"Y2Value_{set_counter}")
            dpg.add_button(label="Confirm Y2", callback=confirm_y2_value, user_data={"set_id": set_counter})

        dpg.add_spacer(height=8)
        with dpg.group(horizontal=True):
            dpg.add_button(label="Pick Points Mode", callback=lambda s,a,u: set_mode(u["set_id"], "Pick Points"), user_data={"set_id": set_counter})
            dpg.add_button(label="Undo Last Point", callback=undo_last_point, user_data={"set_id": set_counter})
            dpg.add_button(label="Clear Points", callback=clear_points, user_data={"set_id": set_counter})

    set_counter += 1

# ------------- UI SETUP -------------

dpg.create_context()
dpg.create_viewport(title="Built-in Plot Digitizer (with dots)")
dpg.setup_dearpygui()

with dpg.window(label="File", width=860, height=120):
    with dpg.group(horizontal=True):
        dpg.add_button(label="Select Image", callback=lambda s,a,u: dpg.show_item("file_dialog_tag"))
        dpg.add_button(label="Export Dataset to Excel", callback=lambda s,a,u: export_to_excel())

with dpg.window(label="Workspace", width=900, height=600, pos=(20,130)):
    with dpg.tab_bar(tag="TabBar"):
        with dpg.tab(label="welcome", tag="WelcomeTab"):
            dpg.add_text("Load an image, calibrate axes, then click points.\n"
                         "Order: X1 left, X2 right; Y1 bottom, Y2 top.\n"
                         "Dots: X1🔴 X2🔵 Y1🟢 Y2🟡 Data⚪")

# File dialog
dpg.add_file_dialog(directory_selector=False, show=False, callback=on_pick_file, tag="file_dialog_tag", width=700, height=420)
dpg.add_file_extension(".png", parent="file_dialog_tag", color=(255, 255, 0, 255))
dpg.add_file_extension(".jpg", parent="file_dialog_tag", color=(255, 0, 255, 255))
dpg.add_file_extension(".jpeg", parent="file_dialog_tag", color=(255, 128, 0, 255))

dpg.show_viewport()
dpg.start_dearpygui()
dpg.destroy_context()
