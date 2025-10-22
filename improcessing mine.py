
import dearpygui.dearpygui as dpg
import openpyxl
import os
import webbrowser

dpg.create_context()

# all rows live here until you export
dataset = []

# used for naming each new tab like "set 1", "set 2", etc.
set_counter = 1

# web digitizer link
url = "https://web.eecs.utk.edu/~dcostine/personal/PowerDeviceLib/DigiTest/index.html"

# remember field values per image name so you don't retype the same stuff
# structure: { "image_basename.png": {"Source": "...", "Fluids": "...", ...} }
image_memory = {}

# (label, key)
FIELDS = [
    ("Source", "Source"),
    ("Fluids", "Fluids"),
    ("Diameter(mm)", "Diameter"),
    ("G(kg/m2-s)", "G"),
    ("q(kW/m2-s)", "q"),
    ("HTCmethod", "HTCmethod"),
    ("Heat", "Heat"),
]


def resize_textbox(sender, app_data, user_data):
    """auto-grow the multiline data box based on how many lines you pasted."""
    tag = user_data  # this is the Data_* tag
    text = dpg.get_value(tag) or ""
    lines = text.count("\n") + 1
    # cap the height so it doesn't take over the window
    new_height = min(30 * lines, 200)
    dpg.configure_item(tag, height=new_height)


def go_to_site(sender, app_data, user_data):
    """open the helper site in your default browser."""
    webbrowser.open(url)


def save_callback(sender, app_data, user_data):
    """
    collect rows from the data box and push them into the global dataset.
    also: if a field's "keep" box is on, remember that value for this image so the next tab for the same image auto-fills.
    expected data format per line: "x, y" (numbers). anything else gets skipped.
    """
    global dataset, image_memory

    set_id = user_data["set_id"]
    img_key = user_data["img_key"]   # image basename (used as memory key)

    # grab all the text inputs for this set
    values = {}
    for _, key in FIELDS:
        values[key] = dpg.get_value(f"{key}_{set_id}") or ""

    # parse the multiline box into clean lines
    data_text = dpg.get_value(f"Data_{set_id}") or ""
    data_lines = [line.strip() for line in data_text.splitlines() if line.strip()]

    added_rows = 0
    for line in data_lines:
        try:
            # split on comma, trim, cast to floats
            x_str, y_str = line.split(",")
            x_val = float(x_str.strip())
            y_val = float(y_str.strip())
            # pack a row: metadata first, then x,y, then the rest
            dataset.append([
                values["Source"], values["Fluids"], set_id, values["Diameter"],
                x_val, y_val,
                values["G"], values["q"], values["HTCmethod"], values["Heat"]
            ])
            added_rows += 1
        except ValueError:
            # if the line isn't "x, y" just ignore it and move on
            print(f"skipping invalid line: {line}")

    print(f"[set {set_id}] added {added_rows} rows. dataset now has {len(dataset)} rows.")

    # update per-image memory for fields whose keep box is checked
    mem = image_memory.setdefault(img_key, {})
    for _, key in FIELDS:
        keep_tag = f"Keep_{key}_{set_id}"
        if dpg.get_value(keep_tag):
            mem[key] = values[key]  # remember this field's value for this image
    # small quality-of-life: if a field is remembered, the checkbox will show up checked next time


def export_to_excel():
    """
    dump the dataset to an excel file (single sheet named "results").
    edit the save_path below if you want it somewhere else.
    """
    if not dataset:
        print("dataset is empty. nothing to export.")
        return

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Results"

    # header row
    ws.append([
        "Source", "Fluids", "Set", "Diameter(mm)",
        "X", "Y", "G(kg/m2-s)", "q(kW/m2-s)", "HTCmethod", "Heat"
    ])

    # data rows
    for row in dataset:
        ws.append(row)

    save_path = "C:/Users/bekiv/Downloads/test_excel.xlsx"
    wb.save(save_path)
    print(f"exported {len(dataset)} rows to {save_path}")


def callback(sender, app_data):
    """
    when you pick an image, we:
    - load it as a texture
    - open a new tab labeled like "set n: <image_name>"
    - prefill any remembered field values for this exact image name
    """
    global set_counter, image_memory

    file_path = app_data.get("file_path_name")
    if not file_path:
        return

    # use the file's basename (e.g., foo.png) as the memory key
    img_key = os.path.basename(file_path)

    width, height, channels, data = dpg.load_image(file_path)
    texture_tag = f"Texture_{set_counter}"
    with dpg.texture_registry():
        dpg.add_static_texture(width, height, data, tag=texture_tag)

    # clean up the welcome tab once the first image is loaded
    if dpg.does_item_exist("WelcomeTab"):
        dpg.delete_item("WelcomeTab")

    # pull any saved defaults for this image
    mem = image_memory.get(img_key, {})

    with dpg.tab(label=f"Set {set_counter}: {img_key}", parent="TabBar"):
        dpg.add_image(texture_tag)

        # for each field, show an input and a keep checkbox on the same row
        for label, key in FIELDS:
            with dpg.group(horizontal=True):
                dpg.add_input_text(
                    label=label,
                    tag=f"{key}_{set_counter}",
                    default_value=mem.get(key, "")
                )
                dpg.add_checkbox(
                    label="Keep",
                    tag=f"Keep_{key}_{set_counter}",
                    default_value=(key in mem)
                )

        # paste x,y pairs here, one per line
        dpg.add_input_text(
            label="Data",
            tag=f"Data_{set_counter}",
            multiline=True,
            tab_input=True,
            width=500,
            height=60,
            default_value="",
            callback=resize_textbox,
            user_data=f"Data_{set_counter}"
        )

        # buttons: save to dataset, export, and quick link
        dpg.add_button(
            label="Save (Add to Dataset)",
            callback=save_callback,
            user_data={"set_id": set_counter, "img_key": img_key}
        )
        dpg.add_button(label="Export Dataset to Excel", callback=export_to_excel)
        dpg.add_button(label="Web Plot Digitalizer ", callback=go_to_site)

    set_counter += 1  # next set number


# set picture but its dynamic since cant predict the size of picture so no set size
dpg.add_file_dialog(
    directory_selector=False,
    show=False,
    callback=callback,
    tag="file_dialog_tag",
    width=700,
    height=400
)
dpg.add_file_extension(".png", parent="file_dialog_tag", color=(255, 255, 0, 255))
dpg.add_file_extension(".jpg", parent="file_dialog_tag", color=(255, 0, 255, 255))


def open_file_dialog():
    """show the file picker."""
    dpg.show_item("file_dialog_tag")


with dpg.window(label="file selector", width=800, height=300):
    dpg.add_button(label="file selector", callback=open_file_dialog)

with dpg.window(label="primary window", tag="PrimaryWindow", pos=(300, 100), width=650, height=520):
    with dpg.tab_bar(tag="TabBar"):
        with dpg.tab(label="welcome", tag="WelcomeTab"):
            dpg.add_text("no image loaded yet. use the file selector to begin.")

# run the app
# title
dpg.create_viewport(title="imagine")
dpg.setup_dearpygui()
dpg.show_viewport()
dpg.start_dearpygui()
dpg.destroy_context()
