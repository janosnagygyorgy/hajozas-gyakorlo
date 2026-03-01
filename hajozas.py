# %%
import urllib.request
import zipfile
import os
import pandas as pd
import tkinter as tk
from tkinter import ttk
import random
from PIL import Image, ImageTk


# %%
def download_zip(url, output_folder_name):
    zip_name = output_folder_name + ".zip"

    if not os.path.exists(output_folder_name):
        urllib.request.urlretrieve(url, zip_name)
        with zipfile.ZipFile(zip_name, "r") as zip_ref:
            zip_ref.extractall(output_folder_name)


print("Downloading zip files...")

download_zip(
    "https://vizsgakozpont.hu/uploads/2024/haj%C3%B3s_dokumentumok/haj%C3%B3z%C3%A1si_szab%C3%A1lyzat_belv%C3%ADzi_kedvtel%C3%A9si_2024_02_15.zip",
    "hsz",
)

download_zip(
    "https://vizsgakozpont.hu/uploads/2023/haj%C3%B3s_dokumentumok/Haj%C3%B3z%C3%A1si_ismeretek_kisg%C3%A9phaj%C3%B3_vitorl%C3%A1s_kishaj%C3%B3_2022.zip",
    "practice",
)

# %%
data = {
    "hsz": {
        "name": "Hajózási szabályzat",
        "root_dir": "./hsz/hajózási szabályzat belvízi kedvtelési 2024_02_15",
        "excel_file": "Belvízi_kedvtelési_HSz_2024_02_15.xlsx",
        "sheet_name": "2024_02_01_kérdések",
        "df": None,
    },
    "kisgephajo": {
        "name": "Kisgéphajó ismeretek",
        "root_dir": "./practice/Hajózási ismeretek smeretek kisgéphajó vitorlás kishajó 2022",
        "excel_file": "2022_Kisgephajo.xls",
        "sheet_name": "2022_kisgephajo",
        "df": None,
    },
    "vitorlas": {
        "name": "Vitorlás ismeretek",
        "root_dir": "./practice/Hajózási ismeretek smeretek kisgéphajó vitorlás kishajó 2022",
        "excel_file": "2022_Vitorlas_kishajo.xls",
        "sheet_name": "2022_Vitorlas_kishajo",
        "df": None,
    },
}


def get_df(name):
    file_path = os.path.join(data[name]["root_dir"], data[name]["excel_file"])
    sheet_name = data[name]["sheet_name"]

    return pd.read_excel(file_path, sheet_name=sheet_name)


print("Preparing datasets...")

df_hsz = get_df("hsz")
df_kisgephajo = get_df("kisgephajo")
df_vitorlas = get_df("vitorlas")


# %%
def restructure(row):
    correct = None
    incorrects = []
    for i in range(1, 4):
        is_correct = row[f"Válasz{i} helyes"] == "Igen"
        answer = row[f"Válasz{i}"]
        if is_correct:
            correct = answer
        else:
            incorrects.append(answer)

    return pd.Series([correct] + incorrects)


df_hsz[["Helyes válasz", "Rossz válasz", "Rossz válasz.1"]] = df_hsz.apply(
    restructure, axis=1
)
df_hsz.drop(
    columns=[
        "Válasz1",
        "Válasz1 helyes",
        "Válasz2",
        "Válasz2 helyes",
        "Válasz3",
        "Válasz3 helyes",
        "Eredeti csatolás 1",
    ],
    inplace=True,
)
df_hsz.rename(columns={"ÚJ SORSZÁM": "Szám"}, inplace=True)


df_kisgephajo.drop(
    columns=[
        "Unnamed: 5",
        "Unnamed: 7",
        "Kérdés 2017",
        "Helyes válasz 2017",
        "Rossz válasz 2017",
        "Rossz válasz 2017.1",
    ],
    inplace=True,
)

df_vitorlas.drop(
    columns=[
        "Kérdés.1",
        "Helyes válasz.1",
        "Rossz válasz.2",
        "Rossz válasz.3",
        "Kép.1",
        "Unnamed: 7",
    ],
    inplace=True,
)

data["hsz"]["df"] = df_hsz
data["kisgephajo"]["df"] = df_kisgephajo
data["vitorlas"]["df"] = df_vitorlas

assert set(df_hsz.columns) == set(df_kisgephajo.columns) == set(df_vitorlas.columns)


# %%
class MainApp(tk.Tk):
    def __init__(
        self,
        data,
    ):
        super().__init__()
        self.geometry("1000x500")
        self.title("Hajózás vizsga gyakorló")
        self.menu = tk.Menu(self)
        self.menu.add_command(label="Menü", command=self.transition_to_menu)
        self.menu.add_command(label="Befejezés", command=self.transition_to_finish)
        self.menu.add_command(label="Kilépés", command=self.destroy)
        self.config(menu=self.menu)
        self.container = tk.Frame(self)
        self.container.pack()

        self.data = data

        self.images_root = None
        self.selected_df = None
        self.selected_df_name = tk.StringVar(value="Válassz témát")
        self.selected_df_value = tk.StringVar(value="")

        self.bind("<KeyPress>", self.handle_keypress)
        self.state = "INIT"
        self.next_state()

    def handle_keypress(self, e: tk.Event):
        if e.keycode == 13:  # Enter
            self.next_state()
        elif (e.keycode >= 49 and e.keycode <= 58) or (
            e.keycode >= 97 and e.keycode <= 105
        ):  # Numbers 1-9 (number row/numpad)
            index = int(e.char) - 1
            self.select_radio_button(index)
        elif e.keycode == 38:  # Up
            if self.state != "ANSWERING":
                return
            index = self.selected_answer_index
            index = (
                (index - 1) % self.n_answer_options
                if index >= 0
                else (self.n_answer_options - 1)
            )
            self.select_radio_button(index)
        elif e.keycode == 40:  # Down
            if self.state != "ANSWERING":
                return
            index = (self.selected_answer_index + 1) % self.n_answer_options
            self.select_radio_button(index)

    def df_generator(self):
        for _, row in self.selected_df.iterrows():
            yield row

    def show_menu(self):
        self.clear_container()
        frame = tk.Frame(self.container)
        frame.pack()

        menubutton = tk.Menubutton(
            frame,
            textvariable=self.selected_df_name,
            borderwidth=1,
            relief="raised",
            indicatoron=True,
        )
        menu = tk.Menu(menubutton, tearoff=False)
        menubutton.config(menu=menu)

        for key in self.data.keys():
            menu.add_radiobutton(
                label=self.data[key]["name"],
                variable=self.selected_df_name,
                command=lambda k=key: self.selected_df_value.set(k),
            )

        menubutton.pack()
        tk.Button(frame, text="Következő", command=self.next_state).pack()

    def show_next_question(self):
        self.clear_container()
        self.current_answer = tk.StringVar(value="-1")

        frame = tk.Frame(self.container)
        frame.pack()

        question_row = next(self.question_generator)
        question = question_row["Kérdés"]
        answers = [
            question_row["Helyes válasz"],
            question_row["Rossz válasz"],
            question_row["Rossz válasz.1"],
        ]
        random.shuffle(answers)
        self.correct_answer = question_row["Helyes válasz"]
        image_name = question_row["Kép"]

        tk.Label(
            frame,
            text=f"{self.selected_df_name.get()} ({len(self.selected_df)} kérdés)",
            font=("Helvetica", 11),
        ).pack()
        ttk.Separator(frame, orient="horizontal").pack(fill="x", pady=10)
        tk.Label(frame, text=question, wraplength=600).pack()

        try:
            if not pd.isna(image_name):
                img = Image.open(os.path.join(self.images_root, image_name))
                new_image_height = 250
                resize_ratio = new_image_height / img.height
                img = img.resize(
                    (int(img.width * resize_ratio), int(img.height * resize_ratio))
                )
                img = ImageTk.PhotoImage(image=img)

                panel = tk.Label(frame, image=img)
                panel.image = img
                panel.pack()
        except:
            print(
                f"ERROR: could not load image {os.path.join(self.images_root, image_name)}."
            )

        self.answer_radio_buttons = []
        self.n_answer_options = 0
        for answer in answers:
            if pd.isna(answer):
                continue

            self.n_answer_options += 1
            answer_radio_button = tk.Radiobutton(
                frame,
                text=answer,
                value=answer,
                variable=self.current_answer,
                disabledforeground="black",
            )
            self.answer_radio_buttons.append(answer_radio_button)
            answer_radio_button.pack()

        tk.Button(frame, text="Következő", command=self.next_state).pack()
        self.points_label = tk.Label(
            frame, text=f"{self.n_correct_answers}/{self.n_answers}"
        )
        self.points_label.pack()

    @property
    def selected_answer_index(self):
        if self.state != "ANSWERING":
            return -1
        for i, answer_radio_button in enumerate(self.answer_radio_buttons):
            if answer_radio_button.cget("value") == self.current_answer.get():
                return i
        return -1

    def select_radio_button(self, index):
        if self.state != "ANSWERING":
            return
        if index < 0 or index >= len(self.answer_radio_buttons):
            return

        self.answer_radio_buttons[index].select()

    def check_and_highlight_answer(self):
        if self.current_answer.get() == self.correct_answer:
            self.n_correct_answers += 1
        self.n_answers += 1

        for answer_radio_button in self.answer_radio_buttons:
            answer_radio_button.config(state="disabled")
            if answer_radio_button.cget("value") == self.correct_answer:
                answer_radio_button.config(bg="green")
            else:
                answer_radio_button.config(bg="red")
        self.points_label.config(text=f"{self.n_correct_answers}/{self.n_answers}")

    def show_finish_screen(self):
        self.clear_container()
        frame = tk.Frame(self.container)
        frame.pack()

        tk.Label(
            frame,
            text=f"Végső pontszám: {self.n_correct_answers}/{self.n_answers} ({0 if self.n_answers == 0 else self.n_correct_answers/self.n_answers*100:.0f}%)",
        ).pack()
        tk.Button(frame, text="Következő", command=self.next_state).pack()

    def transition_to_menu(self):
        self.state = "MENU"
        self.show_menu()

    def transition_to_finish(self):
        if not (self.state == "ANSWERING" or self.state == "CHECKING"):
            return
        self.state = "FINISHED"
        self.show_finish_screen()

    def next_state(self):
        if self.state == "INIT":
            self.transition_to_menu()

        elif self.state == "MENU":
            self.n_correct_answers = 0
            self.n_answers = 0
            self.points_label = None

            selected_value = self.selected_df_value.get()
            if selected_value == "":
                return
            self.selected_df = self.data[selected_value]["df"].sample(frac=1)
            self.images_root = self.data[selected_value]["root_dir"]

            self.question_generator = self.df_generator()

            self.state = "ANSWERING"
            self.show_next_question()

        elif self.state == "ANSWERING":
            self.state = "CHECKING"
            self.check_and_highlight_answer()

        elif self.state == "CHECKING":
            try:
                self.state = "ANSWERING"
                self.show_next_question()
            except StopIteration:
                self.state = "FINISHED"
                self.show_finish_screen()

        elif self.state == "FINISHED":
            self.state = "MENU"
            self.show_menu()

    def clear_container(self):
        for widget in self.container.winfo_children():
            widget.destroy()


print("Starting app...")


root = MainApp(data)
root.mainloop()
