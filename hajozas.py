# %%
import urllib.request
import zipfile
import os
import pandas as pd
import numpy as np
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
df_vitorlas.loc[df_vitorlas["Kép"] == 0, "Kép"] = np.nan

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
        self.menu.add_command(
            label="Menü", command=lambda: self.transition_to_state("MENU")
        )
        self.menu.add_command(
            label="Befejezés", command=lambda: self.transition_to_state("FINISHED")
        )
        self.menu.add_command(label="Kilépés", command=self.destroy)
        self.config(menu=self.menu)
        self.container = tk.Frame(self)
        self.container.pack()

        self.data = data

        self.selected_df_name = tk.StringVar(
            value="Válassz témát"
        )  # only used to display user-facing options in the main menu
        self.selected_df_value = tk.StringVar(
            value=""
        )  # the actual values (not visible to the user) that the menu selects
        self.questions_limit = tk.StringVar(value="")

        self.bind("<KeyPress>", self.handle_keypress)

        self.transition_to_state("MENU")

    def handle_keypress(self, e: tk.Event):
        if e.keycode == 13:  # Enter
            if self.state == "MENU":
                self.transition_to_state("ANSWERING")
            elif self.state == "ANSWERING":
                self.check_or_next_question()
            elif self.state == "FINISHED":
                self.transition_to_state("MENU")
        elif e.keycode == 37:  # Left arrow
            if self.state == "ANSWERING":
                self.show_previous_question()
        elif e.keycode == 39:  # Right arrow
            if self.state == "ANSWERING":
                self.check_or_next_question()
        elif (e.keycode >= 49 and e.keycode <= 58) or (
            e.keycode >= 97 and e.keycode <= 105
        ):  # Numbers 1-9 (number row/numpad)
            if self.state != "ANSWERING":
                return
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
        elif e.keycode == 27:  # Escape
            if self.state != "ANSWERING":
                return
            self.transition_to_state("FINISHED")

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
                command=lambda key=key: self.selected_df_value.set(key),
            )

        menubutton.grid(row=0, column=0, columnspan=2)

        tk.Label(frame, text="Kérdés limit:").grid(row=1, column=0)
        tk.Entry(frame, textvariable=self.questions_limit).grid(row=1, column=1)

        tk.Button(
            frame,
            text="Következő",
            command=lambda: self.transition_to_state("ANSWERING"),
        ).grid(row=2, column=0, columnspan=2)

    def show_question(self, question_idx):
        if question_idx < 0 or question_idx >= len(self.questions):
            return

        self.clear_container()
        self.current_question_idx = question_idx
        self.current_answer = tk.StringVar(value="-1")

        frame = tk.Frame(self.container)
        frame.pack()

        question = self.questions[question_idx]
        answers = self.answer_options[question_idx]
        image_filename = self.image_filenames[question_idx]

        tk.Label(
            frame,
            text=f"{self.selected_df_name.get()} ({len(self.questions) if self.questions_limit.get() == '' else min(int(self.questions_limit.get()), len(self.questions))} kérdés)",
            font=("Helvetica", 11),
        ).pack()
        ttk.Separator(frame, orient="horizontal").pack(fill="x", pady=10)
        tk.Label(frame, text=f"{question_idx+1}. {question}", wraplength=600).pack()

        if not pd.isna(image_filename):
            try:
                img = Image.open(os.path.join(self.images_root, image_filename))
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
                    f"ERROR: could not load image {os.path.join(self.images_root, image_filename)}."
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
                wraplength=600,
                disabledforeground="black",
            )
            self.answer_radio_buttons.append(answer_radio_button)
            answer_radio_button.pack()

        if self.is_question_checked(self.current_question_idx):
            for answer_radio_button in self.answer_radio_buttons:
                if (
                    answer_radio_button.cget("value")
                    == self.user_answers[self.current_question_idx]
                ):
                    answer_radio_button.select()
            self.highlight_answer()

        tk.Button(
            frame,
            text="Következő",
            command=self.check_or_next_question,
        ).pack()
        tk.Button(frame, text="Előző", command=self.show_previous_question).pack()
        self.points_label = tk.Label(
            frame, text=f"{self.n_correct_answers}/{self.n_answers}"
        )
        self.points_label.pack()

    def show_overview(self):
        # TODO: create overview screen
        pass

    def show_finish_screen(self):
        self.clear_container()
        frame = tk.Frame(self.container)
        frame.pack()

        tk.Label(
            frame,
            text=f"Végső pontszám: {self.n_correct_answers}/{self.n_answers} ({0 if self.n_answers == 0 else self.n_correct_answers/self.n_answers*100:.0f}%)",
        ).pack()
        tk.Button(
            frame, text="Következő", command=lambda: self.transition_to_state("MENU")
        ).pack()

        # TODO: create overview of user answers

    def is_question_checked(self, question_idx):
        return question_idx < self.n_answers

    def check_or_next_question(self):
        if self.is_question_checked(self.current_question_idx):
            if self.current_question_idx >= (
                len(self.questions) - 1
                if self.questions_limit.get() == ""
                else min(int(self.questions_limit.get()) - 1, len(self.questions) - 1)
            ):
                self.transition_to_state("FINISHED")
            else:
                self.show_next_question()
        else:
            self.check_and_highlight_answer()

    def show_next_question(self):
        self.show_question(self.current_question_idx + 1)

    def show_previous_question(self):
        self.show_question(self.current_question_idx - 1)

    def check_and_highlight_answer(self):
        self.check_answer()
        self.highlight_answer()
        self.display_points()

    def check_answer(self):
        self.user_answers.append(self.current_answer.get())
        correct_answer = self.correct_answers[self.current_question_idx]
        if self.current_answer.get() == correct_answer:
            self.n_correct_answers += 1
        self.n_answers += 1

    def highlight_answer(self):
        correct_answer = self.correct_answers[self.current_question_idx]
        for answer_radio_button in self.answer_radio_buttons:
            answer_radio_button.config(state="disabled")
            if answer_radio_button.cget("value") == correct_answer:
                answer_radio_button.config(bg="lightgreen")
            else:
                answer_radio_button.config(bg="lightcoral")

    def display_points(self):
        self.points_label.config(text=f"{self.n_correct_answers}/{self.n_answers}")

    def transition_to_state(self, state):
        if state == "ANSWERING":
            self.n_correct_answers = 0
            self.n_answers = 0
            self.user_answers = []
            self.current_question_idx = 0
            self.points_label = None

            selected_df_value = self.selected_df_value.get()
            questions_limit = self.questions_limit.get()
            if (
                selected_df_value == ""
                or (not str.isdigit(questions_limit) and questions_limit != "")
                or (str.isdigit(questions_limit) and int(questions_limit) < 1)
            ):
                return

            df = self.data[selected_df_value]["df"].sample(frac=1)
            (
                self.questions,
                self.answer_options,
                self.correct_answers,
                self.image_filenames,
            ) = self.create_question_lists(df)

            self.images_root = self.data[selected_df_value]["root_dir"]

            self.state = "ANSWERING"
            self.show_question(self.current_question_idx)

        elif state == "MENU":
            if self.state == "MENU":
                return
            self.state = "MENU"
            self.show_menu()

        elif state == "FINISHED":
            if self.state == "FINISHED":
                return
            self.state = "FINISHED"
            self.show_finish_screen()
            if not (self.state == "ANSWERING" or self.state == "CHECKING"):
                return

    def create_question_lists(self, df):
        questions = []
        answer_options = []
        correct_answers = []
        image_filenames = []
        for _, row in df.iterrows():
            question = row["Kérdés"]
            correct_answer = row["Helyes válasz"]
            answers = [
                correct_answer,
                row["Rossz válasz"],
                row["Rossz válasz.1"],
            ]
            random.shuffle(answers)
            image_filename = row["Kép"]

            questions.append(question)
            answer_options.append(answers)
            correct_answers.append(correct_answer)
            image_filenames.append(image_filename)

        return questions, answer_options, correct_answers, image_filenames

    @property
    def selected_answer_index(self):
        if self.state != "ANSWERING":
            return -1
        answer_options = self.answer_options[self.current_question_idx]
        for i, answer_option in enumerate(
            filter(lambda x: not pd.isna(x), answer_options)
        ):
            if answer_option == self.current_answer.get():
                return i
        return -1

    def select_radio_button(self, index):
        if (
            index < 0
            or index >= len(self.answer_radio_buttons)
            or self.is_question_checked(self.current_question_idx)
        ):
            return
        self.answer_radio_buttons[index].select()

    def clear_container(self):
        for widget in self.container.winfo_children():
            widget.destroy()


print("Starting app...")


root = MainApp(data)
root.mainloop()
