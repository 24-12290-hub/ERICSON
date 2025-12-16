import tkinter as tk
from tkinter import messagebox
from openpyxl import Workbook


# RECIPE DATA
recipes = {
    "Chicken Adobo": {
        "ingredients": [
            "Chicken",
            "Soy Sauce",
            "Vinegar",
            "Garlic",
            "Bay Leaves",
            "Pepper",
            "Oil"
        ],
        "steps": [
            "Heat oil in a pan.",
            "Sauté garlic.",
            "Add chicken and cook until brown.",
            "Add soy sauce and vinegar.",
            "Add bay leaves and pepper.",
            "Simmer for 25 minutes.",
            "Serve hot."
        ]
    },
    "Fried Rice": {
        "ingredients": [
            "Cooked rice",
            "Egg",
            "Garlic",
            "Soy sauce",
            "Oil"
        ],
        "steps": [
            "Heat oil in pan.",
            "Cook egg and set aside.",
            "Sauté garlic.",
            "Add rice and soy sauce.",
            "Add egg and mix well.",
            "Serve hot."
        ]
    }
}


# MAIN WINDOW
root = tk.Tk()
root.title("Cooking Recipe Generator")
root.geometry("800x500")
root.configure(bg="white")


# FUNCTIONS
def show_recipes():
    start_frame.pack_forget()
    recipe_frame.pack(fill="both", expand=True)

def generate_recipe():
    choice = recipe_var.get()

    if choice == "Select Recipe":
        messagebox.showwarning("Warning", "Please select a recipe!")
        return

    ingredients_box.delete(1.0, tk.END)
    steps_box.delete(1.0, tk.END)

    for ing in recipes[choice]["ingredients"]:
        ingredients_box.insert(tk.END, "- " + ing + "\n")

    for step in recipes[choice]["steps"]:
        steps_box.insert(tk.END, step + "\n")

def export_to_excel():
    choice = recipe_var.get()

    if choice == "Select Recipe":
        messagebox.showwarning("Warning", "Please select a recipe first!")
        return

    wb = Workbook()
    ws = wb.active
    ws.title = "Recipe"

    ws["A1"] = "Recipe Name"
    ws["B1"] = choice

    ws["A3"] = "Ingredients"
    row = 4
    for ing in recipes[choice]["ingredients"]:
        ws[f"A{row}"] = ing
        row += 1

    ws["C3"] = "Steps"
    row = 4
    for step in recipes[choice]["steps"]:
        ws[f"C{row}"] = step
        row += 1

    wb.save("recipe.xlsx")
    messagebox.showinfo("Success", "Recipe saved to recipe.xlsx")


# START FRAME
start_frame = tk.Frame(root, bg="white")
start_frame.pack(fill="both", expand=True)

tk.Label(
    start_frame,
    text="COOKING RECIPE GENERATOR",
    font=("Arial", 20, "bold"),
    bg="white"
).pack(pady=50)

tk.Label(
    start_frame,
    text="Your Automatic Guide to Cooking Recipes",
    font=("Arial", 11),
    bg="white"
).pack(pady=10)

tk.Button(
    start_frame,
    text="START",
    font=("Arial", 12, "bold"),
    width=15,
    command=show_recipes
).pack(pady=30)


# RECIPE FRAME
recipe_frame = tk.Frame(root, bg="white")

tk.Label(
    recipe_frame,
    text="Select Recipe",
    font=("Arial", 16, "bold"),
    bg="white"
).pack(pady=20)

recipe_var = tk.StringVar(value="Select Recipe")
tk.OptionMenu(recipe_frame, recipe_var, *recipes.keys()).pack()

tk.Button(
    recipe_frame,
    text="Generate Recipe",
    font=("Arial", 11),
    command=generate_recipe
).pack(pady=10)

tk.Button(
    recipe_frame,
    text="Export to Excel",
    font=("Arial", 11),
    command=export_to_excel
).pack(pady=5)


# OUTPUT AREA
output_frame = tk.Frame(recipe_frame, bg="white")
output_frame.pack(pady=10)

tk.Label(output_frame, text="Ingredients", font=("Arial", 13, "bold"), bg="white").grid(row=0, column=0, padx=20)
tk.Label(output_frame, text="Steps", font=("Arial", 13, "bold"), bg="white").grid(row=0, column=1, padx=20)

ingredients_box = tk.Text(output_frame, width=30, height=10)
ingredients_box.grid(row=1, column=0, padx=20)

steps_box = tk.Text(output_frame, width=40, height=10)
steps_box.grid(row=1, column=1, padx=20)


# RUN APP
root.mainloop()
