# This program will be handled in fucntions to make debugging, adding and modifying much easier in the future
# Green comments are meant to describe the code found immediatley below the line of code or to the left!
# Shrek
# 12/06/2026

# Import the libraries, or functions learned throughout the semester
import openpyxl as yxl
import numpy as np
import matplotlib.pyplot as plt
from numpy.polynomial import Polynomial as poly
from terminalCLS import cls

# Clear the terminal after every re-run
cls()


def load_work_book():
    """
    We will start by loading in our workbook
    This function takes no arguments and has one singular return variable
    """
    workbook = yxl.load_workbook("Car Data final.xlsx")

    return workbook

def load_menu():
    """
    We will load a menu so the user can see the planets they wish to choose
    This function takes no arguments and has one singular return variable
    """
    print("*" * 60)
    print("\t\t\tPLANETS\n")
    print("*" * 60)

    print("Choose the Planets:\n")
    print("1. Earth\n2. Mars\n3. Erid\n4. Pluto\n5. No more planets\n")

    print("*" * 60)
    choice = int(input("Choose the planets: "))

    return choice

def choice_selection(choice):
    """
    We will pass the users choice to initialize our while loop
    This function takes one argument called choice from our previous 
    function above and has one singular return variable which is a 
    list containing our users selected planets
    """
    choice_list = []
    while choice != 5: 
        if choice <= 0 or choice > 5:
            choice = float(input("Invalid selection please input a number between (1-4)\n(5) to exit: "))
            if choice > 0 and choice <= 5:
                if choice == 5 and len(choice_list) < 1:
                    choice_list.append(choice)
                    choice = float(input("No planets selected yet do you wish to continue?\n(5) Yes or select a planet: "))
                elif choice == 5 and len(choice_list) >= 1:
                    choice_list = list(set(choice_list))
                    choice = float(input(f"Do you wish to continue with the selected planets {choice_list}? NO select more planets (1-4)\n(5) Yes: "))
            else:
                choice = float(input("Invalid selection please input a number between 1-5: "))
        else:
            choice_list.append(choice)
            choice = float(input("Choose the Planets: "))

    return choice_list

def match_case(choice_list, workbook):
    """
    We will pass the users choice list and our workbook from our 
    very first funciton.
    This function takes two arguments called choice_list, workbook from our previous 
    functions above and has two return variables which are two 
    lists containing the names of our planets and our selected sheets from our excel workbook
    """
    sheet_list = []
    planet_list = []
    # This will makes our choice list go in order from smallest to largest as well as removing 
    # any duplicates as we do not want multiple data sets from the same planet
    choice_list = list(set(choice_list))

    for i in choice_list:
        match i:
            case 1:
                sheet = workbook["EARTH"]
                sheet_list.append(sheet)
                planet_list.append("EARTH")
            case 2:
                sheet = workbook["MARS"]
                sheet_list.append(sheet)
                planet_list.append("MARS")
            case 3:
                sheet = workbook["ERID"]
                sheet_list.append(sheet)
                planet_list.append("ERID")
            case 4:
                sheet = workbook["PLUTO"]
                sheet_list.append(sheet)
                planet_list.append("PLUTO")

    return sheet_list, planet_list

def collect_data(sheet_list, planet_list):
    """
    We will pass the users sheet list and our planet list from our 
    previous functions.
    This function takes two arguments called choice_list, and workbook from our previous 
    functions above and has three return variables which are three lists containg the 
    omega and Te values, gear ratio, units, and test values for later calculations and plotting.
    """
    list_omega_Te = []
    list_dict_v_t = []
    list_gear_ratio = []
    for sheet, planet in zip(sheet_list, planet_list):
        symbol_test = sheet["B12:C26"] 
        gear_ratios = sheet["B4:B8"] 
        Te_test = sheet["G4:G57"]
        omega_e_test = sheet["F4:F57"]
        dictionary_s_t = {}
        list_g_r = []
        Te_test_values = [] 
        omega_e_test_values = []
        # This loop will access the values using a dictionary where the "v", "slope", and so on are the key values
        # and the number will be the value according to the key value
        for i, j in symbol_test:
            dictionary_s_t[i.value] = j.value

        for i in gear_ratios:
            for j in i:
                list_g_r.append(j.value)

        for i, j in zip(Te_test, omega_e_test): 
            for l, n in zip(i, j): 
                omega_e_test_values.append(n.value)
                Te_test_values.append(l.value)

        list_omega_Te.append(planet) # 0
        list_dict_v_t.append(dictionary_s_t) 
        list_gear_ratio.append(list_g_r) 
        list_omega_Te.append(omega_e_test_values) # 1
        list_omega_Te.append(Te_test_values) # 2
    # We must collect the data for the selected planets in these lists as we do not want to save or place any data into the Excel sheets
    # later on.
    return list_omega_Te, list_gear_ratio, list_dict_v_t

def check_for_negative(list_dict_v_t, planet_list, workbook, sheet_list):
    """
    This function takes 4 arguments and will check to see if the values on the excel sheet are negative
    it will have no return values instead it will update any changes to the Excel sheet so that the value(s) 
    are made on it and changed accordingly. The new value the user inputs will also be replaced in the dictionary.
    """
    for i, curr in enumerate(list_dict_v_t):
        # Access every key and value to check whether the current value is negative
        for j, k in zip(list_dict_v_t[i].keys(), list_dict_v_t[i].values()):
            if k < 0:
                new_value = float(input(f"In {planet_list[i]} data {j} is negative please input a value greater than 0: "))
                while new_value < 0:
                    new_value = float(input(f"In {planet_list[i]} data {j} is still negative please input a value greater than 0: "))
                curr[j] = new_value
                for cell in range(12, 27):
                    if sheet_list[i][f"B{cell}"].value == j:
                        sheet_list[i][f"C{cell}"].value = new_value
    workbook.save("Car Data final.xlsx")

def check_gear_ratios(list_gear_ratio, planet_list, sheet_list, workbook):
    """
    This function will take 4 arguments and do a very similar check of the value in the Excel sheet and make the changes
    to it accordingly. 
    This function will return no values and instead replace any values in the Excel sheet and update the list for gear ratios.
    """
    for i, curr in enumerate(list_gear_ratio):
        for j, k in enumerate(curr):
            if k <= 0:
                new_value = float(input(f"In {planet_list[i]} gear {j + 1} is negative please input a value greater than 0: "))
                while new_value <= 0:
                    new_value = float(input(f"In {planet_list[i]} gear {j + 1} is still negative please input a value greater than 0: "))
                curr[j] = new_value
                sheet_list[i][f"B{j + 4}"].value = new_value
    workbook.save("Car Data final.xlsx")


def plot_dyno(planet_list, list_omega_Te):
    """
    This funciton takes 2 arguments and will plot our dyno for our car
    we pass the list for each of the planets selected along with the omega and Te values.
    This function will return a fx_list as we will need it later on in the program.
    """
    fx_list = []
    figure_4 = plt.figure(4)
    for i, planet in enumerate(planet_list):
        # Only make the subplot contain the amount of planets our list contains
        # and because indexing starts at 0 we need to add one to avoid the program from crashing
        plt.subplot(1, len(planet_list), i + 1)
        omega_e = list_omega_Te[3*i + 1]
        Te = list_omega_Te[3 * i + 2]
        fx_fit = poly.fit(omega_e, Te, 4)
        omega_e_plot = np.linspace(min(omega_e), max(omega_e), 1000)
        Te_plot = fx_fit(omega_e_plot)
        plt.plot(omega_e_plot, Te_plot, "b")
        plt.title(planet)
        plt.xlabel("Omega e")
        plt.ylabel("Te")
        fx_list.append(fx_fit)
    plt.tight_layout()
    figure_4.savefig("subplot_2.png", dpi= 600)
    plt.show()

    return fx_list

def calculations(list_dict_v_t, list_gear_ratio, fx_list):
    """
    This function takes 3 arguments all lists from previous functions that are required to complete our calculations.
    This will return 14 list containg calculated values that will later be saved in our Excel sheet
    """
    power_list, omega_e_list, W_r_list = [], [], []
    w_rstat_list, R_list, a_list = [], [], []
    Traction_list, planet_gravity_list, density_list = [], [], []
    friction_list, max_omega_list, w_fstat_list = [], [], []
    w_f_list, t_e_list = [], []
    for j, (i, gear, fx_fit) in enumerate(zip(list_dict_v_t, list_gear_ratio, fx_list)):
        # We make our current gear ratio list an array to use the function where we can multiply an 
        # array as a number to update the whole list at once
        gear = np.array(gear)
        # Access all our values from our dictionary
        v = i.get("v")
        slope = (np.atan((i.get("slope %") / 100)))
        l = i.get("l")
        r = i.get("r")
        f = i .get("f")
        h_a = i.get("hA,h")
        n_d = i.get("nd")
        n_t = i.get("nt")
        W = i.get("W")
        density = i.get("p")
        i_d = i.get("id")
        b = i.get("b")
        C_D = i.get("CD")
        A = i.get("A")
        g = i.get("g")
        G_L = W * np.sin(slope)
        R_rolling = (f * W) * np.cos(slope)
        velocity = (v * 1000) / 3600
        R_A = (density * C_D * A * (velocity ** 2)) / 2
        omega_W = velocity / r
        omega_t = i_d * omega_W
        c = l - b
        omega_e = ((gear*omega_t) * 60) / (2 *np.pi) 
        Te_values=fx_fit(omega_e)
        Power = (Te_values*omega_e)/7120.91
        T_t=((n_t)/100)*gear*Te_values
        T_d=((n_d)/100)*i_d*T_t
        Traction=T_d/(r)
        a=(g/W)*(Traction-R_rolling-R_A-(W*np.sin(slope)))
        W_f=(W*c*(np.cos(slope))-(W*h_a*(np.sin(slope)))-((W/g)*a*h_a)-(R_A*h_a))/l
        W_r=(W*(np.cos(slope)))-(W_f)
        W_fstat=(W*c)/l
        W_rstat=W-W_fstat
        R=R_A+G_L+R_rolling
        max_omega = max(list_omega_Te[3 * j +1])

        power_list.append(Power)
        omega_e_list.append(omega_e)
        W_r_list.append(W_r)
        w_rstat_list.append(W_rstat)
        R_list.append(R)
        a_list.append(a)
        Traction_list.append(Traction)
        planet_gravity_list.append(g)
        density_list.append(density)
        friction_list.append(f)
        max_omega_list.append(max_omega)
        w_fstat_list.append(W_fstat)
        w_f_list.append(W_f)
        t_e_list.append(Te_values)

    return power_list, omega_e_list, W_r_list, w_rstat_list, R_list, a_list, Traction_list, planet_gravity_list, density_list, friction_list, max_omega_list, w_fstat_list, w_f_list, t_e_list

def final_plot(a_list, planet_gravity_list, density_list, friction_list, planet_list):
    """
    This function takes 5 arguments and will aid in plotting our data with a helper function to make 
    it easier to handle the subplot later on.
    This function will not return any value and instead be used to pass information to another function to handle the plotting
    and here we will save our figure
    """
    sublplot = plt.figure(6)
    # Each function call to the sanity plot function will contain all the necessary information required to plot our
    # cars data.  
    sanity_plot(1, planet_gravity_list, a_list, planet_list, "Gravity in m/s^2", "Acceleration in m/s^2", "Acceleration vs Gravity")
    sanity_plot(2, density_list, a_list, planet_list, "air density", "Accerelation in m/s^2", "Acceleration vs Air resistance")
    sanity_plot(3, friction_list, a_list, planet_list, "friction coefficient", "Accerelation in m/s^2", "Acceleration vs friction coefficient")
    plt.tight_layout()
    sublplot.savefig("subplot.png", dpi= 600)
    plt.show()

def sanity_plot(index, x_value, a_list, planet_list, x_label, y_label, title):
    """
    This function takes 7 arguments and are passed on from the final plot function each call to this function has to follow the same order call
    from the function call in final plot where we have our index where our plot will go x value for our plot along with the acceleration list,
    planet list, (x, y) label, and title
    This function will have no returns but will make subplotting much easier to handle and much more efficient at making graphs that follow
    the same order that we want making it much easier to add more plots in the future.
    """
    plt.subplot(1, 3, index)
    for i in range(5):
        acceleration_values=[]
        for j in a_list:
            acceleration_values.append(j[i])
            # Our degree fit must be inline with our amount of planets we select so if we were to select two planets we must use a 
            # fit of our planet list length minus one or 3 and we need our lowest value which is why we have added this min(3, (len(planet_list) - 1)
            # change to our degree fit
        fx_fit=poly.fit(x_value,acceleration_values, min(3, (len(planet_list) - 1)))
        x_plot=np.linspace(min(x_value),max(x_value),1000)
        acceleration_plot=fx_fit(x_plot)
        for l, planet in enumerate(planet_list):
            plt.annotate(planet,(x_value[l], acceleration_values[l]),xytext=(5, 5),textcoords="offset points")
        plt.plot(x_plot,acceleration_plot,marker=".",label="Gear {}".format(i+1))
        plt.scatter(x_value,acceleration_values,zorder=5, color="black", s=50)
    plt.xlabel(x_label)
    plt.ylabel(y_label)
    plt.title(title)
    plt.legend()

def new_workbook(planet_list, list_gear_ratio, w_fstat_list, w_rstat_list, a_list, W_r_list, w_f_list, t_e_list, power_list, Traction_list, omega_e_list, R_list, max_omega_list, list_dict_v_t):
    """
    This function takes 14 arguments each a list that needs to be saved to their respective planet and sheet we will not return
    any value and instead create a new workbook where we will store our results from the planets the user selects and create a sheet 
    for it.
    """
    wb = yxl.Workbook()
    # This line is crucial to deleting any unecessary sheets and only include the amount the user has selected
    wb.remove(wb.active)
    for i, planet in enumerate(planet_list):
        ws = wb.create_sheet(title=planet)
        ws["B2"] = f"ALL THE CAR PERFORMANCE RESULTS: 2001 Mitsubishi Eclipse on planet {planet}"
        ws.cell(row=4, column=2, value="Ratios")
        ws.cell(row=4, column=3, value="WFstat")
        ws.cell(row=4, column=4, value="WRstat")
        ws.cell(row=4, column=5, value="a")
        ws.cell(row=4, column=6, value="WR")
        ws.cell(row=4, column=7, value="WF")
        ws.cell(row=4, column=8, value="Te")
        ws.cell(row=4, column=9, value="HP")
        ws.cell(row=4, column=10, value="P(n)")
        ws.cell(row=4, column=11, value="omega e")
        ws.cell(row=4, column=12, value="R")
        for j in range(len(list_gear_ratio[i])):
            row = 5 + j
            # This will check whether our data should be shown in our results Excel page
            if omega_e_list[i][j] > max_omega_list[i]:
                ws.cell(row = row, column = 1, value = (f"Gear {j +1}"))
                ws.cell(row = row, column = 2, value = list_gear_ratio[i][j])
                ws.cell(row = row, column = 3, value = "OOR")
                ws.cell(row = row, column = 4, value = "OOR")
                ws.cell(row = row, column = 5, value = "OOR")
                ws.cell(row = row, column = 6, value = "OOR")
                ws.cell(row = row, column = 7, value = "OOR")
                ws.cell(row = row, column = 8, value = "OOR")
                ws.cell(row = row, column = 9, value = "OOR")
                ws.cell(row = row, column = 10, value = "OOR")
                ws.cell(row = row, column = 11, value = "OOR")
                ws.cell(row = row, column = 12, value = "OOR")
            else:
                ws.cell(row = row, column = 1, value = (f"Gear {j +1}"))
                ws.cell(row = row, column = 2, value = list_gear_ratio[i][j])
                ws.cell(row = row, column = 3, value = round(float(w_fstat_list[i]), 3))
                ws.cell(row = row, column = 4, value = round(float(w_rstat_list[i]), 3))
                ws.cell(row = row, column = 5, value = round(float(a_list[i][j]), 6))
                ws.cell(row = row, column = 6, value = round(float(W_r_list[i][j]), 3))
                ws.cell(row = row, column = 7, value = round(float(w_f_list[i][j]), 3))
                ws.cell(row = row, column = 8, value = round(float(t_e_list[i][j]), 3))
                ws.cell(row = row, column = 9, value = round(float(power_list[i][j]), 3))
                ws.cell(row = row, column = 10, value = round(float(Traction_list[i][j]), 3))
                ws.cell(row = row, column = 11, value = round(float(omega_e_list[i][j]), 3))
                ws.cell(row = row, column = 12, value = round(float(R_list[i]), 3))
        ws.cell(row = 12, column = 1, value = "DATA")
        data_row = 13
        for l, n in zip(list_dict_v_t[i].keys(), list_dict_v_t[i].values()):
            ws.cell(row = data_row, column = 1, value = l)
            ws.cell(row = data_row, column = 2, value = n)
            data_row += 1
        ws.cell(row = data_row, column = 1, value = "Max Omega")
        ws.cell(row = data_row, column = 2, value = max_omega_list[i])
    wb.save("Car Final Results.xlsx")

"""
This is where we will call all of our created functions and store thier values if they have any return values
without this our program will not run anything and we will have an if statement that will not run the program 
in case the user does not select any planets without the if statement our code will break as it will try to run 
everything with empty lists
"""
workbook = load_work_book()
choice = load_menu()
choice_list  = choice_selection(choice)
if len(choice_list) > 0:
    sheet_list, planet_list = match_case(choice_list, workbook)
    list_omega_Te, list_gear_ratio, list_dict_v_t = collect_data(sheet_list, planet_list)
    check_for_negative(list_dict_v_t, planet_list, workbook, sheet_list)
    check_gear_ratios(list_gear_ratio, planet_list, sheet_list, workbook)
    fx_list = plot_dyno(planet_list, list_omega_Te)
    power_list, omega_e_list, W_r_list, w_rstat_list, R_list, a_list, Traction_list, planet_gravity_list, density_list, friction_list, max_omega_list, w_fstat_list, w_f_list, t_e_list = calculations(list_dict_v_t, list_gear_ratio, fx_list)
    new_workbook(planet_list, list_gear_ratio, w_fstat_list, w_rstat_list, a_list, W_r_list, w_f_list, t_e_list, power_list, Traction_list, omega_e_list, R_list, max_omega_list, list_dict_v_t)
    final_plot(a_list, planet_gravity_list, density_list, friction_list, planet_list)

else:
    print(f"{"*" * 60}\n{"NO PLANETS CHOOSEN!"}\n{"*" * 60}")