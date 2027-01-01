# This part defines a function "cls" (for clearing the windows terminal)
import os
import subprocess

def cls():
    subprocess.run('cls' if os.name == 'nt' else 'clear', shell=True)

# Uses the "cls" function to clear the Windows terminal
cls()