import subprocess
import os

# List of Python files you want to run
python_files = [
    "galle pickme.py",
    "galle uber.py",
    "kelaniya pickme.py",
    "kelaniya uber.py",
    "Malabe uber.py",
    "Malabe pickme.py",
    "papiliyana pickme.py",
    "papiliyana uber.py",
    "seeduwa uber.py",
    "seeduwa pickme.py",
    "up uber.py",
    "up pickme.py",
    "wattala uber.py",
    "wattala pickme.py",
]

# Optional: Get the absolute path of this script to handle relative paths
base_dir = os.path.dirname(os.path.abspath(__file__))

for file in python_files:
    file_path = os.path.join(base_dir, file)
    try:
        print(f"Running {file}...")
        # Run the Python file and wait for it to finish
        subprocess.run(["python", file_path], check=True)
        print(f"{file} finished successfully.\n")
    except subprocess.CalledProcessError as e:
        print(f"Error running {file}: {e}\n")
