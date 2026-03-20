from src.dashboard import create_dynamic_dashboard
import os

if __name__ == "__main__":
    os.makedirs("data", exist_ok=True)
    os.makedirs("output", exist_ok=True)

    sample_data = """name,age,score,region
Alice,20,85,North
Bob,22,45,South
Charlie,21,90,North
Dana,23,60,South"""

    input_file = "data/dynamic_data.csv"
    output_file = "output/dynamic_dashboard.xlsx"

    with open(input_file, "w") as f:
        f.write(sample_data)

    create_dynamic_dashboard(input_file, output_file)