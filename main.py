from agent import run_agent


output = run_agent(

    user_request=(
        "Generate Credit Line Utilization "
        "Report for September 2026"
    ),

    input_dir="./input",

    output_dir="./output",

    report_date="2026-09-30"
)

print("Report generated:", output)
