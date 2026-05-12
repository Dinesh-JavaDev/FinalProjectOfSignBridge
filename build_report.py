"""
Master build script – regenerates the expanded 50-60 page SignBridge report.
Run:  python build_report.py
"""
import subprocess, sys

scripts = [
    "generate_report_p1.py",  # Cover, Abstract, TOC, Lists
    "generate_report_p2.py",  # Chapter I  – Introduction
    "generate_report_p3.py",  # Chapter II – Literature Survey
    "generate_report_p4.py",  # Chapter III – System Analysis and Design
    "generate_report_p5.py",  # Chapter IV  – ML Models and Algorithms
    "generate_report_p6.py",  # Chapter V   – Implementation
                               # Chapter VI  – Testing and Results
    "generate_report_p7.py",  # Chapter VII – Adv/Lim/Future
                               # Chapter VIII – Conclusion + References
]

for i, script in enumerate(scripts, 1):
    print(f"[{i}/{len(scripts)}] Running {script} ...")
    result = subprocess.run([sys.executable, script], capture_output=True, text=True)
    if result.returncode != 0:
        print(f"  ERROR in {script}:\n{result.stderr}")
        sys.exit(1)
    print(f"  {result.stdout.strip()}")

print("\n" + "=" * 60)
print("SignBridge_Report_V2.docx built successfully!")
print("=" * 60)
