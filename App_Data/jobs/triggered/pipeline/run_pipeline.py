# run_pipeline.py

import os
import sys

# Add the project root to Python path so we can import pipeline modules
# When deployed to Azure, this will be the site root (d:\home\site\wwwroot)
project_root = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', '..', '..', '..'))
sys.path.insert(0, project_root)

from pipeline import step1_agendaScraper, step2_parseAgendas, step3_downloadMCs, step4_parseMCs


def _run_step(name, fn):
    print(f"\n🚀 Running: {name}", flush=True)
    fn()
    print(f"✅ Completed: {name}", flush=True)

def main():
    print("🚀 Starting full pipeline...", flush=True)
    steps = [
        ("step1_agendaScraper", step1_agendaScraper.run),
        ("step2_parseAgendas", step2_parseAgendas.run),
        ("step3_downloadMCs", step3_downloadMCs.run),
        ("step4_parseMCs", step4_parseMCs.run),
    ]

    for name, fn in steps:
        _run_step(name, fn)

    print("\n✅ Pipeline finished!", flush=True)

if __name__ == "__main__":
    main()
