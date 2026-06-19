import logging
import azure.functions as func

from pipeline import step1_agendaScraper, step2_parseAgendas, step3_downloadMCs, step4_parseMCs

app = func.FunctionApp()

# Runs every Tuesday at 8:00 AM UTC
# NCRONTAB format: {second} {minute} {hour} {day} {month} {weekday}
@app.timer_trigger(schedule="0 0 8 * * 2", arg_name="myTimer", run_on_startup=False, use_monitor=True)
def pipeline_timer(myTimer: func.TimerRequest) -> None:
    if myTimer.past_due:
        logging.warning("Timer is past due — running now.")

    logging.info("Pipeline started.")

    steps = [
        ("step1_agendaScraper", step1_agendaScraper.run),
        ("step2_parseAgendas",  step2_parseAgendas.run),
        ("step3_downloadMCs",   step3_downloadMCs.run),
        ("step4_parseMCs",      step4_parseMCs.run),
    ]

    for name, fn in steps:
        logging.info(f"Running: {name}")
        fn()
        logging.info(f"Completed: {name}")

    logging.info("Pipeline finished.")
