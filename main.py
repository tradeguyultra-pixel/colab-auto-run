import datetime
import pytz

def run_automation_task():
    # ----------------------------------------------------
    # PLACE YOUR MAIN TRADING OR PARSING LOGIC HERE
    # ----------------------------------------------------
    print("Automation task picked up active slot and ran successfully!")

if __name__ == "__main__":
    # Standardize time zones cleanly to target specific windows
    ist_zone = pytz.timezone('Asia/Kolkata')
    current_time = datetime.datetime.now(ist_zone).time()
    
    start_window = datetime.time(9, 30)
    end_window = datetime.time(15, 30)
    
    print(f"Server check execution triggered at: {current_time} IST")
    
    if start_window <= current_time <= end_window:
        print("Verification passed: Within operating range. Launching job...")
        run_automation_task()
    else:
        print("Verification handled: Outside target hours. Exiting process safely.")
