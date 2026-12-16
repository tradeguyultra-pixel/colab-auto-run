import datetime
import pytz

def run_automation_task():
    # ----------------------------------------------------
    # PLACE YOUR MAIN TRADING OR PARSING LOGIC HERE
    # ----------------------------------------------------
    print("Automation task picked up active slot and ran successfully!")

if __name__ == "__main__":
    ist_zone = pytz.timezone('Asia/Kolkata')
    current_time = datetime.datetime.now(ist_zone).time()
    
    start_window = datetime.time(9, 25)
    end_window = datetime.time(15, 35)
    
    print(f"Server check execution triggered at: {current_time.strftime('%H:%M:%S')} IST")
    
    if start_window <= current_time <= end_window:
        print("Verification passed: Within operating range. Launching job...")
        run_automation_task()
    else:
        print("Verification handled: Outside target hours. Exiting process safely.")
