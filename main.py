import importlib.util
import subprocess

# Define functions for sending notifications
def send_error_notification(error_message):
    # Import GBSMail module
    spec = importlib.util.spec_from_file_location("GBSMail", r"X:\Sony Global Business Services\001 GBS Common\018 GBS RPA\Development Files\Libraries\GBSMail.py")

    GBSMail = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(GBSMail)

    emailTo = "can.turk@sony.com"
    # emailCC = "GBS-MCS_Reporting&Analytics-RPA_Developers@sony.com; hena.ors@sony.com"
    emailCC =  "asude.demir@sony.com"

    # Content email
    mailBody = '<p>Hi,</p>'
    mailBody += '<p>CIP-1 Project could not be completed</p>'
    mailBody += f'<p>Error Details: {error_message}</p>'
    mailBody += '<p>Best Regards</p>'
    mailBody += '<p>CanTurk.</p>'
    mail_Subject = "CIP 1-GWX-AEM BAU Go Live Time Reduction Error"

    GBSMail.SendMail(emailTo, emailCC, mailSubject=mail_Subject, isHTML=True,
                     mailBody=mailBody, test=False)

def send_successful_notification():
    # Import GBSMail module
    spec = importlib.util.spec_from_file_location("GBSMail", r"X:\Sony Global Business Services\001 GBS Common\018 GBS RPA\Development Files\Libraries\GBSMail.py")
    GBSMail = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(GBSMail)

    emailTo = "can.turk@sony.com"
    emailCC = "GBS-MCS_Reporting&Analytics-RPA_Developers@sony.com"
    #emailCC = "asude.demir@sony.com"

    # Content email
    mailBody = f'<p>Hi,</p>'
    mailBody += '<p>CIP-1 Project is completed successfuly. </p>'
    mailBody += '<p>Best Regards</p>'
    mailBody += '<p>CanTurk.</p>'
    mail_Subject = "CIP 1-GWX-AEM BAU Go Live Time Reduction Project is Successful"

    GBSMail.SendMail(emailTo, emailCC, mailSubject=mail_Subject, isHTML=True,
                     mailBody=mailBody, test=False)




# Decide scripts order
script_names = ["mail.py","colouredRegions.py","redColoured.py","EU.py", "CIS.py", "CSA.py", "SNA.py", "APAC.py", "APAC-ID-TH.py","APAC-taiwan.py","IN.py", "HK.py","GA.py","GA-ZA.py","GA-EG.py","gatherURLs.py", "aem_lastOutput.py","redModelName.py","categoryMailMatch.py","redOutput.py","updateEU.py","deleteDuplicates.py","urlVisit.py"]
# script_names = ["mail.py","colouredRegions.py","redColoured.py","EU.py", "CIS.py", "CSA.py", "SNA.py", "APAC.py", "APAC-ID-TH.py","APAC-taiwan.py","IN.py", "HK.py","GA.py","GA-ZA.py","GA-EG.py","gatherURLs.py", "aem_lastOutput.py","redModelName.py","categoryMailMatch.py","redOutput.py","updateEU.py","deleteDuplicates.py"]
#script_names = ["urlVisit.py"]
# Flag to track if all scripts ran successfully
all_scripts_successful = True

# Every script run in order
for script_name in script_names:
    print(f"Running script: {script_name}")
    result = subprocess.run(["python", script_name], capture_output=True, text=True)

    # Check whether scripts run successfully
    if result.returncode == 0:
        print(f"Script {script_name} ran successfully")
    else:
        print(f"Error in script {script_name}.")
        print("Error is:")
        print(result.stderr)
        send_error_notification(f"Error in {script_name}: {result.stderr}")
        all_scripts_successful = False
        break

    print("\n" + "="*50 + "\n")  # Lines

# Notify based on the success of all scripts
if all_scripts_successful:
    send_successful_notification()
    print("All scripts ran successfully. Notification sent.")
else:
    print("Some scripts encountered errors. Check email for notifications.")


