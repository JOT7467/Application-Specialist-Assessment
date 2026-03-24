import pandas as pd

# ############################
# 1. LOAD DATA
# ###########################
file_path = "Skill Assessment Work Order Status Analysis Raw Data.xlsx"

data = pd.read_excel(file_path)

data.columns = data.columns.str.strip()
data.columns = data.columns.str.upper()
data.columns = data.columns.str.replace(" ", "_")

print(data.columns)

#############################
#Preview Dataset
############################
print(data.info())
print(data.head())

############################
#Defining a helper Logic
############################
def is_complete(status):
    if pd.isna(status):
        return False
    status = str(status).upper()
    return ("COMP" in status) or ("CLOSE" in status)


#####################################################
#Building a Task-Level Dataset (Assignments → Task)
#####################################################

task_data = data.groupby(["WORK_HEADER_ID", "TASK_ID"]).agg(
    TASK_STATUS=("TASK_STATUS", "first"),
    ALL_ASSIGN_COMPLETE=("ASSIGNMENT_STATUS", lambda x: all(is_complete(s) for s in x)),
    ANY_ASSIGN_INCOMPLETE=("ASSIGNMENT_STATUS", lambda x: not all(is_complete(s) for s in x))
).reset_index()

task_data["TASK_COMPLETE"] = task_data["TASK_STATUS"].apply(is_complete)


##################################################
#Classification of Tasks Levels
###############################################
def determine_task_alignment(row):
    if row["TASK_COMPLETE"] and not row["ALL_ASSIGN_COMPLETE"]:
        return "ERROR - TASK COMPLETE BUT ASSIGNMENTS NOT COMPLETE"

    elif not row["TASK_COMPLETE"] and row["ALL_ASSIGN_COMPLETE"]:
        return "DELAY - TASK NOT UPDATED AFTER ASSIGNMENTS COMPLETE"

    elif row["TASK_COMPLETE"] and row["ALL_ASSIGN_COMPLETE"]:
        return "VALID - FULLY COMPLETE"

    elif not row["TASK_COMPLETE"] and row["ANY_ASSIGN_INCOMPLETE"]:
        return "VALID - IN PROGRESS"

    else:
        return "UNKNOWN"


task_data["TASK_ALIGNMENT_STATUS"] = task_data.apply(determine_task_alignment, axis=1)

##############################
#Task Level Summary
##############################
task_summary = task_data.groupby("TASK_ALIGNMENT_STATUS").size().reset_index(name="Count")
print(task_summary)


#############################################
# Work Order Level: Task - Work Order
############################################
wo_data = data.groupby("WORK_HEADER_ID").agg(
    ALL_TASK_COMPLETE=("TASK_STATUS", lambda x: all(is_complete(s) for s in x)),
    ANY_TASK_INCOMPLETE=("TASK_STATUS", lambda x: not all(is_complete(s) for s in x)),
    WO_STATUS=("WORK_ORDER_HEADER_STATUS", lambda x: is_complete(x.iloc[0]))
).reset_index()

WO_STATUS=("WORK_ORDER_HEADER_STATUS", "first")


######################################
#Classification by Work Order
#####################################

def determine_wo_alignment(row):
    if row["WO_STATUS"] and not row["ALL_TASK_COMPLETE"]:
        return "ERROR - WO COMPLETE BUT TASKS NOT COMPLETE"

    elif not row["WO_STATUS"] and row["ALL_TASK_COMPLETE"]:
        return "DELAY - WO NOT UPDATED AFTER TASKS COMPLETE"

    elif row["WO_STATUS"] and row["ALL_TASK_COMPLETE"]:
        return "VALID - FULLY COMPLETE"

    elif not row["WO_STATUS"] and row["ANY_TASK_INCOMPLETE"]:
        return "VALID - IN PROGRESS"

    else:
        return "UNKNOWN"

wo_data["WO_ALIGNMENT_STATUS"] = wo_data.apply(determine_wo_alignment, axis=1)

###########################
#WO Classification Summary
###########################
wo_summary = wo_data.groupby("WO_ALIGNMENT_STATUS").size().reset_index(name="Count")
print(wo_summary)

###################################################
#Category 4: All Tasks Complete but WO not complete
###################################################

cat4 = wo_data[
    (wo_data["ALL_TASK_COMPLETE"] == True) &
    (wo_data["WO_STATUS"] == False)
]

cat4_count = len(cat4)

print("\nCategory 4: All Tasks Complete but WO not Complete")
print("Count:", cat4_count)


#######################
#Exporting to Excel
#######################
with pd.ExcelWriter("Aligned_Status_Output.xlsx") as writer:
    task_data.to_excel(writer, sheet_name="Task_Level", index=False)
    wo_data.to_excel(writer, sheet_name="WO_Level", index=False)
    task_summary.to_excel(writer, sheet_name="Task_Summary", index=False)
    wo_summary.to_excel(writer, sheet_name="WO_Summary", index=False)

