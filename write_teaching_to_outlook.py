# -*- coding: utf-8 -*-
# %% Code for adding teaching schedules to Outlook

# packages
import win32com.client
import datetime
import pywintypes
import openpyxl
import numpy as np

# Constants
# emails_to_add = ['michael.cholette@qut.edu.au','saulo.martelli@qut.edu.au','d20.singh@qut.edu.au']
emails_to_add = ['michael.cholette@qut.edu.au',
                 'saulo.martelli@qut.edu.au',
                 'd.rovere@qut.edu.au ',
                 'n.novak@qut.edu.au']
week0Start = datetime.date(2026,7,13)
semesterBreakStart = 9 # break starts after this week number
sheetName = "Allocation"
calendarName = "Teaching 2026se2" # Name must exist already
planFile = "../planning/2026se2/EGH413_teaching_plan_2026.xlsx"
unitName = "EGH413"
category = "Teaching"
emailMe = "michael.cholette@qut.edu.au" 
add_week_numbers = True
sendEmails = True
noMainLectureWeeks = []
noTuteWeeks = [1,13] # only after start week
clear_calendar = True # True removes all items on calendar
clear_repeats = 15 


# %% utilities
def unique(x):
    ue = [];
    for xx in x:
        if xx not in ue:
            ue.append(xx)
    return ue

# list names of COM Object
def folderTree(folders, indent = 0):
    prefix = ' ' * (indent*2)
    i = 0
    for folder in folders:
        print("{0}{1}. {2} ({3})".format(prefix, i, folder.Name, folder.DefaultItemType))
        folderTree(folder.Folders, indent + 1)
        i = i + 1

def find_column(headers,column_name):
    idx, = np.where(np.array(headers)==column_name)
    if len(idx)>1:
        raise ValueError("Index is not unique")
    if len(idx) == 0:
        raise ValueError("Column {column_name} not found")
    
    return idx[0]

def find_folder_recursive(folders, folder_name):
    for folder in folders:
        if folder.Name == folder_name:
            return folder

        found = find_folder_recursive(folder.Folders, folder_name)
        if found is not None:
            return found

    return None

# Outlook constants
outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
mailbox_root = outlook.Folders(emailMe)
my_calendar = mailbox_root.Folders("Calendar")
calendar = find_folder_recursive(mailbox_root.Folders, calendarName)
if calendar is None:
    raise ValueError(
        f"Could not find Outlook calendar folder '{calendarName}' under mailbox '{emailMe}'. "
        "Check the folder name in Outlook or adjust the mailbox root if the calendar is in a shared store."
    )

# Worksheet with teaching data
sh = openpyxl.load_workbook(planFile,data_only=True)['Allocation']

# clear the calendar 
if clear_calendar:
    print(f"Deleting all calendar items from calendar {calendar.Name} ... ")
    for ii in range(clear_repeats):
        print(f"  pass {ii+1}")
        for item in calendar.Items:
            item.Delete()

print(f"Number of remaining items in calendar: {len(calendar.Items)}")

# %% Read in allocation sheet
teaching_activities = { 'name': [],
                        'day': [],
                        'start_time':[],
                        'duration':[],
                        'location':[],
                        'week_start':[],
                        'week_end':[],
                        'email': [],
                        'week_0_start':week0Start,
                        'semester_break_start': semesterBreakStart,
                        'no_tute_weeks':noTuteWeeks,
                        'no_main_lecture_weeks':noMainLectureWeeks,
                    }

# get headers
headers = []
for col in sh[1]:
    headers.append(col.value)
headers = np.array(headers)
idx_fun = lambda c: find_column(headers,c)

for row in sh.iter_rows(min_row=2):
    if row[0].value is None: # no data to read
        continue
    else:
        tempActivityName = row[idx_fun("Class")].value
        tempActivityNumber = row[idx_fun("Activity")].value
        teaching_activities['day'].append(row[idx_fun("Day")].value.lower())
        temp = row[idx_fun("Time")].value
        teaching_activities['location'].append(row[idx_fun("Location")].value)
        teaching_activities['week_start'].append(row[idx_fun("Week Start")].value)
        teaching_activities['week_end'].append(row[idx_fun("Week End")].value)
        teaching_activities['email'].append(row[idx_fun("Email")].value)
        
        # name activity
        if "Lecture" in tempActivityName:
            teaching_activities['name'].append(tempActivityName.split('-')[0].strip())
        else:
            teaching_activities['name'].append(tempActivityName.split('-')[0].strip() + f" {tempActivityNumber}")

        # parse datetime
        temp  = temp.split('-')
        s = datetime.datetime.strptime(temp[0].strip(),"%I:%M %p")
        e = datetime.datetime.strptime(temp[1].strip(),"%I:%M %p")
        teaching_activities['duration'].append(e-s)
        teaching_activities['start_time'].append(s.time())
    
# %% Add to teaching calendar
def add_week_numbers(act,cal):
    
    # unpack activities
    semesterBreakStart = act['semester_break_start']
    w0 = act['week_0_start']

    daysSinceStart = 0
    existing_items = [c.Subject for c in cal.Items 
                      if w0 <= datetime.date(   year=c.Start.year,
                                                month=c.start.month,
                                                day=c.start.day
                                            )
                    ]
    items_added = 0
    for n in range(15):
        monday = w0 + datetime.timedelta(days=daysSinceStart)
        test = n>(semesterBreakStart+1) 
        w = test*(n-1) + (1-test)*n

        # put week numbers on Monday
        if add_week_numbers:
            if n == semesterBreakStart + 1:
                if "Mid-Semester Break" not in existing_items:
                    appointment = cal.Items.Add()
                    appointment.Start = monday.strftime("%Y-%m-%d")
                    appointment.End = (monday+datetime.timedelta(days=5)).strftime("%Y-%m-%d")
                    appointment.Subject = "Mid-Semester Break"
                    appointment.AllDayEvent = True
                    appointment.ReminderSet = False
                    appointment.Categories = category
                    appointment.Save()

                    items_added += 1
            else:
                if  ("Week "+str(w)) not in existing_items:
                    appointment = cal.Items.Add()
                    appointment.Start = monday.strftime("%Y-%m-%d")
                    appointment.Subject = "Week "+str(w)
                    appointment.AllDayEvent = True
                    appointment.ReminderSet = False
                    appointment.Categories = category
                    appointment.Save()
                    
                    items_added += 1

        daysSinceStart+=7

def add_teaching_data(act,cal,email_addresses=None,reminder_time=None,
                      send_emails=False):
    # put in all activities for the week to the teaching cal if email address are in list
    w0 = act['week_0_start']
    DAYS = ["MON","TUE","WED","THU","FRI"]
    existing_items = [c.Subject for c in cal.Items 
                      if w0 <= datetime.date(   year=c.Start.year,
                                                month=c.start.month,
                                                day=c.start.day ) ]
    items_added = 0
    for ii in range(len(DAYS)):
        # find the activities occuring on dow
        activityList = np.where(np.array(act['day'])==DAYS[ii].lower())[0].tolist()
        for a in activityList:
            # if w <= weekEnd[a] and w >= weekStart[a]:
            subject = unitName + "-" + act['name'][a]
            email_valid = any([ e in act['email'][a] for e in email_addresses] )
            if subject in existing_items: # check to see if the appointment exists
                print(f"Appointment {subject} already exists. Skipping creation.")
            elif email_valid: # if in list of email addresses, create it
                appointment = cal.Items.Add()
                appointment.MeetingStatus = 1
                dws = datetime.timedelta(weeks=teaching_activities['week_start'][a])
                we_num_end = teaching_activities['week_end'][a]
                if we_num_end > semesterBreakStart: 
                    we_num_end += 1
                dwe = datetime.timedelta(weeks=we_num_end)

                da = w0 + dws + datetime.timedelta(days=(ii))
                db = w0 + dwe + datetime.timedelta(days=(ii))
                
                
                # st = datetime.datetime.combine(da,act['start_time'][a])
                st = da.strftime("%Y-%m-%d ") + act['start_time'][a].strftime("%H:%M")
                appointment.Start = st
                appointment.Subject = subject
                appointment.Duration = act['duration'][a].seconds/60
                appointment.Location = act['location'][a]
                
                # Set the recurrence pattern
                st = datetime.datetime.combine(da,act['start_time'][a])
                e = datetime.datetime.combine(db,act['start_time'][a]) + act['duration'][a]
                recurrence_pattern = appointment.GetRecurrencePattern()
                recurrence_pattern.RecurrenceType = 1  # 1 indicates a weekly pattern
                recurrence_pattern.Interval = 1  # Occurs every week
                recurrence_pattern.DayOfWeekMask = 2**(ii+1)  # 2 indicates Monday
                recurrence_pattern.PatternStartDate = st
                recurrence_pattern.PatternEndDate = e

                if reminder_time is not None:
                    assert isinstance(reminder_time,int), "reminder_time must be an int."
                    appointment.ReminderSet = True
                    appointment.ReminderMinutesBeforeStart = 15
                
                appointment.Categories = category
                appointment.Save()
                items_added += 1            

                if send_emails & (act['email'][a] is not None):
                    appointment.MeetingStatus = 1
                    
                    # handle multiple emails seperated by a semicolon
                    if ";" in act['email'][a]:
                        recipient_list = act['email'][a].split(";")
                    else:
                        recipient_list = [act['email'][a]]

                    for e in recipient_list:
                        appointment.Recipients.Add(e.strip())
                    appointment.Recipients.ResolveAll()
                    appointment.Send()
                    appointment.Save() 
    
    print(f"Added {items_added:d} items to {cal.Name}")
    

# %% Adding activities to general calendar
add_week_numbers(teaching_activities,calendar)

# %% Add teaching activities to calendar
add_teaching_data(teaching_activities,calendar,email_addresses=emails_to_add,
                  reminder_time=15,send_emails=sendEmails)


# %%
