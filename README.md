We were requested to produce a report on printing stats by the facilities manager. Originally this was a manual process. I decided to automate it

1. Selenium exports the csv
2. We then move it to the current working directory
3. Then we give the file a friendly name
4. Then we make sure the data is only from this month
5. Then we send to the stakeholder - this is currently Lara but just adjust the argument in the function if it changes
6. Then we clean up and delete the csv file so it can run again with no issues next month

If you would like to use this just clone the repo. 

1. create a batch file called main.bat - put the below in
C:\Users\USER\AppData\Local\Programs\Python\Python313\python.exe C:\Utilities\Python\print_stats\main.py

2. Then create a scheduled task to run once a month at the end of each month that targets the batch file
