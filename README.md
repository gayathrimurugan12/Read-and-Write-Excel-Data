# Exercise 4: Read and Write Excel Data

#### NAME : Gayathri M
#### REGISTER NUMBER : 212223220024


## AIM:
To read data from an existing Excel file (SourceData.xlsx), increment the Amount and write the updated data into a new Excel file (OutputData.xlsx) using UiPath Studio.

## PROCEDURE:
#### Create Variables:
dtOrders (DataTable)
rowscount (Int32)
counter (Int32)
#### Add Excel Process Scope:
Drag Excel Process Scope to the Main Sequence.
#### Read Source File:
Inside the scope, add Use Excel File → select SourceData.xlsx.
#### Inside it, add Read Range:
Sheet Name = "Sheet1" (or actual sheet name)
Output = dtOrders
#### Initialize Counters:
Add Assign: rowscount = dtOrders.Rows.Count
Add Assign: counter = 0
#### Add Do While:
Condition: counter < rowscount
#### Inside:
Assign: dtOrders.Rows(counter)("Amount") = CInt(dtOrders.Rows(counter)("Amount")) + 10
Assign: counter = counter + 1
#### Write to Output File:
Add Use Excel File → select or type OutputData.xlsx and enable Create if not exists.
#### Inside it, add Write Range:
Input = dtOrders
Sheet Name = "Orders"
Start Cell = A1
Add Headers = Checked
#### Run the Workflow:
Execute the process. A new file OutputData.xlsx will be created with updated Amount values.

<img width="1117" height="866" alt="image" src="https://github.com/user-attachments/assets/36300ff0-5e4b-4847-88a2-c6a0254c7378" />



<img width="1118" height="867" alt="image" src="https://github.com/user-attachments/assets/fb8f83ab-d39a-47a8-80cf-adff19196c77" />


<img width="1099" height="880" alt="image" src="https://github.com/user-attachments/assets/e8a83313-69ae-4b77-a766-4d40644ad11d" />


<img width="1109" height="871" alt="image" src="https://github.com/user-attachments/assets/4451f525-60b2-480f-a154-42ea8a68a7d6" />

## OUTPUT:
### Input Excel File:

##### Source Data:

<img width="756" height="394" alt="image" src="https://github.com/user-attachments/assets/f91e21fd-9d8d-4a57-9dfb-e446126dbd57" />


### Output Excel File:

##### Expected Output Data:

<img width="867" height="411" alt="image" src="https://github.com/user-attachments/assets/17d55082-4888-4997-b208-fdbf527a0c27" />

## RESULT :
The read data from an existing Excel file (SourceData.xlsx), increment the Amount column for each row  and write the updated data into a new Excel file (OutputData.xlsx) using UiPath Studio was created and run correctly.
