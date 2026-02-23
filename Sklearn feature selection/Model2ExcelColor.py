import openpyxl
from openpyxl.styles import Alignment, Border, Side

# Create a new workbook and select the active worksheet globally
workbook = openpyxl.Workbook()
worksheet = workbook.active

# List of all models
models = {"Random Forest":"C", "Decision Tree":"E", "KNN classification":"G", "Logistic Regression":"I", "SVM (kernel=linear)":"K", "SVM (kernel=poly)":"M", "SVM (kernel=radial)":"O", "Naive Bayes":"Q"}

#list of color
colors = {"C":"FFFF99","E":"9999FF","G":"FFB266","I":"99FF99","K":"FFFFFF","M":"FFFFFF","O":"FFFFFF","Q":"00FF00"}

# Set the border of the cells
thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

#function for creating workbook
def create_workbook(workbook_name):
    #capturing global
    global workbook,worksheet,models,dataset_name,thin_border

    # Create a new workbook and select the active worksheet
    worksheet["B4"].value = 'Results-Testing'
    worksheet["B4"].alignment = Alignment(horizontal='center', vertical='center')
    worksheet["B4"].font = openpyxl.styles.Font(bold=True, size=20)

    # Set the name of the dataset
    dataset_name = workbook_name

    #set border to thin border for all cells from b6 to r11
    for i in range(6,12):
        for j in range(1,18):
            worksheet[chr(ord('A')+j)+str(i)].border = thin_border

    #set font to bold for all cells from b6 to r11
    for i in range(6,12):
        for j in range(1,18):
            worksheet[chr(ord('A')+j)+str(i)].font = openpyxl.styles.Font(bold=True)

    # Set the title of the worksheet
    worksheet.title = dataset_name

    # Set the width of the columns 11.89 using for range
    for i in range(0,18):
        worksheet.column_dimensions[chr(ord('A')+i)].width = 11.89
    worksheet.column_dimensions['B'].width = 15.67

    worksheet.merge_cells("B6:B11")
    First_Cell= worksheet["B6"]
    First_Cell.value = 'Dataset-'+dataset_name
    First_Cell.alignment = Alignment(horizontal='center', vertical='center')


    for model in models:

        # Merge cells and add content for the first row
        worksheet.merge_cells(models[model]+"6:"+chr(ord(models[model])+1)+"6")
        First_Row = worksheet[models[model]+"6"]
        First_Row.value = model
        First_Row.alignment = Alignment(horizontal='center', vertical='center')

        # Add content for the second row
        worksheet[models[model]+"7"].value = 'Precision (No)'
        worksheet[chr(ord(models[model])+1)+"7"].value = 'Precision (Yes)'

        # Add content for the third row
        worksheet[models[model]+"8"].value = 'Recall (No)'
        worksheet[chr(ord(models[model])+1)+"8"].value = 'Recall (Yes)'

        # Add content for the fourth row
        worksheet[models[model]+"9"].value = 'F1-Score (No)'
        worksheet[chr(ord(models[model])+1)+"9"].value = 'F1-Score (Yes)'

        # Add content for the fifth row
        worksheet[models[model]+"10"].value = 'Jaccard Index'
        worksheet[chr(ord(models[model])+1)+"10"].value = 'Cohen kappa coefficient'

        # Merge cells and add content for the sixth row
        worksheet.merge_cells(models[model]+"11:"+chr(ord(models[model])+1)+"11")
        Last_Row = worksheet[models[model]+"11"]
        Last_Row.value = 'Accuracy'
        Last_Row.alignment = Alignment(horizontal='center', vertical='center')

        # Set the color of the cells
        for i in range(6,12):
            for j in range(ord(models[model]),ord(models[model])+2):
                worksheet[chr(j)+str(i)].fill = openpyxl.styles.fills.PatternFill(patternType='solid', fgColor=colors[models[model]])

#function that takes as input model name, Precision (No), Precision (Yes), Recall (No), Recall (Yes), F1-Score (No), F1-Score (Yes), Jaccard Index, Cohen kappa coefficient, Accuracy & k and prints it accordingly
def push2excel(model, Precision_No, Precision_Yes, Recall_No, Recall_Yes, F1_Score_No, F1_Score_Yes, Jaccard_Index, Cohen_kappa_coefficient, Accuracy, k):
    #capturing global
    global workbook,worksheet,models,thin_border

    # Set the value of the cells
    worksheet.merge_cells("B"+str(7+(5*k))+":B"+str(11+(5*k)))
    K_Cell= worksheet["B"+str(7+(5*k))]
    K_Cell.value = "K="+str(k)
    worksheet[models[model]+str(7+(5*k))].value = Precision_No
    worksheet[chr(ord(models[model])+1)+str(7+(5*k))].value = Precision_Yes
    worksheet[models[model]+str(8+(5*k))].value = Recall_No
    worksheet[chr(ord(models[model])+1)+str(8+(5*k))].value = Recall_Yes
    worksheet[models[model]+str(9+(5*k))].value = F1_Score_No
    worksheet[chr(ord(models[model])+1)+str(9+(5*k))].value = F1_Score_Yes
    worksheet[models[model]+str(10+(5*k))].value = Jaccard_Index
    worksheet[chr(ord(models[model])+1)+str(10+(5*k))].value = Cohen_kappa_coefficient
    worksheet.merge_cells(models[model]+str(11+(5*k))+":"+chr(ord(models[model])+1)+str(11+(5*k)))
    worksheet[models[model]+str(11+(5*k))].value = Accuracy

    #set alignment, border and color
    for i in range((7+(5*k)),(11+(5*k))+1):
        worksheet["B"+str(i)].border = thin_border
        worksheet["B"+str(i)].alignment = Alignment(horizontal='center', vertical='center')
        worksheet[models[model]+str(i)].border = thin_border
        worksheet[chr(ord(models[model])+1)+str(i)].border = thin_border
        worksheet[models[model]+str(i)].alignment = Alignment(horizontal='center', vertical='center')
        worksheet[chr(ord(models[model])+1)+str(i)].alignment = Alignment(horizontal='center', vertical='center')
    for i in range((7+(5*k)),(11+(5*k))+1):
        for j in range(ord(models[model]),ord(models[model])+2):
            worksheet[chr(j)+str(i)].fill = openpyxl.styles.fills.PatternFill(patternType='solid', fgColor=colors[models[model]])


# function to save the workbook
def save_workbook():
    #capturing global
    global workbook,dataset_name

    workbook.save(dataset_name+'.xlsx')