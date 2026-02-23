#importing
import Model2ExcelColor #import Model2Excel if you dont want to add colors

#creating workbook
Model2ExcelColor.create_workbook("NameOfFile") #NameOfFile should be replaced via name of choice for the filename


#calculating for excel
from sklearn.metrics import f1_score, recall_score, precision_score #for creating the values not already present in the notebook/
precision_no = precision_score(y_test, y_pred,pos_label="No")
precision_yes = precision_score(y_test, y_pred,pos_label="Yes")
recall_no = recall_score(y_test, y_pred,pos_label="No")
recall_yes = recall_score(y_test, y_pred,pos_label="Yes")
f1_no = f1_score(y_test, y_pred,pos_label="No")
f1_yes = f1_score(y_test, y_pred,pos_label="Yes")

# push to excel
Model2ExcelColor.push2excel(model_name,precision_no,precision_yes,recall_no,recall_yes,f1_no,f1_yes,jaccard,kappa,accuracy,k)

#this should be placed inside the for k loop
#place similarly in loop for all models

#provide the model_name as stated below:
#-->1. "Random Forest"
#-->2. "Decision Tree"
#-->3. "KNN classification"
#-->4. "Logistic Regression"
#-->5. "SVM (kernel=linear)"
#-->6. "SVM (kernel=poly)"
#-->7. "SVM (kernel=radial)"
#-->8. "Naive Bayes"

#saving workbook
Model2ExcelColor.save_workbook()