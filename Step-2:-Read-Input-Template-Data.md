Once the user has edited the input template according to the project requirement. The pipeline will run in the sequence defined below:

1. The pipeline will create the forecast_engine_env python environement with all the required packages present in requirements.txt, if not present.

2. **Read Input Template Data**

* Read Input template Excel file.

* Read all the sheets from the excel file(described in Step 1) and the transformed the way pipeline will use(pandas dataframe, dictionary, list, etc.) and save it in a input_dict (a global dictionary used by pipeline throughout).

* The results for the pipeline will be save at "/outputs/results/". For the run, the pipeline will create a folder inside it by the following name "train_till_{day}_{month_name}_year". For example: if the "train_till_date" specified in input template data is 31/05/2023 then the directory to save the results will be "train_till_31_May_2023". Save the location in the input_dict

* Read extra files like festival data, bpm_file, master hierarchy and save everything in input_dict

* Calculate actual_forecast_period, cutoff(for cross-validation), validation_period(for cross-validation), prophet horizon(required by prophet model). Save all the horizons in input_dict.


