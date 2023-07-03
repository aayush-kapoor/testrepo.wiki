# Code Overview

We'll be deep diving into the functions defined in the code as well as the variables that are defined in each function. 

Each function will have it's own table of variables defined in it along with it's data type and usecase. This will help the users understand all the different modules of the code.

## 1. def _convert_range_to_cells(range_str)_

* Function to convert a range of cells `range_str` to a list of the individual cells contained in the range.

#### Sample Input 1: "A1:C3"
#### Sample Output 1: ['A1','A2','A3','B1','B2','B3','C1','C2','C3']


For each key the following operations are performed during validation:
1. First it checks for the Univariate or multivariate forecasting, which is defined in the Input template. Accordingly data is loaded into the data-loaders and feature transformation is being done in case of multivariate model forecasting otherwise not.

2. It check for the hyperparameter tuning flag is True, the `prepare_lstm_cv_data` function prepare cross validation data and hyperparameter tuning is performed using the Optuna library using the `objective` function.


## 2. Forecast

Key wise following activities are being performed to generate the forecast:

1. First of all the pickle file loaded which contains the transformed training data, test data, model and standard scaling object.

2. After this the forecasting is being predicted for forecast period as provided into the input template.

3. The final output is saved in the file named `dl_model_forecast_result.csv` in the dl_model_output folder, which contains the forecast for the training period and test period.

 