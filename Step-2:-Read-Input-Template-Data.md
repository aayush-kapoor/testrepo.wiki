Once the user has input the parameters according to the project requirement, they should click on the solve button to run the program. The programs runs in the following way:


* Read the input sheet excel file.

* Read all the parameters from the excel file(described in Step 1) and store them in assigned global variables in our python code. 

* Initialises the changing variables in python.

* Defines the constraints in python interpretable format for it to be evaluated seamlessly.

* The constraint cells defined are then traced or backtracked so that the final formula is just a ombination of the changing variables and constants. (Done in order for the python library to set constraints based on the variables)

* The objective cell is backtracked the same way constraints are backtracked.

* After that, both the objective cell and the constraints are evaluated by the library.

* The values obtained after optimization for the changing variables are then pasted into their respective cells. No manual intervention is needed for this step. 

We'll now deep dive into the code and the different modules and functions defined in it!
