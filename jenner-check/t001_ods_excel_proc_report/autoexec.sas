options obs=100; /* cap input rows for the captured run */
%let lib_in=work; %let p_ech=2022; /* stand-ins for the macro variables the example expects */
data table_2022; /* small stand-in table with the columns the example reads */
  input variable_bs variable_bs2 variable_bs3;
  datalines;
1 1234.5 10
9 2000 20
2 345 30
;
run;
