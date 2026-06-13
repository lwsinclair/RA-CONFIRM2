/* script.sas — t001_abstract_cohort_counts
 *
 * The Table 1 setup from AbstractAnalysis.sas: recode the RA flag,
 * count distinct patients overall and per stratum with PROC SQL, derive
 * the stratum percentages, and print the cohort. WORK.DAT is supplied by
 * autoexec.sas (the first 100 records of matched_nearest3.csv). The
 * analysis statements below are unchanged from the repository source.
 */

data ra;
set dat;
if RA=1 then RA=1;
if RA=0 then RA=2;
run;

proc contents data=ra;
run;

%let INPUT     = ra;
%let ID        = cleerly_id;
%let STRATA    = RA;

*** DENOMINATOR COUNT ***;
proc sql noprint;
    select count(distinct(&ID)) into :t  from &INPUT;
    select count(distinct(&ID)) into :t1 from &INPUT where &STRATA=1;
    select count(distinct(&ID)) into :t2 from &INPUT where &STRATA=2;

    select count(distinct(&ID)) format = 5. into :tc   from &INPUT;
    select count(distinct(&ID)) format = 5. into :t1c  from &INPUT where &STRATA=1;
    select count(distinct(&ID)) format = 5. into :t2c  from &INPUT where &STRATA=2;
quit;

*** PERCENT***;
data _null_;
  t1pct = put(round(&t1/&t, 0.01)*100, 4.1);
  t2pct = put(round(&t2/&t, 0.01)*100, 4.1);
  call symput('t1pct', t1pct);
  call symput('t2pct', t2pct);
run;

%put NOTE: Total distinct IDs t=&t;
%put NOTE: RA group t1=&t1 (&t1pct pct);
%put NOTE: Non-RA group t2=&t2 (&t2pct pct);

title "RA-CONFIRM2 Matched Cohort - Table 1 Denominators";
proc print data=ra(obs=10) noobs;
  var cleerly_id RA age sexc race_new bmi smoker dm htnc dyslipidn;
run;
