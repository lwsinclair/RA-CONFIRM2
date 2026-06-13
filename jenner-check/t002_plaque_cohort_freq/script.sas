/* script.sas — t002_plaque_cohort_freq
 *
 * The cohort cross-tabulation pattern that closes AbstractAnalysis.sas
 * (proc freq; table RA*...) applied to the demographic variables carried
 * in the matched cohort. Each table cross-classifies the RA flag against
 * a cohort characteristic, with chi-square for the sex comparison.
 * WORK.DAT is supplied by autoexec.sas (the first 100 records of
 * matched_nearest3.csv).
 */

proc freq data=dat;
  table RA*sexc / nocol nopercent chisq;
  table RA*race_new / nocol nopercent;
  table RA*smoker / nocol nopercent;
  table RA*dm / nocol nopercent;
run;
