                         
					                                     	 *Import wave 4 extracted variables
						 
 import excel "/Users/ibiyetamgeorge/Desktop/MS_thesis /Wave 4 /Wave_4_combined.xlsx", sheet("Sheet1") firstrow clear

rename wt_wave4 hh_weight
* -----------------------------------------------------------------------------------------------------------------------
* Household ID was cleaned in Excel and stored as hhid_clean.
* Drop original hhid and rename cleaned version for consistency.
* -----------------------------------------------------------------------------------------------------------------------
drop hhid
rename hhid_clean hhid

*--------------------------------------------------------------------
* Attach state value labels
*--------------------------------------------------------------------

label define statelbl ///
1 "Abia" ///
2 "Adamawa" ///
3 "Akwa Ibom" ///
4 "Anambra" ///
5 "Bauchi" ///
6 "Bayelsa" ///
7 "Benue" ///
8 "Borno" ///
9 "Cross River" ///
10 "Delta" ///
11 "Ebonyi" ///
12 "Edo" ///
13 "Ekiti" ///
14 "Enugu" ///
15 "Gombe" ///
16 "Imo" ///
17 "Jigawa" ///
18 "Kaduna" ///
19 "Kano" ///
20 "Katsina" ///
21 "Kebbi" ///
22 "Kogi" ///
23 "Kwara" ///
24 "Lagos" ///
25 "Nasarawa" ///
26 "Niger" ///
27 "Ogun" ///
28 "Ondo" ///
29 "Osun" ///
30 "Oyo" ///
31 "Plateau" ///
32 "Rivers" ///
33 "Sokoto" ///
34 "Taraba" ///
35 "Yobe" ///
36 "Zamfara" ///
37 "FCT"

label values state statelbl

*--------------------------------------------------------------------
* Attach value labels so names still display in output
*--------------------------------------------------------------------

label define zonelbl ///
1 "North Central" ///
2 "North East" ///
3 "North West" ///
4 "South East" ///
5 "South South" ///
6 "South West"

label values zone zonelbl

* -----------------------------------------------------------------------------------------------------------------------
* Sector variable is coded as 1 = Urban and 2 = Rural.
* Apply value labels to improve clarity in outputs and tables.
* -----------------------------------------------------------------------------------------------------------------------

label define sector_lbl 1 "Urban" 2 "Rural"
label values sector sector_lbl

* -----------------------------------------------------------------------------------------------------------------------
* Head gender coded as 1 = Male, 2 = Female
* -----------------------------------------------------------------------------------------------------------------------
label define Headgender_lbl 1 "Male" 2 "Female"
label values head_gender Headgender_lbl

* -----------------------------------------------------------------------------------------------------------------------
* Marital status of household head (original survey coding)
* -----------------------------------------------------------------------------------------------------------------------
label define headmar_lbl ///
    1 "Married (monogamous)" ///
    2 "Married (polygamous)" ///
    3 "Informal/loose union" ///
    4 "Divorced" ///
    5 "Separated" ///
    6 "Widowed" ///
    7 "Never married"

label values head_marital headmar_lbl

* -----------------------------------------------------------------------------------------------------------------------
* Drop individual-level IDs used only for data extraction
* -----------------------------------------------------------------------------------------------------------------------
drop Indiv hhid_indiv

* -----------------------------------------------------------------------------------------------------------------------
* Raw food insecurity score dropped in favor of normalized measure
* -----------------------------------------------------------------------------------------------------------------------
drop fis_score

* -----------------------------------------------------------------------------------------------------------------------
* Indicator for whether the household received remittances (1 = Yes, 2 = No)
* -----------------------------------------------------------------------------------------------------------------------
label define remit_lbl 1 "Yes" 2 "No"
label values has_remittance_ind remit_lbl

* -----------------------------------------------------------------------------------------------------------------------
* Recode 'no information' category to missing for land use variable
* Land_use: 1 = Uses land, 2 = Does not use land, 0 = No information
* -----------------------------------------------------------------------------------------------------------------------
replace use_land = . if use_land == 0

* -----------------------------------------------------------------------------------------------------------------------
* Apply value labels to land use indicator for clarity in output
* -----------------------------------------------------------------------------------------------------------------------
label define useland_lbl 1 "Uses land" 2 "Does not use land"
label values use_land useland_lbl

* -----------------------------------------------------------------------------------------------------------------------
* Recode manually filled-in zeros to missing for livestock variable
* -----------------------------------------------------------------------------------------------------------------------
replace livestock = . if livestock == 0

* -----------------------------------------------------------------------------------------------------------------------
* Create binary indicator for livestock ownership based on reported information
* -----------------------------------------------------------------------------------------------------------------------
gen owns_livestock = .
replace owns_livestock = 1 if livestock > 0

* -----------------------------------------------------------------------------------------------------------------------
* 1) Fix your "filled with 0" problem first
* -----------------------------------------------------------------------------------------------------------------------
replace occupation = . if occupation==0

* =====================================================================
* OCCUPATION: handle special codes (0-8,96) + 3/4-digit ISCO codes
* Create two variables:
*   (A) occ_special for 0-8,96
*   (B) occ_major_isco for 1-9 based on first digit of 3/4-digit codes
* =====================================================================

* If occupation is string, convert first (skip this if already numeric)
capture confirm numeric variable occupation
if _rc {
    destring occupation, replace force
}

* (A) Special occupation-status categories (0-8, 96)
gen byte occ_special = .
replace occ_special = occupation if inlist(occupation,0,1,2,3,4,5,6,7,8,96)

label define occspecial_lbl ///
0  "Not stated/Unknown" ///
1  "Studying or training" ///
2  "Household/family responsibilities" ///
3  "Household farming/livestock/fishing/forest for household use" ///
4  "Retired or pensioner" ///
5  "Long-term illness/injury/disability" ///
6  "Volunteering/community/charity work" ///
7  "Cultural or leisure activities" ///
8  "Doing nothing" ///
96 "Other (specify)"

label values occ_special occspecial_lbl

* (B) ISCO major group for actual occupation codes (3 or 4 digits)
gen int occ_major_isco = .
replace occ_major_isco = real(substr(string(occupation),1,1)) if occupation>=100 & occupation<.

label define occmaj ///
1 "Managers" ///
2 "Professionals" ///
3 "Technicians/Assoc professionals" ///
4 "Clerical support" ///
5 "Services & sales" ///
6 "Skilled agricultural/fishery" ///
7 "Craft & related trades" ///
8 "Plant/machine operators & assemblers" ///
9 "Elementary occupations"
label values occ_major_isco occmaj


* -----------------------------------------------------------------------------------------------------------------------
* Shock exposure indicator
* shock: 1 = Yes, 2 = No
* -----------------------------------------------------------------------------------------------------------------------
recode shock (2=0), gen(any_shock)

label define yesno 0 "No shock" 1 "Experienced shock"
label values any_shock yesno

gen wave = 4


save wave4, replace
                                                                
																
																
																
																
																
																*Import wave 5 extracted variables
import excel "/Users/ibiyetamgeorge/Desktop/MS_thesis /Wave 5 /wave_5_Combined.xlsx", sheet("Sheet1") firstrow clear
 
 rename Head_age head_age 
 
* -----------------------------------------------------------------------------------------------------------------------
* Household ID was cleaned in Excel and stored as hhid_clean.
* Drop original hhid and rename cleaned version for consistency.
* -----------------------------------------------------------------------------------------------------------------------
drop hhid
rename hhid_clean hhid

* -----------------------------------------------------------------------------------------------------------------------
* Harmonize state identifiers in Wave 5
* Wave 5 records states as names (string), while earlier waves use
* numeric state codes. This block converts state names to numeric
* codes consistent with previous survey waves (1–36 + FCT).
* -----------------------------------------------------------------------------------------------------------------------

* -----------------------------------------------------------------------------------------------------------------------
* Create numeric state code variable
* -----------------------------------------------------------------------------------------------------------------------
gen state_code = .

* -----------------------------------------------------------------------------------------------------------------------
* Assign official Nigerian state codes
* -----------------------------------------------------------------------------------------------------------------------
replace state_code = 1  if state == "Abia"
replace state_code = 2  if state == "Adamawa"
replace state_code = 3  if state == "Akwa Ibom"
replace state_code = 4  if state == "Anambra"
replace state_code = 5  if state == "Bauchi"
replace state_code = 6  if state == "Bayelsa"
replace state_code = 7  if state == "Benue"
replace state_code = 8  if state == "Borno"
replace state_code = 9  if state == "Cross River"
replace state_code = 10 if state == "Delta"
replace state_code = 11 if state == "Ebonyi"
replace state_code = 12 if state == "Edo"
replace state_code = 13 if state == "Ekiti"
replace state_code = 14 if state == "Enugu"
replace state_code = 15 if state == "Gombe"
replace state_code = 16 if state == "Imo"
replace state_code = 17 if state == "Jigawa"
replace state_code = 18 if state == "Kaduna"
replace state_code = 19 if state == "Kano"
replace state_code = 20 if state == "Katsina"
replace state_code = 21 if state == "Kebbi"
replace state_code = 22 if state == "Kogi"
replace state_code = 23 if state == "Kwara"
replace state_code = 24 if state == "Lagos"
replace state_code = 25 if state == "Nasarawa"
replace state_code = 26 if state == "Niger"
replace state_code = 27 if state == "Ogun"
replace state_code = 28 if state == "Ondo"
replace state_code = 29 if state == "Osun"
replace state_code = 30 if state == "Oyo"
replace state_code = 31 if state == "Plateau"
replace state_code = 32 if state == "Rivers"
replace state_code = 33 if state == "Sokoto"
replace state_code = 34 if state == "Taraba"
replace state_code = 35 if state == "Yobe"
replace state_code = 36 if state == "Zamfara"
replace state_code = 37 if state == "FCT"


*--------------------------------------------------------------------
* Define and attach state value labels
*--------------------------------------------------------------------

label define statelbl ///
1 "Abia" ///
2 "Adamawa" ///
3 "Akwa Ibom" ///
4 "Anambra" ///
5 "Bauchi" ///
6 "Bayelsa" ///
7 "Benue" ///
8 "Borno" ///
9 "Cross River" ///
10 "Delta" ///
11 "Ebonyi" ///
12 "Edo" ///
13 "Ekiti" ///
14 "Enugu" ///
15 "Gombe" ///
16 "Imo" ///
17 "Jigawa" ///
18 "Kaduna" ///
19 "Kano" ///
20 "Katsina" ///
21 "Kebbi" ///
22 "Kogi" ///
23 "Kwara" ///
24 "Lagos" ///
25 "Nasarawa" ///
26 "Niger" ///
27 "Ogun" ///
28 "Ondo" ///
29 "Osun" ///
30 "Oyo" ///
31 "Plateau" ///
32 "Rivers" ///
33 "Sokoto" ///
34 "Taraba" ///
35 "Yobe" ///
36 "Zamfara" ///
37 "FCT"

label values state_code statelbl

* -----------------------------------------------------------------------------------------------------------------------
* Replace original string state variable with numeric coded version
* -----------------------------------------------------------------------------------------------------------------------

drop state
rename state_code state

*--------------------------------------------------------------------
* Wave 5: Convert string zone names to numeric zone codes (1–6)
* Matches Wave 4 coding:
* 1 North Central, 2 North East, 3 North West,
* 4 South East, 5 South South, 6 South West
*--------------------------------------------------------------------

gen zone_code = .

replace zone_code = 1 if zone == "North Central"
replace zone_code = 2 if zone == "North East"
replace zone_code = 3 if zone == "North West"
replace zone_code = 4 if zone == "South East"
replace zone_code = 5 if zone == "South South"
replace zone_code = 6 if zone == "South West"

*--------------------------------------------------------------------
* Attach value labels so names still display in output
*--------------------------------------------------------------------

label define zonelbl ///
1 "North Central" ///
2 "North East" ///
3 "North West" ///
4 "South East" ///
5 "South South" ///
6 "South West"

label values zone_code zonelbl

*--------------------------------------------------------------------
* Replace original string zone with numeric coded version
*--------------------------------------------------------------------

drop zone
rename zone_code zone

*--------------------------------------------------------------------
* Wave 5: Convert string sector (URBAN/RURAL) to numeric codes
* Matches Wave 4 coding:
* 1 = Urban, 2 = Rural
*--------------------------------------------------------------------

gen sector_code = .

replace sector_code = 1 if sector == "URBAN"
replace sector_code = 2 if sector == "RURAL"

*--------------------------------------------------------------------
* Attach value labels for readability
*--------------------------------------------------------------------

label define sectorlbl ///
1 "Urban" ///
2 "Rural"

label values sector_code sectorlbl

*--------------------------------------------------------------------
* Replace original string sector with numeric coded version
*--------------------------------------------------------------------

drop sector
rename sector_code sector

*--------------------------------------------------------------------
* Clean head_gender variable
* Original values are strings: "1. MALE", "2. FEMALE"
* Convert to numeric: 1 = Male, 2 = Female
*--------------------------------------------------------------------

gen head_gender_code = .

replace head_gender_code = 1 if strpos(Head_gender, "MALE")
replace head_gender_code = 2 if strpos(Head_gender, "FEMALE")

*--------------------------------------------------------------------
* Attach value labels
*--------------------------------------------------------------------

label define genderlbl ///
1 "Male" ///
2 "Female"

label values head_gender_code genderlbl

*--------------------------------------------------------------------
* Replace original variable with cleaned numeric version
*--------------------------------------------------------------------

drop Head_gender
rename head_gender_code head_gender

*-----------------------------------------------------------------------------------------
* Fix head_marital: convert "1. MARRIED (MONOGAMOUS)" style strings to numeric + labeled
*-----------------------------------------------------------------------------------------

gen head_marital_num = real(substr(Head_marital, 1, strpos(Head_marital, ".") - 1))
drop Head_marital
rename head_marital_num head_marital

label define marital_lbl ///
1 "Married (Monogamous)" ///
2 "Married (Polygamous)" ///
3 "Informal/Loose union" ///
4 "Divorced" ///
5 "Separated" ///
6 "Widowed" ///
7 "Never married"

label values head_marital marital_lbl

* -----------------------------------------------------------------------------------------------------------------------
* Drop individual-level IDs used only for data extraction
* -----------------------------------------------------------------------------------------------------------------------
drop indiv hhid_indiv

* -----------------------------------------------------------------------------------------------------------------------
* Raw food insecurity score dropped in favor of normalized measure
* -----------------------------------------------------------------------------------------------------------------------
drop fis_score

* -----------------------------------------------------------------------------------------------------------------------
* Indicator for whether the household received remittances (1 = Yes, 2 = No)
* -----------------------------------------------------------------------------------------------------------------------
label define remit_lbl 1 "Yes" 2 "No"
label values has_remittance_ind remit_lbl

* -----------------------------------------------------------------------------------------------------------------------
* Apply value labels to land use indicator for clarity in output
* -----------------------------------------------------------------------------------------------------------------------
label define useland_lbl 1 "Uses land" 2 "Does not use land"
label values use_land useland_lbl

* --------------------------------------------------------------------------------
* Livestock variable: 0 was manually used to indicate "not reported"
* Convert string "0" values to missing
* --------------------------------------------------------------------------------
replace livestock = "" if trim(livestock) == "0"

* Convert livestock from string to numeric after cleaning
destring livestock, replace

* -----------------------------------------------------------------------------------------------------------------------
* Create binary indicator for livestock ownership based on reported information
* -----------------------------------------------------------------------------------------------------------------------
gen has_livestock = .
replace has_livestock = 0 if livestock == .
replace has_livestock = 1 if livestock > 0

label define hasliv_lbl 0 "No livestock / not reported" 1 "Owns livestock"
label values has_livestock hasliv_lbl
label variable has_livestock "Household owns any livestock"


* =====================================================================
* FIX occupation (string like "3253. Community health workers" or "4. Retired or pensioner")
* -> numeric occupation_code
* -> occ_special (0-8,96)
* -> occ_major_isco (ISCO major groups 1-9 for 3/4-digit codes)
* =====================================================================

* 1) Extract the numeric part BEFORE the dot into a new numeric variable
gen int occupation_code = real(regexs(1)) if regexm(Occupation, "^([0-9]+)\.")

* If some rows have spaces before the number, use this instead (uncomment if needed)
* replace occupation_code = real(regexs(1)) if missing(occupation_code) & regexm(occupation, "^\s*([0-9]+)\.")

* Quick check
tab occupation_code, missing

* 2) Special categories (0-8, 96) — these are NOT ISCO occupations
gen byte occ_special = .
replace occ_special = occupation_code if inlist(occupation_code,0,1,2,3,4,5,6,7,8,96)

label define occspecial_lbl ///
0  "Not stated/Unknown" ///
1  "Studying or training" ///
2  "Household/family responsibilities" ///
3  "Household farming/livestock/fishing/forest for household use" ///
4  "Retired or pensioner" ///
5  "Long-term illness/injury/disability" ///
6  "Volunteering/community/charity work" ///
7  "Cultural or leisure activities" ///
8  "Doing nothing" ///
96 "Other (specify)"
label values occ_special occspecial_lbl

* 3) ISCO major groups for actual occupation codes (3/4 digits like 110, 1439, 3253, 8322, 9613)
gen byte occ_major_isco = .
replace occ_major_isco = floor(occupation_code/1000) if occupation_code>=100 & occupation_code<.

label define occmaj ///
1 "Managers" ///
2 "Professionals" ///
3 "Technicians/Assoc professionals" ///
4 "Clerical support" ///
5 "Services & sales" ///
6 "Skilled agricultural/fishery" ///
7 "Craft & related trades" ///
8 "Plant/machine operators & assemblers" ///
9 "Elementary occupations"
label values occ_major_isco occmaj


* -----------------------------------------------------------------------------------------------------------------------
* Shock exposure indicator
* shock: 1 = Yes, 2 = No
* -----------------------------------------------------------------------------------------------------------------------
recode shock (2=0), gen(any_shock)

label define yesno 0 "No shock" 1 "Experienced shock"
label values any_shock yesno

*--------------------------------------------*
* Clean Insti_sup
*--------------------------------------------*
* Make sure we are working with a string version first
capture confirm string variable Insti_sup
if _rc == 0 {

    * Convert whitespace-only to "0"
    replace Insti_sup = "0" if strlen(trim(Insti_sup))==0

    * Convert to numeric
    destring Insti_sup, replace
}

* Now enforce: only 0/1 or missing (missing should be 0 if blank meant no)
replace Insti_sup = 0 if missing(Insti_sup)

* Check values
assert inlist(Insti_sup,0,1)

*--------------------------------------------*
* Clean Inst_sup_val in Wave 5
*--------------------------------------------*

* If Inst_sup_val is string, clean and convert
capture confirm string variable Inst_sup_val
if _rc == 0 {

    * Remove commas and spaces (e.g., "21,000" -> "21000")
    replace Inst_sup_val = subinstr(Inst_sup_val, ",", "", .)
    replace Inst_sup_val = subinstr(Inst_sup_val, " ", "", .)

    * Convert blank to 0 (no support amount)
    replace Inst_sup_val = "0" if Inst_sup_val == ""

    * Convert to numeric
    destring Inst_sup_val, replace
}

* Optional checks (edit if negatives are possible, usually they are not)
assert Inst_sup_val >= 0 if Inst_sup_val < .
compress

* Remove commas if present (just in case)
replace wt_wave5 = subinstr(wt_wave5, ",", "", .)

* Convert blank to missing
replace wt_wave5 = "" if trim(wt_wave5)=="."

* Convert to numeric
destring wt_wave5, replace

*---------------------------------------------------
*Match naming in wave 4 before append 
*---------------------------------------------------
rename wt_wave5 hh_weight
rename Child children 
rename Working_Age working_age
rename Elderly elderly 
rename any_fis any_ins
rename sev_ins severe_score 
rename occupation_code occupation


gen wave = 5
save wave5, replace
 
 
                                                                                  * Append both files *


use wave4, clear
append using wave5

sort hhid wave
list hhid wave head_gender Insti_sup Inst_sup_val in 1/40, sepby(hhid)

*============================================================*
* 1) Load appended Wave 4–5 data + basic cleaning
*============================================================*

* Drop observations with missing household ID
drop if missing(hhid)

* Sort for panel work
sort hhid wave

* Check waves
tab wave

* Check if any household has repeated wave values
duplicates report hhid wave


*============================================================*
* 2) Declare panel + balanced indicator
*============================================================*

* Declare panel structure
xtset hhid wave

* Count number of waves observed per household
bysort hhid: gen n_waves = _N

* Balanced 2-wave indicator
gen balanced2 = (n_waves==2)

* Check balance
tab n_waves
tab balanced2

*============================================================*
* 3) Treatment: Female headship + transitions
*============================================================*

* Drop the single missing head_gender observation
drop if missing(head_gender)

* Female-headed household indicator
gen female_head = (head_gender == 2)
label define yesno 0 "No" 1 "Yes", replace
label values female_head yesno
label var female_head "Household is female-headed"

* Create lag (previous wave)
bysort hhid (wave): gen female_head_lag = female_head[_n-1]

* Switching indicator (only where lag exists)
gen switched = (female_head != female_head_lag) if female_head_lag < .
label values switched yesno
label var switched "Headship gender changed since previous wave"

* Direction of switching
gen became_female = (female_head_lag==0 & female_head==1) if female_head_lag < .
gen became_male   = (female_head_lag==1 & female_head==0) if female_head_lag < .
label values became_female yesno
label values became_male yesno
label var became_female "Transition: male -> female headship"
label var became_male   "Transition: female -> male headship"

* Household-level ever switched indicator
bysort hhid: egen ever_switched = max(switched)
label values ever_switched yesno
label var ever_switched "Household ever switched headship (W4-W5)"

* Quick diagnostics
tab female_head wave, col
tab ever_switched if balanced2==1
tab female_head_lag female_head if switched==1 & balanced2==1


*============================================================*
* 4A) Outcome checks: nom_fis_score
*============================================================*

describe nom_fis_score
summ nom_fis_score, detail
tab wave, sum(nom_fis_score)


*============================================================*
* 4B) Main causal model: Household Fixed Effects
*============================================================*
xtreg nom_fis_score female_head i.wave if balanced2==1, fe vce(cluster hhid)


*============================================================*
* 4C) Robustness: Switchers-only sample
*============================================================*
xtreg nom_fis_score female_head i.wave if balanced2==1 & ever_switched==1, fe vce(cluster hhid)

*============================================================*
* 4D) Main causal model + time-varying controls (HH Fixed Effects)
* Outcome: nom_fis_score
* Treatment: female_head (1=female-headed)
* Sample: balanced 2-wave panel only
* SE: clustered at household level
*============================================================*

* Ensure panel is set (run once)
xtset hhid wave

* Keep balanced panel (optional, if already created)
bysort hhid: gen n_waves = _N
gen balanced2 = (n_waves==2)

* Check missingness on key vars before regression
misstable summarize nom_fis_score female_head hhsize children working_age elderly Insti_sup if balanced2==1

* Baseline FE (already did, but keep here for reference)
xtreg nom_fis_score female_head i.wave if balanced2==1, fe vce(cluster hhid)


* FE + time-varying controls
xtreg nom_fis_score female_head i.wave ///
      hhsize children working_age elderly Insti_sup ///
      if balanced2==1, fe vce(cluster hhid)


*--------------------------------------------*
* Clean shock controls
*--------------------------------------------*

* Preferred: any_shock already binary (No/Yes)
tab any_shock, missing

* If any_shock is string, convert to numeric 0/1
capture confirm string variable any_shock
if _rc==0 {
    gen byte any_shock_bin = .
    replace any_shock_bin = 0 if inlist(lower(trim(any_shock)),"no","0")
    replace any_shock_bin = 1 if inlist(lower(trim(any_shock)),"yes","1")
    label define yesno0 0 "No" 1 "Yes", replace
    label values any_shock_bin yesno0
}
else {
    * If it's already numeric with value labels, just make a 0/1 copy
    gen byte any_shock_bin = (any_shock==1) if any_shock < .
    label define yesno0 0 "No" 1 "Yes", replace
    label values any_shock_bin yesno0
}

tab any_shock_bin, missing




*============================================================*
* 4E) Main Causal Model with Time-Varying Controls
*
* Research Question:
* What is the causal impact of becoming female-headed on 
* household food insecurity?
*
* Specification:
* - Outcome: nom_fis_score (normalized food insecurity index)
* - Treatment: female_head (1 = female-headed household)
* - Controls:
*     • children
*     • working_age
*     • elderly
*     • any_shock_bin (household experienced shock)
* - Time fixed effects: i.wave
* - Household fixed effects: FE (within estimator)
* - Sample: Balanced 2-wave panel only (balanced2==1)
* - Standard errors clustered at household level
*
* Identification:
* Effect identified from within-household changes in headship
* between Wave 4 and Wave 5.
*============================================================*

xtreg nom_fis_score female_head i.wave children working_age elderly any_shock_bin if balanced2==1, fe vce(cluster hhid)

*============================================================*
* 4F) Transition Model: Direction of Headship Change
*
* Purpose:
* To distinguish between different types of headship transitions:
*   - became_female: Male → Female transition
*   - became_male:   Female → Male transition
*
* This specification allows asymmetric effects of transitions
* on household food insecurity.
*
* Specification:
* - Outcome: nom_fis_score
* - Treatment variables:
*       became_female (1 if transitioned to female-headed)
*       became_male   (1 if transitioned to male-headed)
* - Controls:
*       children
*       working_age
*       elderly
*       any_shock_bin
* - Time fixed effects: i.wave
* - Household fixed effects (within estimator)
* - Sample restricted to balanced two-wave households
* - Standard errors clustered at household level
*
* Identification:
* Effects are identified from within-household transitions
* between Wave 4 and Wave 5.
*============================================================*


capture drop became_female became_male
capture drop female_head_w4 base_female

* Identify baseline headship in wave 4
bysort hhid (wave): gen female_head_w4 = female_head if wave==4
bysort hhid: egen base_female = max(female_head_w4)

* Transition indicators
gen became_female = (base_female==0 & female_head==1)
gen became_male   = (base_female==1 & female_head==0)

replace became_female = 0 if became_female==.
replace became_male   = 0 if became_male==.

xtreg nom_fis_score became_female became_male i.wave children working_age elderly any_shock_bin if balanced2==1, fe vce(cluster hhid)



*============================================================*
* 5A) Heterogeneity Test: Rural vs Urban
*
* Objective:
* Test whether the effect of female headship on food insecurity
* differs between rural and urban households.
*
* Variable construction:
* sector: 1 = Urban, 2 = Rural
* rural  = 1 if Rural, 0 if Urban
*
* Specification:
* - Outcome: nom_fis_score
* - Treatment: female_head
* - Interaction: female_head × rural
* - Controls: children, working_age, elderly, any_shock_bin
* - Time fixed effects: i.wave
* - Household fixed effects
* - Sample: Balanced 2-wave panel only
* - SE clustered at household level
*
* Interpretation:
* The interaction term (female_head#rural) captures whether
* the impact of female headship is stronger in rural areas.
*============================================================*


gen rural = (sector==2) if sector<.
label define rural_lbl 0 "Urban" 1 "Rural", replace
label values rural rural_lbl

xtreg nom_fis_score female_head##i.rural i.wave children working_age elderly any_shock_bin if balanced2==1, fe vce(cluster hhid)

*============================================================*
*5B) Heterogeneity Test: shock vs No shock 


xtreg nom_fis_score female_head##i.any_shock_bin i.wave children working_age elderly if balanced2==1, fe vce(cluster hhid)


*============================================================*
*5B) Heterogeneity Test: Transition × Rural

xtreg nom_fis_score became_female##i.rural i.wave children working_age elderly any_shock_bin if balanced2==1, fe vce(cluster hhid)

*============================================================*
* TABLE 1: Summary Statistics by Wave (Balanced Panel)
* Export to Word (DOCX) with matched N in Wave 4 and Wave 5
*============================================================*

preserve
keep if balanced2==1

* Household-level complete-case restriction (drops HH if missing in either wave)
bysort hhid: egen hh_miss = max(missing(nom_fis_score, female_head, rural, children, working_age, elderly, any_shock_bin))
drop if hh_miss==1
drop hh_miss

* Build matrices
tabstat nom_fis_score female_head rural children working_age elderly any_shock_bin, by(wave) stat(mean sd n) save
matrix W4 = r(Stat1)'
matrix W5 = r(Stat2)'
matrix T1 = W4, W5
matrix colnames T1 = Mean4 SD4 N4 Mean5 SD5 N5
matrix rownames T1 = nom_fis_score female_head rural children working_age elderly any_shock_bin

* Export to Word
putdocx clear
putdocx begin

putdocx paragraph, style(Heading1)
putdocx text ("Table 1. Summary Statistics by Wave (Balanced Panel)")

putdocx paragraph
putdocx table t1 = matrix(T1), rownames colnames

putdocx paragraph
putdocx text ("Notes: Sample restricted to balanced households observed in Waves 4 and 5 and complete-case on all variables shown.")

putdocx save "Table1_SummaryStats.docx", replace

restore

*============================================================*
* TABLE 2: Female Headship and Household Food Insecurity
*============================================================*

* 0) One-time: install estout

cap which esttab
if _rc ssc install estout, replace

* Clear any stored estimates
eststo clear

* Optional: nicer labels for real variables
label variable female_head    "Household is female-headed"
label variable children       "Number of children"
label variable working_age    "Working-age members"
label variable elderly        "Elderly members"
label variable any_shock_bin  "Household experienced shock"


* 1) Run and store models

* Column (1): Baseline FE
xtreg nom_fis_score female_head i.wave if balanced2==1, fe vce(cluster hhid)
eststo col1
estadd scalar households = e(N_g)


* Column (2): Switchers only
xtreg nom_fis_score female_head i.wave if balanced2==1 & ever_switched==1, fe vce(cluster hhid)
eststo col2
estadd scalar households = e(N_g)

* Column (3): FE + controls
xtreg nom_fis_score female_head i.wave children working_age elderly any_shock_bin if balanced2==1, fe vce(cluster hhid)
eststo col3
estadd scalar households = e(N_g)


* 2) Export table (use delimiter so options work)

esttab col1 col2 col3 using Table2_FE.rtf, replace se star(* 0.10 ** 0.05 *** 0.01) label compress drop(_cons) mtitles("Baseline FE" "Switchers only" "FE + controls") title("Table 2. Female Headship and Household Food Insecurity") stats(N households, labels("Observations" "Households")) addnotes("Household fixed effects included in all models. Wave fixed effects included. Standard errors clustered at the household level.")

*============================================================*
* TABLE 3: Headship Transitions and Household Food Insecurity
*============================================================*

* 0) One-time: install estout
cap which esttab
if _rc ssc install estout, replace

* Clear any stored estimates
eststo clear


* 1) Construct headship transition indicators (W4 -> W5)

* Clean up if rerunning
capture drop female_head_w4 base_female became_female became_male

* Baseline headship status in Wave 4
bysort hhid (wave): gen female_head_w4 = female_head if wave==4
bysort hhid: egen base_female = max(female_head_w4)

* Transition indicators (defined for balanced panel)
gen became_female = (base_female==0 & female_head==1) if balanced2==1
gen became_male   = (base_female==1 & female_head==0) if balanced2==1

* Replace missing with 0 for balanced households
replace became_female = 0 if missing(became_female) & balanced2==1
replace became_male   = 0 if missing(became_male) & balanced2==1

* Optional: nicer labels for table display
label variable became_female  "Transition: male to female headship"
label variable became_male    "Transition: female to male headship"
label variable children       "Number of children"
label variable working_age    "Working-age members"
label variable elderly        "Elderly members"
label variable any_shock_bin  "Household experienced shock"


* 2) Run and store models


* Column (1): Transitions FE
xtreg nom_fis_score became_female became_male i.wave if balanced2==1, fe vce(cluster hhid)
eststo col1
estadd scalar households = e(N_g)

* Column (2): Transitions FE + controls
xtreg nom_fis_score became_female became_male i.wave children working_age elderly any_shock_bin if balanced2==1, fe vce(cluster hhid)
eststo col2
estadd scalar households = e(N_g)


* 3) Export table

esttab col1 col2 using Table3_Transitions.rtf, replace se star(* 0.10 ** 0.05 *** 0.01) label compress drop(_cons) mtitles("Transitions FE" "Transitions FE + controls") title("Table 3. Headship Transitions and Household Food Insecurity") stats(N households, labels("Observations" "Households")) addnotes("Household fixed effects included in all models. Wave fixed effects included. Standard errors clustered at the household level.")


*============================================================*
* TABLE 4: Heterogeneity in the Effect of Female Headship
*============================================================*

* 0) One-time: install estout (gives esttab/eststo/estadd)
cap which esttab
if _rc ssc install estout, replace

* Clear stored estimates
eststo clear

* 1) Create clean dummies and interaction terms (avoids messy "Yes" rows)

* Wave fixed effect for a 2-wave panel
cap drop wave5
gen byte wave5 = (wave==5)
label variable wave5 "Wave 5"

* Make sure rural is clean 0/1 (you already built it, but force as byte)
cap drop rural_bin
gen byte rural_bin = (sector==2) if sector<.
label define rural_lbl 0 "Urban" 1 "Rural", replace
label values rural_bin rural_lbl
label variable rural_bin "Rural"

* Interaction terms (clean coefficient names)
cap drop fh_rural fh_shock
gen double fh_rural = female_head * rural_bin
label variable fh_rural "Female-headed × rural"

gen double fh_shock = female_head * any_shock_bin
label variable fh_shock "Female-headed × shock"

* Optional: nicer label for female_head + shock
* Clean variable labels for Table 4
label variable female_head "Household is female-headed"
label variable fh_rural "Female-headed × rural"
label variable any_shock_bin "Household experienced shock"
label variable fh_shock "Female-headed × shock"
label variable wave5 "Wave 5"
label variable children "Number of children"
label variable working_age "Working-age members"
label variable elderly "Elderly members"

* 2) Run and store models

* Column (1): Female headship × rural (FE)
xtreg nom_fis_score female_head fh_rural wave5 children working_age elderly any_shock_bin if balanced2==1, fe vce(cluster hhid)
eststo t4c1
estadd scalar households = e(N_g)

* Column (2): Female headship × shock (FE)
xtreg nom_fis_score female_head any_shock_bin fh_shock wave5 children working_age elderly if balanced2==1, fe vce(cluster hhid)
eststo t4c2
estadd scalar households = e(N_g)

* Column (3): Full heterogeneity model (both interactions) (FE)
xtreg nom_fis_score female_head fh_rural any_shock_bin fh_shock wave5 children working_age elderly if balanced2==1, fe vce(cluster hhid)
eststo t4c3
estadd scalar households = e(N_g)

* 3) Export a clean combined table
* Note: keep() ensures only the rows you care about show up (no Urban/Rural "Yes" clutter)
esttab t4c1 t4c2 t4c3 using Table4_Heterogeneity.rtf, replace se star(* 0.10 ** 0.05 *** 0.01) label compress keep(female_head fh_rural any_shock_bin fh_shock wave5 children working_age elderly) mtitles("Female headship × rural" "Female headship × shock" "Full heterogeneity model") title("Table 4. Heterogeneity in the Effect of Female Headship on Food Insecurity") stats(N households, labels("Observations" "Households")) addnotes("Household fixed effects included in all models. Wave fixed effects included. Standard errors clustered at the household level.")


save merged_data

