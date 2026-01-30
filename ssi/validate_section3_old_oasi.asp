<!-- Start validate ver 2.0 10/29/2001	-->

<script language="JavaScript">
<!--

	function isPosInteger(inputVal) {// 9/21/2001
		var inputStr = inputVal.toString();
		if ( inputStr.length == 0 ) { return false }
		if ( isNaN(parseInt(inputStr)) ) { return false }
		return true
		}
		
	function validate(lblVersion) {
		var c
		var ok
		form = document.editForm;
	
	// sex	
		if ( form.sex[0].checked || form.sex[1].checked ) {
			} else {
			alert ("Please tell us if you are male or female.");
			form.sex[0].focus();
			return (false);
			}

	// age			
		if (form.age.value < 9 || form.age.value > 100 || !isPosInteger(form.age.value) ) {
			alert("Please enter an age between 10 and 99.");
			form.age.focus();
			form.age.select();
			return (false);
			}
	  
	// citizenship - 1/14/01 Changed to a drop down menu
		if ( form.citizenship.options[form.citizenship.selectedIndex].value == 0 ) {
		    alert("Please choose the country you are a citizen of.");
			form.citizenship.focus();
			return (false);
			}

	// race
		if (form.race1.checked || form.race2.checked || form.race3.checked || form.race4.checked || form.race5.checked || form.race6.checked ) {
			// ok
			} else {
				alert("Please select your race.  Check all that apply.");
				form.race1.focus();
				return (false);
			}

	if (lblVersion == "13R") {// ASI only field
		// marital_status
			if (form.marital_status.selectedIndex == 0 ) {
				alert('Please choose your marital status from the drop down list');
				form.marital_status.focus();
				return (false);
				}
		// children
			if (form.children.selectedIndex == 0 ) {
				alert('Please choose how many children you have from the drop down list');
				form.children.focus();
				return (false);
				}

		}//end ASI only fields

	// completed_education
		if (form.completed_education.selectedIndex == 0 ) {
			alert('Please choose how many years of education you have completed from the drop down list');
			form.completed_education.focus();
			return (false);
			}

	// highest_degree
		ok = 0	
		for ( c = 0 ; c < 7 ; c++ ) {
			if ( form.highest_degree[c].checked ) {
				ok = 1
				break;
				}
			}
			if ( ok == 0 ) {
				alert ("Please tell us the highest degree you hold.")
				form.highest_degree[0].focus();
				return (false);
				}

			if ( c == 6 ) {
				if (form.other_degree.value.length < 3 ) {
					alert ("Please tell us the type of degree you hold.");
					form.highest_degree[0].focus();
					form.other_degree.focus();
					return (false);
					}
				}

	// ASI only fields
		if (lblVersion == "13R") {// ASI only field
		// degree_field - 1/14/01 Changed to a drop down menu
			if ( form.degree_field.options[form.degree_field.selectedIndex].value == 0 ) {
				alert ("Please choose the field in which your highest degree was earned.");
				form.degree_field.focus();
				form.degree_field.select();
				return (false);
				}

		// MAJOR2 - 8/13/01 
			if ( form.MAJOR2.options[form.MAJOR2.selectedIndex].value == 0 ) {
				alert ("Please choose the field in which your second degree was earned.");
				form.MAJOR2.focus();
				form.MAJOR2.select();
				return (false);
				}
				
		// student_status
			if (form.student_status.selectedIndex == 0 ) {
				alert('Please select your student status from the drop down list');
				form.student_status.focus();
				return (false);
				}

		// work_history
			if ( form.work_history[0].checked || form.work_history[1].checked ) {
				} else {
				alert ("Please tell us about your work history.");
				form.work_history[0].focus();
				return (false);
				}

		// part_time - years
			if (form.part_time.value < 0 || form.part_time.value > 100 || !isPosInteger(form.part_time.value) ) {
				alert("Please tell us how many years you have worked part-time. ( 0 - 100)");
				form.work_history[0].focus();
				form.part_time.focus();
				form.part_time.select();
				return (false);
				}
	  
		// full_time - years
			if (form.full_time.value < 0 || form.full_time.value > 100 || !isPosInteger(form.full_time.value) ) {
				alert("Please tell us how many years you have worked full-time. ( 0 - 100)");
				form.work_history[0].focus();
				form.full_time.focus();
				form.full_time.select();
				return (false);
				}

		// current occupational status
		// employed_full_time
			if ( form.employed_full_time[0].checked || form.employed_full_time[1].checked ) {
				} else {
				alert ("Please tell us if you are employed full-time.");
				form.employed_full_time[0].focus();
				return (false);
				}
				
		// employed_part_time
			if ( form.employed_part_time[0].checked || form.employed_part_time[1].checked ) {
				} else {
				alert ("Please tell us if you are employed part-time.");
				form.employed_full_time[0].focus();
				return (false);
				}

		// unemployed
			if ( form.unemployed[0].checked || form.unemployed[1].checked ) {
				} else {
				alert ("Please tell us if you are unemployed.");
				form.employed_full_time[0].focus();
				form.unemployed[0].focus();
				return (false);
				}

		// retired
			if ( form.retired[0].checked || form.retired[1].checked ) {
				} else {
				alert ("Please tell us if you are retired.");
				form.retired[0].focus();
				return (false);
				}

		// homemaker_part_time
			if ( form.homemaker_part_time[0].checked || form.homemaker_part_time[1].checked ) {
				} else {
				alert ("Please tell us if you are a homemaker part-time.");
				form.homemaker_part_time[0].focus();
				return (false);
				}
				
		// homemaker_full_time	
			if ( form.homemaker_full_time[0].checked || form.homemaker_full_time[1].checked ) {
				} else {
				alert ("Please tell us if you are a homemaker full-time.");
				form.homemaker_full_time[0].focus();
				return (false);
				}

		// volunteer	
			if ( form.volunteer[0].checked || form.volunteer[1].checked ) {
				} else {
				alert ("Please tell us if you are a volunteer.");
				form.volunteer[0].focus();
				return (false);
				}

		}//end ASI only field

	// level_within_work
		ok = 0	
		for ( c = 0 ; c < 7 ; c++ ) {
			if ( form.level_within_work[c].checked ) {
				ok = 1
				break;
				}
			}
		if ( ok == 0 ) {
			alert ("Please select a level within your work organization.")
			form.level_within_work[0].focus();
			return (false);
			}
				
		if ( c == 5 ) {
			if (form.other_level.value.length < 3 ) {
				alert ("Please describe the level within your work organization in more detail.");
				form.level_within_work[0].focus();
				form.other_level.focus();
				form.other_level.select();
				return (false);
				}
			}

	// years_at_present
		if (form.years_at_present.value < 0 || form.years_at_present.value > 100 || !isPosInteger(form.years_at_present.value) ) {
			alert("Please enter the number of years at your present organizational level.");
			form.years_at_present.focus();
			form.years_at_present.select();
			return (false);
			}
	  
	// current_occupation - SOC COde
		if ( lblVersion == "13R" ) {
			if (form.work_history[1].checked ) {// check if work_history[1] = yes 
				if ( !checkSOC() ) { return (false) }
				}
			} else {// oasi - check code always
				if ( !checkSOC() ) { return (false) }
				}

	// current_job_title
	  	if ( form.current_job_title.value.length < 3 ) {
			alert ("Please enter your current job title.");
			form.current_job_title.focus();
			form.current_job_title.select();
			return (false);
			}
	// employer_type
	  	ok = 0	
		for ( c = 0 ; c < 7 ; c++ ) {
			if ( form.employer_type[c].checked ) {
				ok = 1
				break;
				}
			}
		if ( ok == 0 ) {
			alert ("Please select a level within your work organization.")
			form.employer_type[0].focus();
			return (false);
			}
				
		if ( c == 6 ) {
			if (form.other_employer.value.length < 3 ) {
				alert ("Please describe the level within your work organization in more detail.");
				form.employer_type[0].focus();
				form.other_employer.focus();
				form.other_employer.select();
				return (false);
				}
			}
			
	// naicsCode
		if ( lblVersion == "13R" ) {
			if (form.work_history[1].checked ) {// check if work_history[1] = yes 
				if ( !checkNAICS() ) { return (false) }
				}
			} else {// oasi - check code always
				if ( !checkNAICS() ) { return (false) }
				}
			
	  return (true);		
	}// end validate
			
	function checkSOC () {
		if (form.current_occupation.value < 0 || form.current_occupation.value > 9999 || !isPosInteger(form.current_occupation.value) ) {
			alert("Please use the SOC lookup utility to find the correct four digit code.");
			form.current_occupation.focus();
			form.current_occupation.select();
			return (false);
			}

		if ( form.current_occupation.value.length < 4 ) {
			alert ("Please use the SOC lookup utility to find the correct four digit code.");
			form.current_occupation.focus();
			form.current_occupation.select();
			return (false);
			}
		
		if ( form.current_occupation_text.value == '' ) {
			alert ("Please enter a text description for your current occupation.");
			form.current_occupation_text.focus();
			form.current_occupation_text.select();
			return (false);
			}
			
		if ( isPosInteger(form.current_occupation_text.value)) {
			alert ("Please enter the SOC code in the field below and a text description for your current occupation.");
			form.current_occupation_text.focus();
			form.current_occupation_text.select();
			return (false);
			}	
			
		return (true);
		}
			
	function checkNAICS() {
		if ( !isPosInteger(form.naicsCode.value) || form.naicsCode.value.length != 6) {
			alert("Please use the NAICS lookup utility to find the correct six digit code.");
			form.naicsCode.focus();
			form.naicsCode.select();
			return (false);
			}
			
		if ( form.naicsCode.value.length < 6 ) {
			alert ("Please use the NAICS lookup utility to find the correct six digit code.");
			form.naicsCode.focus();
			form.naicsCode.select();
			return (false);
			}
			
		if ( form.employers_field_text.value == '' ) {
			alert ("Please enter a text description for your employers field or business.");
			form.employers_field_text.focus();
			form.employers_field_text.select();
			return (false);
			}
			
		if ( isPosInteger(form.employers_field_text.value)) {
			alert ("Please enter the NAICS code in the field below and a text description for your employers field or business.");
			form.employers_field_text.focus();
			form.employers_field_text.select();
			return (false);
			}
			
		return (true);
		}

//-->
</script>
<!-- End validate -->