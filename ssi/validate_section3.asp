<!-- Start validate ver 2.0 10/29/2001	-->
<script language="JavaScript">
<!--

$(document).ready(function(){
	document.editForm.reset();
});

var activeLanguage = '<%=activeLanguage%>';


	function isPosInteger(inputVal) {// 9/21/2001
		var inputStr = inputVal.toString();
		if ( inputStr.length == 0 ) { return false }
		if ( isNaN(parseInt(inputStr)) ) { return false }
		return true
		}

	function scrollToQuestion(divID,errorText){
//		$(".modal-title").text(errorText);
//		$('#myModal').modal('show');

		$("." + divID).addClass("in");			
		$( "#" + divID + "_text" ).text(errorText)

		$('html, body').animate({ scrollTop: $("#" + divID).offset().top-60 }, 'slow');
	}

	function validate(lblVersion,skipSect3) {
		var c
		var ok
		form = document.editForm;
		<%if skipSect3 = "False" then%>
	// sex	1
	// added option for nonbinary 01172020
		if ( form.sex[0].checked || form.sex[1].checked || form.sex[2].checked ) {
  			$(".q1_alert").removeClass("in");
			} else {
			scrollToQuestion("q1_alert","<%=languageGetText(18, "section3_1v", activeLanguage)%>"); //Please tell us if you are male or female.
  			$("#q1_alert").addClass("in");
			return (false);
			}

	// age	2		
		if (form.age.value < 9 || form.age.value > 100 || !isPosInteger(form.age.value) ) {
			scrollToQuestion("q2_alert","<%=languageGetText(18, "section3_02v", activeLanguage)%>"); //Please enter an age between 10 and 99.

			form.age.select();
			$("#age").addClass("borderAlert");

//			$('#myModal').on('hidden.bs.modal', function (e) {
//				form.age.select();
//			})	  					

			return (false);
			} else {
	  			$(".q2_alert").removeClass("in");
				$("#age").removeClass("borderAlert");
			}
	  
	// citizenship - 1/14/01 Changed to a drop down menu	3
		if (activeLanguage == "lang_usa") {
			if ( form.citizenship.options[form.citizenship.selectedIndex].value == 0 ) {
				scrollToQuestion("q3_alert","<%=languageGetText(18, "section3_03v1", activeLanguage)%>"); //Please select the country you are a citizen of.
				$("#citizenship").addClass("borderAlert");
				return (false);
				} else {
					$(".q3_alert").removeClass("in");
					$("#citizenship").removeClass("borderAlert");
				}
			}

		if (activeLanguage != "lang_usa") {
				if ( form.currentCitizen[0].checked || form.currentCitizen[1].checked ) {
					$(".q3_alert").removeClass("in");
				} else {
					scrollToQuestion("q3_alert","<%=languageGetText(18, "section3_03v2", activeLanguage)%><%response.write(" ")%><%=activeCountry%>."); //Please tell us if you are a current citizen of
					return (false);
				}
				
				//shortest country name is 4 chars
			  	if ( form.currentCitizen[1].checked && form.citizenship_text.value.length <= 3 ) {
					scrollToQuestion("q3_alert","<%=languageGetText(18, "section3_03v3", activeLanguage)%>"); //Please enter the country you are a citizen of.
					form.citizenship_text.select();
					$("#citizenship_text").addClass("borderAlert");		  		
					return (false);			  		
			  	} else {
					$(".q3_alert").removeClass("in");
					$("#citizenship_text").removeClass("borderAlert");			  		
			  	}
			}

		// race	4
			if (form.newrace1.checked || form.newrace2.checked || form.newrace3.checked || form.newrace4.checked || form.newrace5.checked || form.newrace6.checked
				|| form.newrace7.checked || form.newrace8.checked || form.newrace9.checked || form.newrace10.checked || form.newrace11.checked || form.newrace12.checked
				|| form.newrace13.checked || form.newrace14.checked || form.newrace15.checked || form.newrace16.checked || form.newrace17.checked || form.newrace18.checked
				|| form.newrace19.checked || form.newrace20.checked)  {
				// ok
				$(".q4_alert").removeClass("in");

			} else {			
				scrollToQuestion("q4_alert","<%=languageGetText(18, "section3_04v", activeLanguage)%>"); //Please select your race. Check all that apply.

				return (false);
			}
	//check if declining to select a race but also select a race
		var mraceChoices=0;
		var mi;
		//get choices
		for (mi=1;mi<20;mi++) {
			eval('if (form.newrace'+mi+'.checked==true) { mraceChoices++; }');
		}
		//check new race selections
		if (form.newrace20 && mraceChoices>0 && form.newrace20.checked==true) {
			scrollToQuestion("q4_alert","<%=languageGetText(18, "section3_04v2", activeLanguage)%>"); // You cannot decline to provide race/ethnicity information and also choose a race/ethnicity.
			return (false);
		} else {
			$(".q4_alert").removeClass("in");
		}

//	if (lblVersion == "13R") {// ASI only field
		// marital_status	5
			if (form.marital_status[0].checked || form.marital_status[1].checked || form.marital_status[2].checked || form.marital_status[3].checked || form.marital_status[4].checked || form.marital_status[5].checked )
			{	
				$(".q5_alert").removeClass("in");
			} else 
			{
				scrollToQuestion("q5_alert","<%=languageGetText(18, "section3_05v", activeLanguage)%>"); //Please choose your marital status.
				return (false);
			}
		// children	6
			if (form.children[0].checked || form.children[1].checked || form.children[2].checked || form.children[3].checked || form.children[4].checked || form.children[5].checked) {
				$(".q6_alert").removeClass("in");
				} else {
					scrollToQuestion("q6_alert","<%=languageGetText(18, "section3_06v", activeLanguage)%>"); //Please choose how many children you have.
					return (false);
				}

//		}//end ASI only fields
	<%end if%>
	// completed_education
		if (form.completed_education.selectedIndex == 0 ) {
			scrollToQuestion("q7_alert","<%=languageGetText(18, "section3_07v", activeLanguage)%>");
			form.completed_education.focus();
			$("#completed_education").addClass("borderAlert");
			return (false);
			} else {
				$(".q7_alert").removeClass("in");				
				$("#completed_education").removeClass("borderAlert");
			}

	// highest_degree
		ok = 0	
		for ( c = 0 ; c < 7 ; c++ ) {
			if ( form.highest_degree[c].checked ) {
				ok = 1
				$(".q8_alert").removeClass("in");				
				break;
				}
			}
			if ( ok == 0 ) {
				scrollToQuestion("q8_alert","<%=languageGetText(18, "section3_08v1", activeLanguage)%>"); //Please tell us the highest degree you hold.
				return (false);
				}

			if ( c == 6 ) {
				if (form.other_degree.value.length < 3 ) {
					scrollToQuestion("q8_alert","<%=languageGetText(18, "section3_08v2", activeLanguage)%>"); //Please tell us the type of degree you hold.
//					$('#myModal').on('hidden.bs.modal', function (e) {
						form.other_degree.focus();
						$("#other_degree").addClass("borderAlert");
//						})
					return (false);
					} else {
						$(".q8_alert").removeClass("in");
						$("#other_degree").removeClass("borderAlert");
					}
				}

	// ASI only fields
//		if (lblVersion == "13R") {// ASI only field
		// degree_field - 1/14/01 Changed to a drop down menu
		if (activeLanguage == "lang_usa") {		
			if ( form.degree_field.options[form.degree_field.selectedIndex].value == 0 ) {
				scrollToQuestion("q9_alert","<%=languageGetText(18, "section3_09v1", activeLanguage)%>"); // Please tell us the field in which your highest degree was earned.
				form.degree_field.focus();
				$("#degree_field").addClass("borderAlert");
				return (false);
				} else {
					$(".q9_alert").removeClass("in");
					$("#degree_field").removeClass("borderAlert");
				}
			}

			else 
			{
				if ( $('input[name=highest_degree]:checked').val() > 1 && form.degree_field_text.value.length < 3 ) {
					scrollToQuestion("q9_alert","<%=languageGetText(18, "section3_09v1", activeLanguage)%>"); //Please tell us the field in which your highest degree was earned.
					form.degree_field_text.focus();
					$("#degree_field_text").addClass("borderAlert");
					return (false);
					} else {
						$(".q9_alert").removeClass("in");
						$("#degree_field_text").removeClass("borderAlert");
					}
				}


		// MAJOR2 - 8/13/01 
		if (activeLanguage == "lang_usa") {		
			if ( form.MAJOR2.options[form.MAJOR2.selectedIndex].value == 0 ) {
				scrollToQuestion("q9_alert","<%=languageGetText(18, "section3_09v2", activeLanguage)%>"); // Please tell us the field in which your minor or second degree was earned.
				form.MAJOR2.focus();
				$("#MAJOR2").addClass("borderAlert");
				return (false);
				} else {
					$(".q9_alert").removeClass("in");
					$("#MAJOR2").removeClass("borderAlert");					
				}
			}

				
		// student_status
			if (form.student_status.selectedIndex == 0 ) {
				scrollToQuestion("q10_alert","<%=languageGetText(18, "section3_10v", activeLanguage)%>"); // Please select your student status.
				form.student_status.focus();
				$("#student_status").addClass("borderAlert");
				return (false);
				} else {
					$(".q10_alert").removeClass("in");
					$("#student_status").removeClass("borderAlert");										
				}

		// work_history
			if ( form.work_history[0].checked || form.work_history[1].checked ) {
					$(".q11_alert").removeClass("in");
				} else {
				scrollToQuestion("q11_alert","<%=languageGetText(18, "section3_11v1", activeLanguage)%>"); //Please tell us about your work history.
				return (false);
			}

		// part_time - years
			if (form.part_time.value < 0 || form.part_time.value > 100 || !isPosInteger(form.part_time.value) ) {
				scrollToQuestion("q11_alert","<%=languageGetText(18, "section3_11v2", activeLanguage)%>"); //Please tell us how many years you have worked part-time.
				form.part_time.select();
				$("#part_time").addClass("borderAlert");
				return (false);
				} else {
					$(".q11_alert").removeClass("in");
					$("#part_time").removeClass("borderAlert");										
				}
	  
		// full_time - years
			if (form.full_time.value < 0 || form.full_time.value > 100 || !isPosInteger(form.full_time.value) ) {
				scrollToQuestion("q11_alert","<%=languageGetText(18, "section3_11v3", activeLanguage)%>"); //Please tell us how many years you have worked full-time.
				form.full_time.select();
				$("#full_time").addClass("borderAlert");
				return (false);
				} else {
					$(".q11_alert").removeClass("in");
					$("#full_time").removeClass("borderAlert");										
				}

		// current occupational status
		// employed_full_time
			if ( form.employed_full_time[0].checked || form.employed_full_time[1].checked ) {
				$(".q12_alert").removeClass("in");
				$(".q12-1_alert").removeClass("in");
				} else {
				scrollToQuestion("q12_alert","<%=languageGetText(18, "section3_12v1", activeLanguage)%>"); //Please tell us if you are employed full-time.
				$(".q12-1_alert").addClass("in");
				return (false);
				}
				
		// employed_part_time
			if ( form.employed_part_time[0].checked || form.employed_part_time[1].checked ) {
				$(".q12_alert").removeClass("in");
				$(".q12-2_alert").removeClass("in");
				} else {
				scrollToQuestion("q12_alert","<%=languageGetText(18, "section3_12v2", activeLanguage)%>"); //Please tell us if you are employed part-time.
				$(".q12-2_alert").addClass("in");
				return (false);
				}

		// unemployed
			if ( form.unemployed[0].checked || form.unemployed[1].checked ) {
				$(".q12_alert").removeClass("in");
				$(".q12-3_alert").removeClass("in");
				} else {
				scrollToQuestion("q12_alert","<%=languageGetText(18, "section3_12v3", activeLanguage)%>"); //Please tell us if you are unemployed.
				$(".q12-3_alert").addClass("in");
				return (false);
				}

		// volunteer	
			if ( form.volunteer[0].checked || form.volunteer[1].checked ) {
				$(".q12_alert").removeClass("in");
				$(".q12-4_alert").removeClass("in");
				} else {
				scrollToQuestion("q12_alert","<%=languageGetText(18, "section3_12v4", activeLanguage)%>"); //Please tell us if you are a volunteer.
				$(".q12-4_alert").addClass("in");
				return (false);
				}

		// retired
			if ( form.retired[0].checked || form.retired[1].checked ) {
				$(".q12_alert").removeClass("in");
				$(".q12-5_alert").removeClass("in");
				} else {
				scrollToQuestion("q12_alert","<%=languageGetText(18, "section3_12v5", activeLanguage)%>"); //Please tell us if you are retired.
				$(".q12-5_alert").addClass("in");
				return (false);
				}

		// homemaker_part_time
			if ( form.homemaker_part_time[0].checked || form.homemaker_part_time[1].checked ) {
				$(".q12_alert").removeClass("in");
				$(".q12-6_alert").removeClass("in");
				} else {
				scrollToQuestion("q12_alert","<%=languageGetText(18, "section3_12v6", activeLanguage)%>"); //Please tell us if you are a homemaker part-time.
				$(".q12-6_alert").addClass("in");
				return (false);
				}
				
		// homemaker_full_time	
			if ( form.homemaker_full_time[0].checked || form.homemaker_full_time[1].checked ) {
				$(".q12_alert").removeClass("in");
				$(".q12-7_alert").removeClass("in");
				} else {
				scrollToQuestion("q12_alert","<%=languageGetText(18, "section3_12v7", activeLanguage)%>"); //Please tell us if you are a homemaker full-time.
				$(".q12-7_alert").addClass("in");
				return (false);
				}


//		}//end ASI only field

	// level_within_work
		ok = 0	
		for ( c = 0 ; c < 7 ; c++ ) {
			if ( form.level_within_work[c].checked ) {
				ok = 1
				break;
				}
			}
		if ( ok == 0 ) {
			scrollToQuestion("q13_alert","<%=languageGetText(18, "section3_13v1", activeLanguage)%>"); //Please select a level within your work organization.
			return (false);
			} else {
				$(".q13_alert").removeClass("in");
				$("#other_level").removeClass("borderAlert");										
			}
				
		if ( c == 6 ) {
			if (form.other_level.value.length < 3 ) {
				scrollToQuestion("q13_alert","<%=languageGetText(18, "section3_13v2", activeLanguage)%>");//Please describe the level within your work organization in more detail.
				form.other_level.select();
				$("#other_level").addClass("borderAlert");										
				return (false);
				} else {
					$(".q13_alert").removeClass("in");
					$("#other_level").removeClass("borderAlert");										
				}
			}

	// years_at_present
		if (form.years_at_present.value < 0 || form.years_at_present.value > 100 || !isPosInteger(form.years_at_present.value) ) {
			scrollToQuestion("q14_alert","<%=languageGetText(18, "section3_14v", activeLanguage)%>");//Please enter the number of years at your present organizational level.
			form.years_at_present.select();
			$("#years_at_present").addClass("borderAlert");										
			return (false);
			} else {
				$(".q14_alert").removeClass("in");
				$("#years_at_present").removeClass("borderAlert");										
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
			scrollToQuestion("q15_alert","<%=languageGetText(18, "section3_15v1", activeLanguage)%>");//Please select the type of your employer.
			return (false);
			}
				
		if ( c == 6 ) {
			if (form.other_employer.value.length < 3 ) {
				scrollToQuestion("q15_alert","<%=languageGetText(18, "section3_15v2", activeLanguage)%>");//Please describe the type of your employer in more detail.
				$("#radio_other_employer_type").addClass("borderAlert");										
				return (false);
				} else {
					$("#radio_other_employer_type").removeClass("borderAlert");										
					$(".q15_alert").removeClass("in");
				}
			}

	// current_occupation - SOC COde
		if ( lblVersion == "13R" || lblVersion == "13AR" ) {
			if (form.work_history[1].checked) {// check if work_history[1] = yes 
				if ( !checkSOC() ) { return (false) }
				}
			} else {// oasi - check code always
				if ( !checkSOC() ) { return (false) }
				}


	// current_job_title
	  	if ( form.current_job_title.value.length < 3 ) {
			scrollToQuestion("q17_alert","<%=languageGetText(18, "section3_17v", activeLanguage)%>");//Please enter your current job title.
			form.current_job_title.select();
			$("#current_job_title").addClass("borderAlert");										
			return (false);
			} else {
				$("#current_job_title").removeClass("borderAlert");										
				$(".q17_alert").removeClass("in");
			}

			
	// naicsCode
		if ( lblVersion == "13R" || lblVersion == "13AR" ) {
			if (form.work_history[1].checked ) {// check if work_history[1] = yes 
				if ( !checkNAICS() ) { return (false) }
				}
			} else {// oasi - check code always
				if ( !checkNAICS() ) { return (false) }
				}
			
	  return (true);		
	}// end validate
			
	function checkSOC () {
		if (form.unemployed[0].checked && form.work_history[0].checked) {//unemployed and never employmed outside home
			return (true);
		}

		if (activeLanguage == "lang_usa") {
			if (form.current_occupation.value < 0 || form.current_occupation.value > 9999 || !isPosInteger(form.current_occupation.value) ) {
				scrollToQuestion("q16_alert","<%=languageGetText(18, "section3_16v2", activeLanguage)%>");//Please use the SOC lookup utility to find the correct four digit code.
				form.current_occupation.select();
				$("#current_occupation").addClass("borderAlert");										
				return (false);
				} else {
					$(".q16_alert").removeClass("in");
					$("#current_occupation").removeClass("borderAlert");										
				}
			} else {}

		if (activeLanguage == "lang_usa") {
			if ( form.current_occupation.value.length < 4 ) {
				scrollToQuestion("q16_alert","<%=languageGetText(18, "section3_16v2", activeLanguage)%>");//Please use the SOC lookup utility to find the correct four digit code.
				form.current_occupation.select();
				$("#current_occupation").addClass("borderAlert");										
				return (false);
				} else {
					$(".q16_alert").removeClass("in");
					$("#current_occupation").removeClass("borderAlert");										
				}
			}

		if ( form.current_occupation_text.value == '' ) {
			scrollToQuestion("q16_alert","<%=languageGetText(18, "section3_16v1", activeLanguage)%>");//Please enter a text description for your current occupation.
			form.current_occupation_text.select();
			$("#current_occupation_text").addClass("borderAlert");										
			return (false);
			} else {
				$(".q16_alert").removeClass("in");
				$("#current_occupation_text").removeClass("borderAlert");										
			}
			
		if ( isPosInteger(form.current_occupation_text.value)) {
			scrollToQuestion("q16_alert","<%=languageGetText(18, "section3_16v3", activeLanguage)%>");//Please enter the SOC code in the field below and a text description for your current occupation.
			form.current_occupation_text.select();
			$("#current_occupation_text").addClass("borderAlert");										
			return (false);
			} else {
				$(".q16_alert").removeClass("in");
				$("#current_occupation_text").removeClass("borderAlert");										
			}


		return (true);
		}
			
	function checkNAICS() {
		if (form.unemployed[0].checked && form.work_history[0].checked) {//unemployed and never employmed outside home
			return (true);
		}

		if (activeLanguage == "lang_usa") {
			if ( !isPosInteger(form.naicsCode.value) || form.naicsCode.value.length != 6) {
				scrollToQuestion("q18_alert","<%=languageGetText(18, "section3_18v2", activeLanguage)%>");//Please use the NAICS lookup utility to find the correct six digit code.
				$("#naicsCode").addClass("borderAlert");										
				return (false);
				} else {
					$(".q18_alert").removeClass("in");
					$("#naicsCode").removeClass("borderAlert");														
				}
			}
			
		if (activeLanguage == "lang_usa") {
			if ( form.naicsCode.value.length < 6 ) {
				scrollToQuestion("q18_alert","<%=languageGetText(18, "section3_18v2", activeLanguage)%>");//Please use the NAICS lookup utility to find the correct six digit code.
				$("#naicsCode").addClass("borderAlert");										
				return (false);
				} else {
					$(".q18_alert").removeClass("in");
					$("#naicsCode").removeClass("borderAlert");														
				}
			}
			
		if ( form.employers_field_text.value == '' ) {
			scrollToQuestion("q18_alert","<%=languageGetText(18, "section3_18v1", activeLanguage)%>");//Please enter a text description for your employers field or business.
			$("#employers_field_text").addClass("borderAlert");										
			return (false);
			} else {
				$(".q18_alert").removeClass("in");
				$("#employers_field_text").removeClass("borderAlert");														
			}
			
		if ( isPosInteger(form.employers_field_text.value)) {
			scrollToQuestion("q18_alert","<%=languageGetText(18, "section3_18v3", activeLanguage)%>");//Please enter the NAICS code in the field below and a text description for your employers field or business.
			$("#employers_field_text").addClass("borderAlert");										
			return (false);
			} else {
				$(".q18_alert").removeClass("in");
				$("#employers_field_text").removeClass("borderAlert");														
			}
			
		return (true);
		}

//-->
</script>

`<!-- Modal -->
<div class="modal fade" id="myModal" tabindex="-1" role="dialog" aria-labelledby="myModalLabel" aria-hidden="true">
  <div class="modal-dialog" role="document">
    <div class="modal-content">
      <div class="modal-header">
        <button type="button" class="close" data-dismiss="modal" aria-label="Close">
          <span aria-hidden="true">&times;</span>
        </button>
        <h4 class="modal-title" id="myModalLabel"><%=section2_4%></h4>
      </div>
<!--      <div class="modal-body">
        
      </div>-->
      <div class="modal-footer">
        <button type="button" class="btn btn-secondary" data-dismiss="modal">Close</button>
      </div>
    </div>
  </div>
</div>

<!-- End validate -->