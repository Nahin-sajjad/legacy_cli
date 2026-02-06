<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->
<!--#include virtual='/ssi/language.asp'-->

<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 8/1/2003 - Version 8.0 - foreign language coding added

	Response.Buffer = true
'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"

	Dim lnkdinStartingURL, lnkdinLogoutURL
	lnkdinStartingURL = "/instruments/job_seeker_offer.asp"
	lnkdinLogoutURL = "/instruments/login_inventory_linkedin.asp?task=logout&emsg="

	dim p_uid, sql, rsDBL
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			Response.Redirect(lnkdinLogoutURL & "Section2: Invalid credentials") 'error return for LinkedIn
		else
			Response.Redirect("inventory_iderr.asp")
		end if
	end if
	
	'preserve section1OK and section2OK
	sql = "select section1OK, section2OK from instruments.userinvtmp where p_id='" & p_uid & "'"
	set rsDBL = Server.CreateObject("ADODB.Recordset")
	rsDBL.Open sql,instConn,1,3
	if not rsDBL.BOF and not rsDBL.EOF then
		session("section1OK") = CBool(rsDBL("section1OK"))
		session("section2OK") = CBool(rsDBL("section2OK"))
		rsDBL.close
	end if
	set rsDBL = nothing
	
	if not session("asiAllowed") and not session("oasiAllowed") and not session("aspAsiAllowed") and not session("aspOasiAllowed") and not session("asi360Allowed") and not session("aspAsi360Allowed") then 
			'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			Response.Redirect(lnkdinLogoutURL & "Section2: Invalid inventory credentials") 'error return for LinkedIn
		else
			Response.Redirect("login_inventory.asp?task=logout")
		end if
	end if
	if not session("section1OK") then
		'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			Response.Redirect(lnkdinLogoutURL & "Section2: Section 1 not completed") 'error return for LinkedIn
		else
			Response.Redirect("info.asp?task=error")
		end if
	end if
	if session("instLinkedinEmail")="" and session("instLinkedinLName")="" and session("section2index") < 1 then session("section2index")=1
	'response.write "<br><font color='orange'>section2index=" & session("section2index") & "</font>":response.end 'jwdel

	if session("section2index") < 1 then
		'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			Response.Redirect(lnkdinLogoutURL & "Section 2: Index error") 'error return for LinkedIn
		else
			Response.Redirect("info.asp?task=error")
		end if
	end if
	
	if session("groupCode") = "9001" then
		call saveTmpInstrumentsData() 'save the session variables
		'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			Response.Redirect(lnkdinLogoutURL & "Section2: Invalid group") 'error return for LinkedIn
		else
			Response.Redirect("section2_factor.asp")' factor analysis project 12/12/01
		end if
	end if
	
	userSex = Request.QueryString("userSex")' Megan Beyer ASI male/female project 2/18/04
	if session("groupCode") = "9750" or session("groupCode") = "9751" then
		call saveTmpInstrumentsData() 'save the session variables
		'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			Response.Redirect(lnkdinLogoutURL & "Section2: Invalid meg group") 'error return for LinkedIn
		else
			Response.Redirect("section2_megan.asp?userSex=" & userSex)' Megan Beyer ASI male/female project 2/18/04
		end if
	end if
	
	'response.write "<br><font color='orange'>invTmpInstrumentsTaken=?" & "</font>":response.end 'jwdel
	'response.write "<br><font color='orange'>invTmpInstrumentsTaken=" & invTmpInstrumentsTaken() & ", invTmpIinstrumentsSect2Taken=" & invTmpIinstrumentsSect2Taken() & "</font>":response.end 'jwdel
	
	'check if no section 3
	dim skipSect3: skipSect3="n"
	if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
		skipSect3="y"
	else
		if not isNull(session("groupCode")) and isNumeric(session("groupCode")) then
			set rsDBns = Server.CreateObject("ADODB.Recordset")
			SQL = "SELECT infoInfo.skipSect3 FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE info.groupCode=" & session("groupCode")
			rsDBns.Open SQL, logConn,0,1
			if not rsDBns.BOF and not rsDBns.EOF then 'record found
				skipSect3=rsDBns("skipSect3") & ""
				rsDBns.Close
				set rsDBns = Nothing
			end if
		end if
	end if
'response.write "<br>skipsect3=" & skipSect3
	if skipSect3="y" then skipSect3=true else skipSect3=false
	
	'check if already processed section 2 and 3
	if invTmpInstrumentsTaken() then
'response.write "<br>s2":response.end 'jwdelrespend
		'already processed sections 2 and 3
		call saveTmpInstrumentsData() 'save the session variables
'response.write ("in sec 2"):response.end 'jwdel
		'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
			'response.write "<br>section2 - inventory completed":response.end
'			Response.Redirect(lnkdinLogoutURL & "&qmsg=** Inventory completed **") 'LinkedIn completion
			response.redirect("process.asp") 'inventory complete, wrapup updates
		else
			Response.Redirect("confirm.asp")
		end if
	end if

'response.write "<br>s2" 'jwdelrespend
	if invTmpIinstrumentsSect2Taken() then
'response.write "<br>s22":response.end 'jwdelrespend
		'already processed section 2
		call saveTmpInstrumentsData() 'save the session variables
		'*** LinkedIn Update *** 
		if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
'response.write "<br>section 2 completed":response.end
			if skipSect3 then Response.Redirect("process.asp")
'			Response.Redirect(lnkdinLogoutURL & "&qmsg=Inventory completed") 'error return for LinkedIn
			Response.Redirect("section3.asp")
		else
			if skipSect3 then Response.Redirect("process.asp")
			Response.Redirect("section3.asp")
		end if
	end if
'	response.write "<br>here in sect2-2":response.end
'response.write "<br>s23":response.end 'jwdelrespend

	Response.ExpiresAbsolute = Now() - 1
	Response.Expires = 0
	Response.CacheControl = "no-cache"

	function formatNumb(sectionNumb)
		if Len(sectionNumb) = 1 Then
			sectionNumbFormat = "0" & sectionNumb
		else
			sectionNumbFormat = sectionNumb
		end if
	end function

	' this function checks if the last letter of a string is the letter 's' or not
	' and returns the correct possessive form with an apostrophe
	function formatPossessive(yourString)
		Dim strLast: strLast = Right(yourString, 1)
		if strLast = "s" then
			formatPossessive = "'"
		else
		formatPossessive = "'s"
		end if
	end function

	showLanguages = true ' for ssi/banner.asp

'	if session("groupTypeID") = 2 then session("language") = "usa" ' 360 feedback group in English only
	call saveTmpInstrumentsData() 'save the session variables				
	
	activeLanguage = "lang_" & session("language")
	
	section2_4 = languageGetText(10, "section2_04", activeLanguage)
	
	formSubmit = "images/button_next_five.gif"
	formSubmitHover = "images/button_next_five_hover.gif"
	formSubmitSection2 = "images/button_section2.gif"
	formSubmitHoverSection2 = "images/button_section2_hover.gif"
	 
	dim inventory(45)' array for qNums on this version - ASI, OASI, A-ASI, A-OASI, 360EF, 360EM	
	textCount = 28
	dim section2()
	redim section2(textCount)
	
	For i = 0 to 28
	formatNumb(i)
			response.Write(sectionNumb)
	section2(i) = languageGetText(10, "section2_" & sectionNumbFormat, activeLanguage)
	Next

		
		
		select case session("lblVersion")
			case "13EM" ' Eval Male 360 ASI inventory questions
				qNumHeader = "<b>" & section2(9) & " <span style='color:red;'>" & session("focalPersonName") & "</span>:</b>" ' text on top of block of qNums

				For i = 0 to 45
				formatNumb(i)
						response.Write(sectionNumb)
				inventory(i) = languageGetText(14, "section2_em_" & sectionNumbFormat, activeLanguage)
				Next
				
			case "13EF" ' Eval Female 360 ASI inventory questions
				qNumHeader = "<b>The person I am describing, <span style='color:red;'>" & session("focalPersonName") & "</span>:</b>" ' text on top of block of qNums

				For i = 0 to 45
				formatNumb(i)
						response.Write(sectionNumb)
				inventory(i) = languageGetText(13, "section2_ef_" & sectionNumbFormat, activeLanguage)
				Next
								
			case "13R" ' ASI inventory questions
				qNumHeader = "" ' text on top of block of qNums

				
				For i = 0 to 45
				formatNumb(i)
						response.Write(sectionNumb)
				inventory(i) = languageGetText(11, "section2_asi_" & sectionNumbFormat, activeLanguage)
				Next

			case "13O" ' OASI inventory questions
				qNumHeader = "<b>" & section2(1) & "</b>"' This organization rewards people:

				For i = 0 to 45
				formatNumb(i)
						response.Write(sectionNumb)
				inventory(i) = languageGetText(12, "section2_oasi_" & sectionNumbFormat, activeLanguage)
				Next

			case "13AEM" ' Eval Male 360 Aspirational ASI inventory questions
				'qNumHeader = "The person I am describing, " & session("focalPersonName") & ":" ' text on top of block of qNums
'				qNumHeader = section2(7)& "<br><b>"&section2(10)&" " & session("focalPersonName") & "'s "& section2(11) &"</b>"
				qNumHeader = section2(7) & "<br><b>" & section2(23) & " <span style='color:red;'>" & section2(24) & "</span> " & section2(25) & " " & session("focalPersonName") & " " & section2(16) & "<span style='color:red;'> " & section2(17) & "</span></b>"

				For i = 0 to 45
				formatNumb(i)
						response.Write(sectionNumb)
				inventory(i) = languageGetText(14, "section2_aem_" & sectionNumbFormat, activeLanguage)
				Next

			case "13AEF" ' Eval Female 360 Aspirational ASI inventory questions
				'qNumHeader = "The person I am describing, " & session("focalPersonName") & ":" ' text on top of block of qNums
'				qNumHeader = section2(7)& "<br><b>"&section2(10)&" " & session("focalPersonName") & "'s "& section2(11) &"</b>"
				qNumHeader = section2(7) & "<br><b>" & section2(23) & " <span style='color:red;'>" & section2(24) & "</span> " & section2(25) & " " & session("focalPersonName") & " " & section2(16) & " <span style='color:red;'>" & section2(17) & "</span></b>"

				For i = 0 to 45
				formatNumb(i)
						response.Write(sectionNumb)
				inventory(i) = languageGetText(13, "section2_aef_" & sectionNumbFormat, activeLanguage)
				Next
								
			case "13AR" ' Aspirational ASI inventory questions
				'qNumHeader = "" ' text on top of block of qNums
				qNumHeader = section2(7)&"<br><br><b>"&section2(13)&" <span style='color:red;'>"&section2(14)&"</span> "&section2(15)&" <span style='color:red;'>"&section2(16)&"</span> "&section2(17)&":</b>"
				
				For i = 0 to 45
				formatNumb(i)
						response.Write(sectionNumb)
				inventory(i) = languageGetText(11, "section2_asi_" & sectionNumbFormat, activeLanguage)
				Next

			case "13AO" ' Aspirational OASI inventory questions
				'qNumHeader = section2(1)' This organization rewards people:
				qNumHeader = section2(7)&"<br><br><b>"&section2(18)&" <span style='color:red'>"&section2(19)&"</span>"&section2(20)&" <span style='color:red'>"&section2(21)&"</span> "&section2(22)&"</b>"
				
				For i = 0 to 45
				formatNumb(i)
						response.Write(sectionNumb)
				inventory(i) = languageGetText(12, "section2_oasi_" & sectionNumbFormat, activeLanguage)
				Next

	
			case else' error
				'*** LinkedIn Update *** 
				if session("instLinkedinEmail") <> "" and session("instLinkedinLName") <> "" then
					Response.Redirect(lnkdinLogoutURL & "Section2: Invalid label") 'error return for LinkedIn
				else
					Response.Redirect("info.asp?task=error")
				end if
		end select
		

'	validation
	dim qError(7)
	if Request.QueryString("qNumMissing") <> "" then
		eText = "&nbsp;<br>" & section2(4) & "&nbsp;" & Request.QueryString("qNumMissing")
		formData = Request.QueryString("formData")	
	end if

	passLevel = "inventory" 'used to display which items in navigation banner
%>

<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<!DOCTYPE html>
<html lang="en">
<head>
<!--#include virtual='/ssi/responsive/head.asp'-->
<script language="JavaScript">
<!--
   function preventBack(){window.history.forward();}
    setTimeout("preventBack()", 0);
    window.onunload=function(){null};

	var button_next_five = new Image(); button_next_five.src = "<%=formSubmit%>";
	var button_next_five_hover = new Image(); button_next_five_hover.src = "<%=formSubmitHover%>";
	var button_section2 = new Image(); button_section2.src = "<%=formSubmitSection2%>";
	var button_section2_hover = new Image(); button_section2_hover.src = "<%=formSubmitHoverSection2%>";

	var submitted = false
	function submitCheck(){
	  if (submitted) {
	    alert("You have already submitted this batch of questions. Please wait....");
	    return false;
		}
		else {
		 submitted = true;
			return true;
			}
		}
	
	function send() {
//		if (submitCheck()) {
			document.lblForm.submit();
			}
//		}
		
	function submitBatch(batchNum) {
//		if (submitCheck()) {
			if (validate(batchNum)) {
				document.lblForm.submit();
				} //else {
				//	submitted = false
				//	}
//			}
	        return;
		}

	function validate(bNum) {
		var ele=document.getElementById('trSubBtn');
		ele.setAttribute("disabled","disabled");
//		document.body.style.cursor = 'wait';
		var form = document.lblForm;
		var index = 0;
		var pass = 0;
		var startQ = ((bNum-1) * 5) + 1;// start checking at this qNum#
		var endQ = startQ + 5;

//		alert('startq=' + startQ + ' endQ='+endQ )
	
		for ( var qNum = startQ ; qNum < endQ; qNum++ ) { // loop thru qNum #'s
			pass = 0;
			for ( var radio = 0 ; radio < 7 ; radio ++ ) {// loop thru radio array for a qNum
				if ( form.elements[index].checked ) {
					pass = 1
					}
				index = index + 1;
			} // next radio

				if ( pass == 0) {
					ele.removeAttribute("disabled");
					$(".modal-title").text("<%=section2_4%> " + qNum);
					$('#myModal').modal('show')
//					alert("<%=section2_4%>" + qNum);
					return (false);
				}
				pass = 0;
			} // next qNum
			$(".se-pre-con").fadeIn("fast");

			return (true);


		}
		
	function setRandom(bNum) {
		var randomChoice = 0;
		var startQ = ((bNum-1) * 5) + 1;// start checking at this qNum#
		var endQ = startQ + 5;
		for ( var qNum = startQ ; qNum < endQ; qNum++ ) { // loop thru qNum #'s
			randomChoice = Math.round(Math.random() * 6 );
			eval("document.lblForm.q" + qNum + "[" + randomChoice + "]").checked = true; // netscape and msie
//			document.lblForm.tempVar[randomChoice].checked = true; // works in netscape only
			} // next qNum
		}// setRandom
	
	function skipSection(bNum) {
		setRandom(bNum);
		location.href = 'section2_skip.asp';
		}//skipSection
		
-->
</script>

<title>The L-BL Achieving Styles Individual Inventory (ASI) Assessment - Section 2, batch 8</title>

<link rel="stylesheet" href="../styles.css" type="text/css">
<link rel="stylesheet" href="../instrument_styles.css" type="text/css">
<style>
.radio-cli{
	width:44px;
	height:44px;
	background-color: #ddd;
	transition: background-color 0.2s linear;
	 -webkit-transition: background-color 0.2s linear;
	 display:inline-block;
	 border-radius: 1px;
	 border:1px solid  #ddd;
	 cursor:pointer;
}
.radio-selected, .radio-cli:hover{
	background-color: rgba(14,91,237,0.6);
	transition: background-color 0.2s linear;
	-webkit-transition: background-color 0.2s linear;
	border-color: rgba(14,91,237,0.6);
	background-image: url(../images/icons/check-2x.png);
	background-repeat: no-repeat;
	background-position: 50% 50%;
}

@media screen and (max-width: 374px) {
	.radio-cli{
		width:30px;
		height:30px;
	}

}

.inputRadioCLI{
	visibility:hidden;
	}
</style>



</head>

<body>
<% showBsBanner = "1" %>
<!--#include virtual='/ssi/responsive/banner.asp'-->
<div class="container">
<!--#include virtual='/ssi/responsive/banner-image.asp'-->
<% if eText <> "" then %>
	<div class="row">
    	<div class="col-md-12">
			<p class="alert alert-danger"><%=eText%></p>
        </div>
	</div>
<% end if %>
<form method="post" action="section2_process.asp" onSubmit='return submitCheck();' id="lblForm" name="lblForm">
<%
	if not isNull(session("redirectedInventory")) and session("redirectedInventory") = "1" then %>
        <div class="row">
            <div class="col-md-12">
	            <p class="alert alert-info">
					<%=section2(28)%>
                    <%session("redirectedInventory") = 0%></p>
            </div>
        </div>
<%	end if

	if session("section2index") = 9 then
		buttonVar = section2(6)
	else
		buttonVar = section2(5)
	end if

	submitButton = "<div><p align='right'><input type='button' value='" & buttonVar & "' onClick=""javascript:submitBatch('" & session("section2index") & "')""  id='trSubBtn' class='btn btn-primary' ></p></div>"
	
	
	startQnum = ((session("section2index")-1)*5)+1
	%>
	<div class="row">
    	<div class="col-sm-12">
	<%
	Response.Write(qNumHeader)
	%>
    	</div>
    </div>

	<div class="row" style="border-top:1px solid #ddd; padding-top:20px;">
	</div>
    
    <%
	qCounter = 0
	rowNum = 1
	for qNum = startQnum to startQnum + 4' qNums
		if eText <> "" then ' mark form radio fields if checked
			qCounter = qCounter + 1
			for c = 1 to 7
				qError(c) = ""
			next
			if mid(formData,qCounter,1) <> "0" then
				qError(cInt(mid(formData,qCounter,1))) = " checked"
			end if
		end if
		%>
	<div class="row" style="border-bottom:1px solid #ddd; margin-bottom:15px;padding-bottom:8px;">
    	<div class="col-sm-6" style="">
        
		<div style="float:left; color:#999;"><%=qNum%></div>
        <div style="float:left; clear:left;">
			<%
            Response.Write("<p color='#000099' class='assessmentQuestion'>" & inventory(qNum) & "</p>")
            %>
        </div>
        </div>
    	<div class="col-sm-6 text-center" style="padding-top:20px;">
              <div style="display:block; clear:both;">
              <div class="radio-cli" id="radio-cli-1-<%=qNum%>" qNum="<%=qNum%>" rowNum="<%=rowNum%>"><input type="radio" name="q<%=qNum%>" id="q<%=qNum%>-1" value="1" class="inputRadioCLI"></div>
              <div class="radio-cli" id="radio-cli-2-<%=qNum%>" qNum="<%=qNum%>" rowNum="<%=rowNum%>"><input type="radio" name="q<%=qNum%>" id="q<%=qNum%>-2" value="2"  class="inputRadioCLI"></div>
              <div class="radio-cli" id="radio-cli-3-<%=qNum%>" qNum="<%=qNum%>" rowNum="<%=rowNum%>"><input type="radio" name="q<%=qNum%>" id="q<%=qNum%>-3" value="3"  class="inputRadioCLI"></div>
              <div class="radio-cli" id="radio-cli-4-<%=qNum%>" qNum="<%=qNum%>" rowNum="<%=rowNum%>"><input type="radio" name="q<%=qNum%>" id="q<%=qNum%>-4" value="4"  class="inputRadioCLI"></div>
              <div class="radio-cli" id="radio-cli-5-<%=qNum%>" qNum="<%=qNum%>" rowNum="<%=rowNum%>"><input type="radio" name="q<%=qNum%>" id="q<%=qNum%>-5" value="5"  class="inputRadioCLI"></div>
              <div class="radio-cli" id="radio-cli-6-<%=qNum%>" qNum="<%=qNum%>" rowNum="<%=rowNum%>"><input type="radio" name="q<%=qNum%>" id="q<%=qNum%>-6" value="6"  class="inputRadioCLI"></div>
              <div class="radio-cli" id="radio-cli-7-<%=qNum%>" qNum="<%=qNum%>" rowNum="<%=rowNum%>"><input type="radio" name="q<%=qNum%>" id="q<%=qNum%>-7" value="7"  class="inputRadioCLI"></div>
				</div>
                <div style="float:left; color:#666;"><%=section2(2)%></div>
                <div style="float:right; color:#666;"><%=section2(3)%></div>
    	</div>
    </div>
    <%
	rowNum = rowNum + 1
	next	
	
	Response.Write( submitButton )' use next 5 or submit section 3 button
	if session("adminAccess") then
		Response.Write("<tr><td colspan='2'></td><td colspan='2' align='center'><br><img src='images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""javascript:setRandom('" & session("section2index") & "');"" class='linkMed'>Set random answers</a>&nbsp;<img src='images/nav_dot.gif' width='10' height='18'>")
		Response.Write("<br><img src='images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""javascript:skipSection('" & session("section2index") & "');"" class='linkMed'>Go to section 3</a>&nbsp;<img src='images/nav_dot.gif' width='10' height='18'></td></tr>")
	end if
	
	call saveTmpInstrumentsData() 'save the session variables				
%>	

</form>
</div>
<!-- Modal -->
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

<script>
$( ".radio-cli" ).click(function(event) {
	var labelSelected = $(this).attr('id');
	var rowNum = $(this).attr('rowNum');
	var colNum = labelSelected.charAt(10);
  var qNum = $(this).attr('qNum');  
  $( "#radio-cli-1-"+qNum ).removeClass("radio-selected");
  $( "#radio-cli-2-"+qNum ).removeClass("radio-selected");
  $( "#radio-cli-3-"+qNum ).removeClass("radio-selected");
  $( "#radio-cli-4-"+qNum ).removeClass("radio-selected");
  $( "#radio-cli-5-"+qNum ).removeClass("radio-selected");
  $( "#radio-cli-6-"+qNum ).removeClass("radio-selected");
  $( "#radio-cli-7-"+qNum ).removeClass("radio-selected");
  $( "#"+labelSelected ).addClass("radio-selected");
  $( "#q"+qNum+"-"+colNum).prop("checked", true);

  });
  
  
</script>
<!--#include virtual='/ssi/responsive/footer.asp'-->
</body>
</html>
