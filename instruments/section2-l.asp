<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 8/1/2003 - Version 8.0 - foreign language coding added

	Response.Buffer = true
'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"

	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		Response.Redirect("inventory_iderr.asp")
	end if
	
	if not session("asiAllowed") and not session("oasiAllowed") and not session("aspAsiAllowed") and not session("aspOasiAllowed") and not session("asi360Allowed") and not session("aspAsi360Allowed") then Response.Redirect("login_inventory.asp?task=logout")
	if not session("section1OK") then Response.Redirect("info.asp?task=error")
	'response.write "<br><font color='orange'>section2index=" & session("section2index") & "</font>":response.end 'jwdel
	if session("section2index") < 1 then Response.Redirect("info.asp?task=error")
	
	if session("groupCode") = "9001" then
		call saveTmpInstrumentsData() 'save the session variables
		Response.Redirect("section2_factor.asp")' factor analysis project 12/12/01
	end if
	
	userSex = Request.QueryString("userSex")' Megan Beyer ASI male/female project 2/18/04
	if session("groupCode") = "9750" or session("groupCode") = "9751" then
		call saveTmpInstrumentsData() 'save the session variables
		Response.Redirect("section2_megan.asp?userSex=" & userSex)' Megan Beyer ASI male/female project 2/18/04
	end if
	
	'response.write "<br><font color='orange'>invTmpInstrumentsTaken=?" & "</font>":response.end 'jwdel
	'response.write "<br><font color='orange'>invTmpInstrumentsTaken=" & invTmpInstrumentsTaken() & ", invTmpIinstrumentsSect2Taken=" & invTmpIinstrumentsSect2Taken() & "</font>":response.end 'jwdel
	
	'check if no section 3
	dim skipSect3: skipSect3="n"
	if not isNull(session("groupCode")) and isNumeric(session("groupCode")) then
		set rsDBns = Server.CreateObject("ADODB.Recordset")
		SQL = "SELECT infoInfo.skipSect3 FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE info.groupCode=" & session("groupCode")
		rsDBns.Open SQL, logConn,0,1
		if not rsDBns.BOF and not rsDBns.EOF then 'record found
			skipSect3=rsDBns("skipSect3") & ""
			rsDBns.Close
			set rsDBns = Nothing
		end if
	end if
	if skipSect3="y" then skipSect3=true else skipSect3=false
	
	'check if already processed section 2 and 3
	if invTmpInstrumentsTaken() then
		'already processed sections 2 and 3
		call saveTmpInstrumentsData() 'save the session variables
'		response.write ("in sec 2"):response.end 'jwdel
		Response.Redirect("confirm.asp")
	end if
	if invTmpIinstrumentsSect2Taken() then
		'already processed section 2
		call saveTmpInstrumentsData() 'save the session variables
		if skipSect3 then Response.Redirect("process.asp")
		Response.Redirect("section3.asp")
	end if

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
	
	showLanguages = true ' for ssi/banner.asp

	if session("groupTypeID") = 2 then session("language") = "usa" ' 360 feedback group in English only
	call saveTmpInstrumentsData() 'save the session variables				
	
	activeLanguage = "lang_" & session("language")
	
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

'		section2(6) = "<a href=""javascript:submitBatch('" & session("section2index") & "')"" onMouseOver=""submit_section2.src=button_section2_hover.src"" onMouseOut=""submit_section2.src=button_section2.src""><img src='images/button_section2.gif' alt='Finish section 2' border='0' align='center' name='submit_section2'></a>"
'		section2(8) = "Fill in the bubble that you aspire to be the description of your future behavior:"
'		section2(10) = "Fill in the bubble that you aspire to be the description of"
'		section2(11) = "future behavior:"
'		section2(12) = "In the future, this organization should reward people:"
'		section2(13) = "Fill in the bubble that you"
'		section2(14) = "<b><font color='red'>aspire</font></b>"
'		section2(15) = "to be the description of your"
'		section2(16) = "<b><font color='red'>future</font></b>"
'		section2(17) = "behavior:"
'		section2(18) = "In the"
'		section2(26) = "<b><font color='red'>future</font></b>"
'		section2(27) = ", this organization"
'		section2(19) = "<b><font color='red'>should</font></b>"
'		section2(20) = "reward people:"
'		section2(21) = "Fill in the bubble that you"
'		section2(22) = "<b><font color='red'>aspire</font></b>"
'		section2(23) = "to be the description of"

'		section2(24) = "<b><font color='red'>future</font></b>"
'		section2(25) = "behavior:"
'		section2(28) = "<p><center><b><font color='red'>This Assessment was already started.<br>You have been directed to the page where the Assessment left off.</font></b><br>&nbsp;<br></center>"
	
		
		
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
				qNumHeader = section2(7)& "<br><b>"&section2(23)&" <span style='color:red;'>"&section2(24)&"</span> "&section2(25)&" "& session("focalPersonName") & "'s <span style='color:red;'>"&section2(16)&"</span> "&section2(17)&":</b>"

				For i = 0 to 45
				formatNumb(i)
						response.Write(sectionNumb)
				inventory(i) = languageGetText(14, "section2_em_" & sectionNumbFormat, activeLanguage)
				Next

			case "13AEF" ' Eval Female 360 Aspirational ASI inventory questions
				'qNumHeader = "The person I am describing, " & session("focalPersonName") & ":" ' text on top of block of qNums
'				qNumHeader = section2(7)& "<br><b>"&section2(10)&" " & session("focalPersonName") & "'s "& section2(11) &"</b>"
				qNumHeader = section2(7)& "<br><b>"&section2(23)&" <span style='color:red;'>"&section2(24)&"</span> "&section2(25)&" "& session("focalPersonName") & "'s <span style='color:red;'>"&section2(16)&"</span> "&section2(17)&":</b>"

				For i = 0 to 45
				formatNumb(i)
						response.Write(sectionNumb)
				inventory(i) = languageGetText(13, "section2_ef_" & sectionNumbFormat, activeLanguage)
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
				Response.Redirect("info.asp?task=error")
				
		end select
		

'	validation
	dim qError(7)
	if Request.QueryString("qNumMissing") <> "" then
		eText = "&nbsp;<br>" & section2(4) & "&nbsp;" & Request.QueryString("qNumMissing")
		formData = Request.QueryString("formData")	
	end if
%>

<html>
<head>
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
		ele.style.display="none";
		document.body.style.cursor = 'wait';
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
					ele.style.display="";
					document.body.style.cursor = 'default';
					alert("Please answer question number " + qNum);
					return (false);
				}
				pass = 0;
			} // next qNum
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

<title><%=Session("invTitle")%> Assessment - Section 2, batch <%=session("section2index")%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">
<link rel="stylesheet" href="../instrument_styles.css" type="text/css">
<style>
	.hoverRow{
		background: #ffffff;
	}
	/* Define the hover highlight color for the table row */
    .hoverRow:hover {
          background-color: #eee;
    }
</style>

</head>

<body>
    <!--#include virtual='/ssi/banner.asp'-->

<div align="center"><center>
<table border="0" width="600" height="74" cellspacing="0" cellpadding="0">
  <tr>
    <td align="center">

<!--    <img src="../images/banner_asi_580w.gif" alt="Go to the CLI home page" border="0" width="580" height="90"></a>--></td>
  </tr>
  <tr>
	<td align='center' class='fontLarge' valign='middle'><font color='#990000'><%=eText%></font></td>
  </tr>
</table>
</center></div>

<form method="post" action="section2_process.asp" onSubmit='return submitCheck();' id="lblForm" name="lblForm">

<%
	if not isNull(session("redirectedInventory")) and session("redirectedInventory") = "1" then
		response.write( "<center>" & section2(28) & "<center>" & chr(10))
		session("redirectedInventory") = 0
	end if

	if session("section2index") = 9 then
		buttonVar = section2(6)
	else
		buttonVar = section2(5)
	end if

	submitButton = "<div id='divSubBtn'><p align='right'><input type='button' value='" & buttonVar & "' onClick=""javascript:submitBatch('" & session("section2index") & "')""  class='submit' ></p></div>"
	
	
	startQnum = ((session("section2index")-1)*5)+1
		
	Response.Write("<div align='center'><center>" & chr(10))' banner 
	Response.Write("<table class='fontMed' width='600' cellspacing='0' cellpadding='0' border='0'>" & chr(10))
 	Response.Write("<tr><td width='30'><img src='../images/spacer.gif' width='30' height='2'></td>" & chr(10))
 	Response.Write("<td width='400'><img src='../images/spacer.gif' width='400' height='2'></td>" & chr(10))
 	Response.Write("<td width='85'><img src='../images/spacer.gif' width='85' height='2'></td>" & chr(10))
 	Response.Write("<td width='85'><img src='../images/spacer.gif' width='85' height='2'></td></tr>" & chr(10))
 		
	Response.Write("<tr><td></td><td>" & qNumHeader & "</td>" & chr(10))
   	Response.Write("<td align='left' valign='bottom'>" & section2(2) & "</td>" & chr(10))
 	Response.Write("<td align='right' valign='bottom'>" & section2(3) & "</td></tr>" & chr(10))
	Response.Write("<tr><td colspan='4'><img src='../images/spacer.gif' width='600' height='8'></td></tr>" & chr(10))

	qCounter = 0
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
			
		Response.Write("<tr class='hoverRow'><td height='40' valign='middle' align='right'>" & spacerPad )
		Response.Write("<font color='#000099'>" & qNum & ".&nbsp;</font></td>" & chr(10))
 		Response.Write("<td valign='middle' align='left'>" & inventory(qNum) & "</td>" & chr(10))
 		Response.Write("<td valign='middle' colspan='2' style='padding-top:16px; padding-bottom:16px;'>" & spacerPad & "<img src='../images/spacer.gif' width='3' height='10'>")
 		
		Response.Write("<input type='radio' name='q" & qNum & "' value='1'" & qError(1) & "><img src='../images/spacer.gif' width='3' height='10'>")
		Response.Write("<input type='radio' name='q" & qNum & "' value='2'" & qError(2) & "><img src='../images/spacer.gif' width='3' height='10'>")
		Response.Write("<input type='radio' name='q" & qNum & "' value='3'" & qError(3) & "><img src='../images/spacer.gif' width='3' height='10'>")
		Response.Write("<input type='radio' name='q" & qNum & "' value='4'" & qError(4) & "><img src='../images/spacer.gif' width='3' height='10'>")
		Response.Write("<input type='radio' name='q" & qNum & "' value='5'" & qError(5) & "><img src='../images/spacer.gif' width='3' height='10'>")
		Response.Write("<input type='radio' name='q" & qNum & "' value='6'" & qError(6) & "><img src='../images/spacer.gif' width='3' height='10'>")
		Response.Write("<input type='radio' name='q" & qNum & "' value='7'" & qError(7) & "></td></tr>" & chr(10))
	next

	Response.Write("<tr id='trSubBtn'><td colspan='4' align='right'>&nbsp;<br>")
	Response.Write( submitButton & "</td></tr>" & chr(10))' use next 5 or submit section 3 button
	if session("adminAccess") then
		Response.Write("<tr><td colspan='2'></td><td colspan='2' align='center'><br><img src='images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""javascript:setRandom('" & session("section2index") & "');"" class='linkMed'>Set random answers</a>&nbsp;<img src='images/nav_dot.gif' width='10' height='18'>")
		Response.Write("<br><img src='images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""javascript:skipSection('" & session("section2index") & "');"" class='linkMed'>Go to section 3</a>&nbsp;<img src='images/nav_dot.gif' width='10' height='18'></td></tr>")
	end if
	
	Response.Write("</table></center></div>" & chr(10))
'	Response.Write("<p align='center'><img src='images/pencil.gif' width='270' height='20'></p>" & chr(10))
	Response.Write("<img src='../images/spacer.gif' width='10' height='200'>" & chr(10))
	call saveTmpInstrumentsData() 'save the session variables				
%>	

</form>
</body>
</html>
