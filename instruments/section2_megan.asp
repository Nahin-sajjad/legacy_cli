<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	revised 8/1/2003 - Version 8.0 - foreign language coding added

'	Megan Beyer ASI male/female project 2/18/04
'	There are 2 ASI versions. 
'	One for women to complete and the other for men to complete.

	Response.Buffer = true
	
	if not session("asiAllowed") and not session("oasiAllowed") then Response.Redirect("login_inventory.asp?task=logout")
	if not session("section1OK") then Response.Redirect("info.asp?task=error")
	if session("section2index") < 1 then Response.Redirect("info.asp?task=error")
	
	if session("groupCode") = "9750" or session("groupCode") = "9751" then' Megan Beyer ASI male/female project 2/18/04
		userSex = Request.QueryString("userSex")
		if userSex = "" and session("lblVersion") = "13R" then Response.Redirect("info.asp?task=error")' no sex for OASI's (13O)
		else
			Response.Redirect("section2.asp")
	end if

	Response.ExpiresAbsolute = Now() - 1
	Response.Expires = 0
	Response.CacheControl = "no-cache"
	
'	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language")
	imgClose = ".gif' border='0'>"

'	set spacer for questions	
	if session("language") = "thai" then spacerPad = "<img src='images/spacer.gif' width='1' height='5'><br>"
	
	formSubmit = "images/button_next_five.gif"
	formSubmitHover = "images/button_next_five_hover.gif"
	formSubmitSection2 = "images/button_section2.gif"
	formSubmitHoverSection2 = "images/button_section2_hover.gif"
	 
	dim inventory(45)' array for qNums on this version - ASI or OASI	
	textCount = 6
	dim section2()
	redim section2(textCount)
	if session("language") = "usa" then
		section2(1) = "This organization rewards people:"
		section2(2) = "&nbsp;&nbsp;Never"
		section2(3) = "Always&nbsp;&nbsp;"
		section2(4) = "Please answer question number"
		section2(5) = "<a href=""javascript:submitBatch('" & session("section2index") & "')"" onMouseOver=""submit_next_five.src=button_next_five_hover.src"" onMouseOut=""submit_next_five.src=button_next_five.src""><img src='images/button_next_five.gif' alt='Submit this section' border='0' align='center' name='submit_next_five'></a>"
		section2(6) = "<a href=""javascript:submitBatch('" & session("section2index") & "')"" onMouseOver=""submit_section2.src=button_section2_hover.src"" onMouseOut=""submit_section2.src=button_section2.src""><img src='images/button_section2.gif' alt='Finish section 2' border='0' align='center' name='submit_section2'></a>"
		
		select case session("lblVersion")
			case "13R" ' ASI inventory questions
				qNumHeader = "" ' text on top of block of qNums
				
				if userSex = 1 then' The Survey for men to Complete  : 1=male, 2=female
					inventory(1) = "For women, the most gratifying thing is to have solved a tough problem"
					inventory(2) = "Women get to know important people in order to succeed"
					inventory(3) = "Women achieve their goals through contributing to the success of others"
					inventory(4) = "For women, winning is the most important thing"
					inventory(5) = "When women want to achieve something, they look for assistance"

					inventory(6) = "Women work hard to achieve so people will think well of them"
					inventory(7) = "Women want to be the leader"
					inventory(8) = "More than anything else, women like to take on challenging tasks"
					inventory(9) = "Faced with a task, women prefer a team approach to an individual one"
					inventory(10) = "Women seek out leadership positions"

					inventory(11) = "Winning in competition is the most thrilling thing women can imagine"
					inventory(12) = "Women feel the successes or failures of those close to them as if they were their own"
					inventory(13) = "Women strive to achieve so that they will be well liked"
					inventory(14) = "The more competitive the situation, the better women like it"
					inventory(15) = "Real team effort is the best way for women to get a job done"

					inventory(16) = "Women achieve by guiding others towards their goals"
					inventory(17) = "For women, the most exciting thing is working on a tough problem"
					inventory(18) = "Women seek guidance when they have a task to accomplish"
					inventory(19) = "Women have a sense of failure when those they care about do poorly"
					inventory(20) = "Women develop some relationships with others to get what they need to succeed"

					inventory(21) = "Women seek positions of authority"
					inventory(22) = "Women are not happy if they don't come out on top in a competitive situation"
					inventory(23) = "A woman's way of achieving is by coaching others to their own success"
					inventory(24) = "For women, group effort is the most effective means to accomplishment"
					inventory(25) = "Women look for support from others when undertaking a new task"

					inventory(26) = "Women establish some relationships for the benefits they bring"
					inventory(27) = "Women try to be successful at what they do so that they will be respected"
					inventory(28) = "Women want to take charge when working with others"
					inventory(29) = "When a loved one succeeds, women also have a sense of accomplishment although they may make no direct contribution"
					inventory(30) = "Women strive to achieve in order to gain recognition"

					inventory(31) = "Women look for reassurance from others when making decisions"
					inventory(32) = "For women, the greatest accomplishment is when the people they love achieve their goals"
					inventory(33) = "Women go out of their way to work on challenging tasks"
					inventory(34) = "Women succeed by taking an active part in helping others achieve success"
					inventory(35) = "Women use their relationships with others to get things done"

					inventory(36) = "Working with others brings out women's best efforts"
					inventory(37) = "Women select competitive situations because they do better when they compete"
					inventory(38) = "Being the person in charge is exciting to women"
					inventory(39) = "Women work to accomplish their goals to gain the admiration of others"
					inventory(40) = "Women establish a relationship with one person in order to get to know others"

					inventory(41) = "Women's way of achieving is by helping others to learn how to get what they want"
					inventory(42) = "The accomplishments of others give women a feeling of accomplishment as well"
					inventory(43) = "For women, the greatest satisfaction comes from breaking through to the solution of a new problem"
					inventory(44) = "When women encounter a difficult problem, they go for help"
					inventory(45) = "Women's best achievements come from working with others"
					else ' The Survey for Women to Complete
						inventory(1) = "For men, the most gratifying thing is to have solved a tough problem"
						inventory(2) = "Men get to know important people in order to succeed"
						inventory(3) = "Men achieve their goals through contributing to the success of others"
						inventory(4) = "For men, winning is the most important thing"
						inventory(5) = "When men want to achieve something, they look for assistance"

						inventory(6) = "Men work hard to achieve so people will think well of them"
						inventory(7) = "Men want to be the leader"
						inventory(8) = "More than anything else, men like to take on challenging tasks"
						inventory(9) = "Faced with a task, men prefer a team approach to an individual one"
						inventory(10) = "Men seek out leadership positions"

						inventory(11) = "Winning in competition is the most thrilling thing men can imagine"
						inventory(12) = "Men feel the successes or failures of those close to them as if they were their own"
						inventory(13) = "Men strive to achieve so that they will be well liked"
						inventory(14) = "The more competitive the situation, the better men like it"
						inventory(15) = "Real team effort is the best way for men to get a job done"

						inventory(16) = "Men achieve by guiding others towards their goals"
						inventory(17) = "For men, the most exciting thing is working on a tough problem"
						inventory(18) = "Men seek guidance when they have a task to accomplish"
						inventory(19) = "Men have a sense of failure when those they care about do poorly"
						inventory(20) = "Men develop some relationships with others to get what they need to succeed"

						inventory(21) = "Men seek positions of authority"
						inventory(22) = "Men are not happy if they don't come out on top in a competitive situation"
						inventory(23) = "A man's way of achieving is by coaching others to their own success"
						inventory(24) = "For men, group effort is the most effective means to accomplishment"
						inventory(25) = "Men look for support from others when undertaking a new task"

						inventory(26) = "Men establish some relationships for the benefits they bring"
						inventory(27) = "Men try to be successful at what they do so that they will be respected"
						inventory(28) = "Men want to take charge when working with others"
						inventory(29) = "When a loved one succeeds, men also have a sense of accomplishment although they may make no direct contribution"
						inventory(30) = "Men strive to achieve in order to gain recognition"

						inventory(31) = "Men look for reassurance from others when making decisions"
						inventory(32) = "For men, the greatest accomplishment is when the people they love achieve their goals"
						inventory(33) = "Men go out of their way to work on challenging tasks"
						inventory(34) = "Men succeed by taking an active part in helping others achieve success"
						inventory(35) = "Men use their relationships with others to get things done"

						inventory(36) = "Working with others brings out men's best efforts"
						inventory(37) = "Men select competitive situations because they do better when they compete"
						inventory(38) = "Being the person in charge is exciting to men"
						inventory(39) = "Men work to accomplish their goals to gain the admiration of others"
						inventory(40) = "Men establish a relationship with one person in order to get to know others"

						inventory(41) = "Men's way of achieving is by helping others to learn how to get what they want"
						inventory(42) = "The accomplishments of others give men a feeling of accomplishment as well"
						inventory(43) = "For men, the greatest satisfaction comes from breaking through to the solution of a new problem"
						inventory(44) = "When men encounter a difficult problem, they go for help"
						inventory(45) = "Men's best achievements come from working with others"

					
				end if
			case "13O" ' OASI inventory questions
				qNumHeader = section2(1)' This organization rewards people:
				
				inventory(1) = "Who are most gratified by solving a tough problem"
				inventory(2) = "Who get to know important people in order to succeed"
				inventory(3) = "Who achieve their own goals through contributing to the success of others"
				inventory(4) = "For whom winning is the most important thing"
				inventory(5) = "Who look for assistance when they want to achieve something"

				inventory(6) = "Who work hard to achieve so people will think well of them"
				inventory(7) = "Who want to be leaders"
				inventory(8) = "Who like to take charge on a challenging task more than anything else"
				inventory(9) = "Who, when faced with a task, prefer a team approach to an individual one"
				inventory(10) = "Who seek out leadership positions"

				inventory(11) = "For whom winning in competition is the most thrilling thing they can imagine"
				inventory(12) = "Who feel the successes or failures of those close to them as if they were their own"
				inventory(13) = "Who strive to achieve so that they will be well liked"
				inventory(14) = "Who like a situation more, the more competitive it is"
				inventory(15) = "Who believe that real team effort is the best way to get a job done"

				inventory(16) = "Who enjoy guiding others towards their goals"
				inventory(17) = "For whom the most exciting thing is working on tough problems"
				inventory(18) = "Who seek guidance when they have a task to accomplish"
				inventory(19) = "Who have a sense of failure when those they care about do poorly"
				inventory(20) = "Who develop some relationships with others to get what they need to succeed"

				inventory(21) = "Who seek positions of authority"
				inventory(22) = "Who are not happy if they don't come out on top in a competitive situation"
				inventory(23) = "Whose way of achieving is by coaching others to their own success"
				inventory(24) = "For whom group effort is the most effective means to accomplishment"
				inventory(25) = "Who look for support from others when undertaking a new task"

				inventory(26) = "Who establish relationships for the benefits they can bring"
				inventory(27) = "Who try to be successful at what they do so that they will be respected"
				inventory(28) = "Who want to take charge when working with others"
				inventory(29) = "Who have a sense of accomplishment when someone close to them succeeds, even though they make no direct contribution"
				inventory(30) = "Who strive to achieve in order to gain recognition"

				inventory(31) = "Who look for reassurance from others when making decisions"
				inventory(32) = "Whose greatest accomplishment is when people they are close to achieve their goals"
				inventory(33) = "Who go out of their way to work on challenging tasks"
				inventory(34) = "Who succeed by taking an active part in helping others achieve success"
				inventory(35) = "Who use their relationships with others to get things done"

				inventory(36) = "Whose best efforts are brought out by working with others"
				inventory(37) = "Who select competitive situations because they do better when they compete"
				inventory(38) = "For whom being the person in charge is exciting"
				inventory(39) = "Who work to accomplish their goals to gain the admiration of others"
				inventory(40) = "Who establish a relationship with one person in order to get to know others"

				inventory(41) = "Who achieve by helping others learn how to get what they want"
				inventory(42) = "Who get a feeling of accomplishment from the accomplishments of people close to them"
				inventory(43) = "For whom the greatest satisfaction comes from breaking through to the solution of a new problem"
				inventory(44) = "Who go for help when they encounter a difficult problem"
				inventory(45) = "Whose best achievements come from working with others"
	
			case else' error
				Response.Redirect("info.asp?task=error")
				
		end select
		
		else ' foreign version
			for c = 1 to textCount
				section2(c) = imgOpen & "/section2_" & c & imgClose
			next
			section2(4) = section2(4) & "<br>" ' answer question number ??
			
			section2(5) = imgOpen & "/section2_5.gif' border='0' name='submit_next_five'>"
			section2(5) = "<a href=""javascript:send();"" onMouseOver=""submit_next_five.src=button_next_five_hover.src"" onMouseOut=""submit_next_five.src=button_next_five.src"">" & section2(5) & "</a>"' next five
			section2(6) = imgOpen & "/section2_6.gif' border='0' name='submit_section2'>"
			section2(6) = "<a href=""javascript:send();"" onMouseOver=""submit_section2.src=button_section2_hover.src"" onMouseOut=""submit_section2.src=button_section2.src"">" & section2(6) & "</a>"' submit section2
			
			formSubmit = "images/" & session("language") & "/section2_5.gif"
			formSubmitHover = "images/" & session("language") & "/section2_5_hover.gif"
			formSubmitSection2 = "images/" & session("language") & "/section2_6.gif"
			formSubmitHoverSection2 = "images/" & session("language") & "/section2_6_hover.gif"
	
			select case session("lblVersion")
				case "13R" ' ASI inventory questions
					qNumHeader = "" ' text on top of block of qNums
					
					for c = 1 to 45
						inventory(c) = imgOpen & "/section2_asi" & c & imgClose
					next
				
				case "13O" ' OASI inventory questions
					qNumHeader = section2(1)' This organization rewards people:
					for c = 1 to 45
						inventory(c) = imgOpen & "/section2_oasi" & c & imgClose
					next
				
				case else' error
					Response.Redirect("info.asp?task=error")
					
			end select
		
	end if ' session("language") = "usa"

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
			document.forms[0].submit();
			}
//		}
		
	function submitBatch(batchNum) {
//		if (submitCheck()) {
			if (validate(batchNum)) {
				document.forms[0].submit();
				} //else {
				//	submitted = false
				//	}
//			}
	        return;
		}

	function validate(bNum) {
		var form = document.forms[0];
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
					alert("Please answer question number " + qNum);
					return (false);
				}
				pass = 0;
			} // next qNum
			return (true);
		}

-->
</script>

<title>ASI Inventory - Section 2, batch <%=session("section2index")%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif">

<div align="center"><center>
<table border="0" width="600" height="74" cellspacing="0" cellpadding="0">
  <tr>
    <td align="center"><a href="../index.asp?task=logout"><img src="../images/banner_asi.gif" alt="Go to the CLI home page" border="0" width="580" height="74"></a></td>
  </tr>
  <tr>
	<td align='center' class='fontLarge' valign='top'><font color='#990000'><%=eText%></font></td>
  </tr>
</table>
</center></div>

<form method="post" action="section2_process_megan.asp?userSex=<%=userSex%>" onSubmit='return submitCheck()' id="form1" name="form1">

<%

	adminUser = "" ' set adminUser to " checked" to fill in default answers
	if session("passAccess") then adminUser = " checked" end if

	submitButton = section2(5)
	if session("section2index") = 9 then submitButton = section2(6)
	
	startQnum = ((session("section2index")-1)*5)+1
		
	Response.Write("<div align='center'><center>" & chr(10))' banner 
	Response.Write("<table width='600' cellspacing='0' cellpadding='0' border='0'>" & chr(10))
 	Response.Write("<tr><td width='30'><img src='images/spacer.gif' width='30' height='2'></td>" & chr(10))
 	Response.Write("<td width='400'><img src='images/spacer.gif' width='400' height='2'></td>" & chr(10))
 	Response.Write("<td width='85'><img src='images/spacer.gif' width='85' height='2'></td>" & chr(10))
 	Response.Write("<td width='85'><img src='images/spacer.gif' width='85' height='2'></td></tr>" & chr(10))
 		
	Response.Write("<tr><td></td><td class='fontMed'>" & qNumHeader & "</td>" & chr(10))
   	Response.Write("<td align='left' class='fontMed'>" & section2(2) & "</td>" & chr(10))
 	Response.Write("<td align='right' class='fontMed'>" & section2(3) & "</td></tr>" & chr(10))
	Response.Write("<tr><td colspan='4'><img src='images/spacer.gif' width='600' height='8'></td></tr>" & chr(10))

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
			
		Response.Write("<tr><td height='40' valign='top' align='right' class='fontMed'>" & spacerPad )
		Response.Write("<font color='#000099'>" & qNum & ".&nbsp;</font></td>" & chr(10))
 		Response.Write("<td valign='top' align='left' class='fontMed'>" & inventory(qNum) & "</td>" & chr(10))
 		Response.Write("<td valign='top' colspan='2'>" & spacerPad & "&nbsp;")
		Response.Write("<input type='radio' name='q" & qNum & "' value='1'" & qError(1) & ">&nbsp;")
		Response.Write("<input type='radio' name='q" & qNum & "' value='2'" & qError(2) & ">&nbsp;")
		Response.Write("<input type='radio' name='q" & qNum & "' value='3'" & qError(3) & ">&nbsp;")
		Response.Write("<input type='radio' name='q" & qNum & "' value='4'" & qError(4) & adminUser & ">&nbsp;")' add checked to make default if admin user
		Response.Write("<input type='radio' name='q" & qNum & "' value='5'" & qError(5) & ">&nbsp;")
		Response.Write("<input type='radio' name='q" & qNum & "' value='6'" & qError(6) & ">&nbsp;")
		Response.Write("<input type='radio' name='q" & qNum & "' value='7'" & qError(7) & "></td></tr>" & chr(10))
	next

	Response.Write("<tr><td colspan='4' align='right'>&nbsp;<br>" & chr(10))
	Response.Write( submitButton & "</td>" & chr(10))' use next 5 or submit section 3 button
	Response.Write("</tr></table></center></div>" & chr(10))
	
'	Response.Write("<p align='center'><img src='images/pencil.gif' width='270' height='20'></p>" & chr(10))
	Response.Write("<img src='../images/spacer.gif' width='10' height='200'>" & chr(10))

%>	

</form>

</body>
</html>
