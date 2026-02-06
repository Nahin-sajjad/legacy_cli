<%
'	version 8.0 5/14/2004
'	section2_factor.asp

'	12/12/01 Version 7.1  factor analysis

	Response.Buffer = true
	
	if not session("asiAllowed") and not session("oasiAllowed") then Response.Redirect("login_inventory.asp?task=logout")
	if not session("section1OK") then Response.Redirect("info.asp?task=error")
	
	USver = true
	if session("language") <> "" then USver = false
	
	dim qASI(50)
	qASI(1) = "For me, the most gratifying thing is to have solved a tough problem"
'	qASI(2) = "I get to know important people in order to succeed"
	qASI(2) = "I remember people's talents and connections, so I can call on them for future tasks"
	qASI(3) = "I achieve my goals through contributing to the success of others"
	qASI(4) = "For me, winning is the most important thing"
'	qASI(5) = "When I want to achieve something, I look for assistance"
	qASI(5) = "I select people to accomplish a task, even if they have never done it before"
	
'	qASI(6) = "I work hard to achieve so people will think well of me"
	qASI(6) = "I let people know that I am willing to make sacrifices for a cause I support"
	qASI(7) = "I want to be the leader"
	qASI(8) = "More than anything else, I like to take on a challenging task"
	qASI(9) = "Faced with a task, I prefer a team approach to an individual one"
	qASI(10) = "I seek out leadership positions"

	qASI(11) = "Winning in competition is the most thrilling thing I can imagine"
	qASI(12) = "I feel the successes or failures of those close to me as if they were my own"
'	qASI(13) = "I strive to achieve so that I will be well liked"
	qASI(13) = "I make jokes about myself so people will feel more comfortable around me"
	qASI(14) = "The more competitive the situation, the better I like it"
	qASI(15) = "Real team effort is the best way for me to get a job done"

	qASI(16) = "I achieve by guiding others towards their goals"
	qASI(17) = "For me, the most exciting thing is working on a tough problem"
'	qASI(18) = "I seek guidance when I have a task to accomplish"
	qASI(18) = "To accomplish a goal, I depend on others"
	qASI(19) = "I have a sense of failure when those I care about do poorly"
'	qASI(20) = "I develop some relationships with others to get what I need to succeed"
	qASI(20) = "To get things done, I look to meet new people through everyone I know"
	
	qASI(21) = "I seek positions of authority"
	qASI(22) = "I am not happy if I don't come out on top in a competitive situation"
	qASI(23) = "My way of achieving is by coaching others to their own success"
	qASI(24) = "For me, group effort is the most effective means to accomplishment"
'	qASI(25) = "I look for support from others when undertaking a new task"
	qASI(25) = "After I outline a goal, I let others attain the goal in their own way"
	
'	qASI(26) = "I establish some relationships for the benefits they bring"
	qASI(26) = "To accomplish my tasks, I include people with different strengths in my network"
'	qASI(27) = "I try to be successful at what I do so that I will be respected"
	qASI(27) = "To inspire people to help me achieve a goal, I do things that are dramatic"
	qASI(28) = "I want to take charge when working with others"
	qASI(29) = "When a loved one succeeds, I also have a sense of accomplishment although I make no direct contribution"
'	qASI(30) = "I strive to achieve in order to gain recognition"
	qASI(30) = "I purposely do unexpected things to draw people to my mission"
	
'	qASI(31) = "I look for reassurance from others when making decisions"
	qASI(31) = "To get things done, I am comfortable handing tasks over to others"
	qASI(32) = "For me, the greatest accomplishment is when the people I love achieve their goals"
	qASI(33) = "I go out of my way to work on challenging tasks"
	qASI(34) = "I succeed by taking an active part in helping others achieve success"
'	qASI(35) = "I use my relationships with others to get things done"
	qASI(35) = "When I meet people, I try to find out if we have any mutual friends"
	
	qASI(36) = "Working with others brings out my best efforts"
	qASI(37) = "I select competitive situations because I do better when I compete"
	qASI(38) = "Being the person in charge is exciting to me"
'	qASI(39) = "I work to accomplish my goals to gain the admiration of others"
	qASI(39) = "To achieve a goal, I use everything about myself including my personality and appearance"
'	qASI(40) = "I establish a relationship with one person in order to get to know others"
	qASI(40) = "To get things done, I carefully select a person with the right talents for the task"
	
	qASI(41) = "My way of achieving is by helping others to learn how to get what they want"
	qASI(42) = "The accomplishments of others give me a feeling of accomplishment as well"
	qASI(43) = "For me, the greatest satisfaction comes from breaking through to the solution of a new problem"
'	qASI(44) = "When I encounter a difficult problem, I go for help"
	qASI(44) = "Once I select people to work on a task, I let them do it their way"
	qASI(45) = "My best achievements come from working with others"

	qASI(46) = "I reach out to my opponents when trying to solve a problem"
	qASI(47) = "To accomplish my goals, I look to my network to get important information"
	qASI(48) = "I look for just the right moment to deliver my message"
	qASI(49) = "Once I describe my goal to others, I trust them to make it happen"
	qASI(50) = "I keep in touch with people because they may be able to help me later"

%>

<html>
<head>
<script language="JavaScript">
<!--

function nextBatch(where,batchNum) {
	if (validate(document.forms[0],batchNum)) {
		window.location.hash = where
		return
	}
	return
}

function send() {
	if (validate(document.forms[0],10)) {
		document.forms[0].submit();  // Submit form
	}
        return;
}

function validate(zz,bNum) {
	var form = document.forms[0];
	var index = 0;
	var pass = 0;
	var startQ = ((bNum-1) * 5) + 1;// start checking at this qNum#
	var endQ = startQ + 5;
	
	if ( bNum == 10 ) { //submit button, check all 45 qNums
		startQ = 1
//		endQ = 46
		endQ = 51
		}

	for ( var qNum = startQ ; qNum < endQ; qNum++ ) { // loop thru qNum #'s
		index = (qNum - 1) * 7;
		pass = 0;
		for ( var radio = 0 ; radio < 7 ; radio ++ ) {// loop thru radio array for a qNum
			if ( form.elements[index].checked ) {
				pass = 1
				}
			index = index + 1;
		} // next radio

			if ( pass == 0) {
				alert("Please answer question number " + qNum);
				location.href = "section2_factor.asp#batch" + ( Math.floor((qNum-1) / 5 ) + 1 );
				return (false);
			}
			pass = 0;
	} // next qNum
	return (true);
}

//-->
</script>

<title>ASI Inventory - Section2</title>

</head>

<body background="../images/background.gif"><!-- onLoad="window.location.hash='start'">-->

<form method="post" action="section2_process_factor.asp" id="form1" name="form1">

<%
	dim thisInventory(50)' array for qNums on this version - ASI or OASI
	select case session("lblVersion")
		case "13R"
			qNumHeader = "" ' text on top of block of qNums
			for c = 1 to 50
				thisInventory(c) = qASI(c)
			next
	'	case "13O"
	'		qNumHeader = "This organization rewards people:"
	'		for c = 1 to 50
	'			thisInventory(c) = qOASI(c)
	'		next
		case else' error
			Response.Redirect("index.asp")
	end select
	
	adminUser = "" ' set adminUser to " checked" to fill in default answers
	if session("passAccess") then adminUser = " checked" end if

	qNum = 1
	dim next5(10)
	for c = 1 to 9 'set 'next five qNums' links
		next5(c) = "<a href=""javascript:nextBatch('batch" & c+1 & "','" & c & "')""><img src='images/button_next_five.gif' alt='Go to the next five qNums' border='0' width='131' height='28' align='center'></a>"
	next
	next5(10) = "<a href='JavaScript:send()'><img src='images/button_section2.gif' alt='Finish Section Two' border='0' width='131' height='28' align='center'></a>"

	dim height(5)
	height(1) = "height='32' "
	height(2) = height(1)
	height(3) = height(1)
	height(4) = height(1)
	height(5) = "height='22' "

	for c = 1 to 10' space between qNum blocks
		blankSpace = blankSpace + "<p>&nbsp; </p>"
	next

	Response.Flush
	
'	if USver then ' english version
		for c = 1 to 10 ' 10 blocks of 5 qNums - banner, bookmark, header, always, never
			Response.Write("<div align='center'><center>" & chr(10))
			Response.Write("<table width='600' cellspacing='0' cellpadding='0' border='0'>" & chr(10))
 			Response.Write("<tr><td width='20'><img src='images/spacer.gif' width='20' height='2'></td>" & chr(10))
 			Response.Write("<td width='400'><img src='images/spacer.gif' width='400' height='2'></td>" & chr(10))
 			Response.Write("<td width='90'><img src='images/spacer.gif' width='90' height='2'></td>" & chr(10))
 			Response.Write("<td width='90'><img src='images/spacer.gif' width='90' height='2'></td></tr>" & chr(10))
 		
 			Response.Write("<tr><td colspan='4' align='center'>" & chr(10))
 			Response.Write("<a name='batch" & c & "'><img src='images/spacer.gif' width='600' height='8'></a><br>")
 			Response.Write("<a href='https://assess.connectiveleadership.com'><img src='images/banner_asi.gif' alt='Go to the ClI home page' border='0' width='600' height='74'></a>" & chr(10))
 			Response.Write("<br>&nbsp;</td></tr>" & chr(10))
			
			Response.Write("<tr><td></td><td>" & qNumHeader & "</td>" & chr(10))
   			Response.Write("<td align='left'>&nbsp;&nbsp;Never</td>" & chr(10))
 			Response.Write("<td align='right'>Always&nbsp;&nbsp;&nbsp;&nbsp;</td></tr>" & chr(10))
			Response.Write("<tr><td colspan='4'><img src='images/spacer.gif' width='600' height='8'></td></tr>" & chr(10))

			for cx = 1 to 5' qNums
				Response.Write("<tr><td " & height(cx) & "valign='top'>")
				Response.Write("<font color='#0000ff'>" & qNum & ".</font></td>" & chr(10))
 				Response.Write("<td valign='top' align='left'>" & thisInventory (qNum) & "</td>" & chr(10))
 				Response.Write("<td valign='top' colspan='2'>&nbsp;")
				Response.Write("<input type='radio' name='q" & qNum & "' value='1'>&nbsp;")
				Response.Write("<input type='radio' name='q" & qNum & "' value='2'>&nbsp;")
				Response.Write("<input type='radio' name='q" & qNum & "' value='3'>&nbsp;")
				Response.Write("<input type='radio' name='q" & qNum & "' value='4'" & adminUser & ">&nbsp;")' add checked to make default if admin user
				Response.Write("<input type='radio' name='q" & qNum & "' value='5'>&nbsp;")
				Response.Write("<input type='radio' name='q" & qNum & "' value='6'>&nbsp;")
				Response.Write("<input type='radio' name='q" & qNum & "' value='7'></td></tr>" & chr(10))
				qNum = qNum + 1
			next

			Response.Write("<tr><td colspan='4' align='right'>&nbsp;<br>" & chr(10))
			Response.Write( next5 (c) & "<img src='images/spacer.gif' width='25' height='20'></td>" & chr(10))' create 'next 5' button
			Response.Write("</tr></table></center></div>" & chr(10))

			if qNum < 50 then'	space between blocks
				Response.Write( blankSpace )
			end if
		next' block
		
'	end if' USver
	
'	Response.Write("<p align='center'><img src='images/pencil.gif' width='270' height='20'></p>" & chr(10))
	Response.Write("<img src='../images/spacer.gif' width='10' height='200'>" & chr(10))
	Response.Write( blankSpace )	
	Response.Write("</form></body></html>")
%>