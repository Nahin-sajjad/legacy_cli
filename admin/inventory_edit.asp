<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true

	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/display_style_scores.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

	<!--#include virtual='/ssi/graph.asp'-->

<%


'	+++++	Define page vars
	pageSingle = "L-BL Inventory"
	frameName = "inventory"
	tableWidth = 644
	colSpan = 3
	
	iconName = "XXreplaceXX"
	
	pageTitle = "L-BL Inventory"
	basePageTitle = "<a href='../kb/menu_inventory.asp' class='linkHeading'>Inventories:</a>&nbsp;"
		
	eCode = Request.QueryString("eCode")
	ID = Request.QueryString("ID")
	PGRAPH = Request.QueryString("PGRAPH") '99=From PHP -> createPolarGraph.PHP
	PGRAPH=99 'JWTEMP
	if lcase(right(ID,1)) = "c" then Response.Redirect("composites_db_edit.asp?compositeID=" & ID)
	if lcase(right(ID,1)) = "a" then Response.Redirect("asset_edit.asp?ID=" & ID)
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
		
	set rsDB = Server.CreateObject("ADODB.RecordSet")
		
	dim demog(59,2)
	demog(1,0) = "sex"' database field names
	demog(2,0) = "age"
	demog(3,0) = "citizenship"
	demog(4,0) = "race"
	demog(5,0) = "marital_status"
	demog(6,0) = "children"
	demog(7,0) = "completed_education"
	demog(8,0) = "highest_degree"
	demog(9,0) = "other_degree"
	demog(10,0) = "degree_field"
	demog(11,0) = "student_status"
	demog(12,0) = "work_history"
	demog(13,0) = "part_time"
	demog(14,0) = "full_time"
	demog(15,0) = "employed_full_time"
	demog(16,0) = "retired"
	demog(17,0) = "employed_part_time"
	demog(18,0) = "homemaker_part_time"
	demog(19,0) = "unemployed"
	demog(20,0) = "homemaker_full_time"
	demog(21,0) = "volunteer"
	demog(22,0) = "level_within_work"
	demog(23,0) = "other_level"
	demog(24,0) = "years_at_present"
	demog(25,0) = "current_occupation_text"
	demog(26,0) = "current_job_title"
	demog(27,0) = "employer_type"
	demog(28,0) = "other_employer"
	demog(29,0) = "employers_field_text"
	demog(30,0) = "current_occupation" ' added 3/23/1 soc code
	demog(31,0) = "naicsCode" ' added 3/23/1 sic code
	demog(32,0) = "MAJOR2" ' added 8/13/1
	demog(33,0) = "race1" ' American Indian ' added 3/12/2003 : race category split to allow multi select
	demog(34,0) = "race2" ' Alaskan Native
	demog(35,0) = "race3" ' Black, not of Hispanic origin
	demog(36,0) = "race4" ' Asian or Pacific Islander
	demog(37,0) = "race5" ' Hispanic / Spanish
	demog(38,0) = "race6" ' White, not of Hispanic origin
	demog(39,0) = "newrace1"	'added 10/9/2010 to replace race1-6 fields with 2010 census race/ethnicity fields 1-20
	demog(40,0) = "newrace2"
	demog(41,0) = "newrace3"
	demog(42,0) = "newrace4"
	demog(43,0) = "newrace5"
	demog(44,0) = "newrace6"
	demog(45,0) = "newrace7"
	demog(46,0) = "newrace8"
	demog(47,0) = "newrace9"
	demog(48,0) = "newrace10"
	demog(49,0) = "newrace11"
	demog(50,0) = "newrace12"
	demog(51,0) = "newrace13"
	demog(52,0) = "newrace14"
	demog(53,0) = "newrace15"
	demog(54,0) = "newrace16"
	demog(55,0) = "newrace17"
	demog(56,0) = "newrace18"
	demog(57,0) = "newrace19"
	demog(58,0) = "newrace20"
	demog(59,0) = "newrace"
	
	if ID > 0 then ' existing record
		if eCode = "" then ' no error - first time to page - set fields from dbpage - set fields from db
			SQL = "SELECT contact.*, userInfo.*, demog.* FROM (instruments.demog INNER JOIN (instruments.contact INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID) ON demog.ID = contact.ID) WHERE (contact.ID = " & ID & ")"
			rsDB.Open SQL, instConn,0,1
			if rsDB.BOF and rsDB.EOF then ' no record found
				rsDB.Close ' determine error
				
				rsDB.Open "SELECT contact.ID, contact.lblVersion FROM instruments.contact WHERE ID=" & ID, instConn,0,1
				if rsDB.BOF and rsDB.EOF then' no record found 
					msgCode = 1 ' ID not found in contact table
					else
						msgCode = 5 ' No ID in all 3 tables
				end if
				
				rsDB.Close
				set rsDB = Nothing
				session("searchField") = "ID"
				session("searchText") = ID
				Response.Redirect( frameName & ".asp?msgCode=" & msgCode & "&search=hold")
			'	Response.Redirect( frameName & ".asp?msgCode=" & msgCode & "&search=hold")		
			end if
		
		'	contact table fields
			dateAdded = setDateV2(rsDB("dateAdded"))
			dateUpdated = rsDB("dateUpdated")
			activeRecord = CBool(rsDB("activeRecord"))
			personalPrivacy = rsDB("personalPrivacy")
			
			lblDate = setDateV2(rsDB("lblDate"))
			lblTime = rsDB("lblTime")
			firstName = rsDB("firstName")
			lastName = ReverseSQL(rsDB("lastName"))
			groupCode = rsDB("groupCode")
			lblVersion = rsDB("lblVersion")
			email = rsDB("email")
			asiLanguage = rsDB("asiLanguage") ' changed from text to code#
			fpSupervisor = rsDB("fpSupervisor")
			fpPrevSupervisor = rsDB("fpPrevSupervisor")
			fpPeer = rsDB("fpPeer")
			fpDirectRpt = rsDB("fpDirectRpt")
			fpClient = rsDB("fpClient")
				
		'	userInfo table fields
			phoneNum = rsDB("phoneNum")
			address = rsDB("address")
			address2 = rsDB("address2")
			city = rsDB("city")
			state = rsDB("state")
			zip = rsDB("zip")
			country = rsDB("country") ' countryCode 840=usa
			ipaddr = rsDB("UserIPAddress")
			pdfToken = rsDB("pdfToken")
			
			dateDeleted = rsDB("dateDeleted")
			deletedByAdminID = rsDB("deletedByAdminID")
			
			call getScores() '../ssi/display_style_scores.asp
			cMean = rsDB("cMean")
				
			'	demog table fields
			for c = 1 to 59
				demog(c,1) = rsDB(demog(c,0))
			next
			rsDB.close
			
			if isNull(demog(7,1)) then demog(7,1) = ""
			
			the45Scores = ""
			SQL = "SELECT inventory_values.* FROM instruments.inventory_values WHERE ID = " & ID
  			rsDB.Open SQL, instConn,0,1
  			if not rsDB.BOF and not rsDB.EOF then' record found
  				for c = 1 to 45
  					the45Scores = the45Scores & rsDB("q" & c)
  				next
  			'	Response.Write(the45Scores)
  			end if
  			rsDB.close
  			
		end if ' if eCode = ""
		
		pageInfo = "<img src='../images/system/icon_system_" & iconName & "_edit.gif' width='18' height='18'>&nbsp;<b>Editing " & pageSingle & " #" & ID
		pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & iconName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
		if not activeRecord then pageInfoDeleteHtml = ""
		
		fullName = firstName & " " & lastName
		if fullName = " " then fullName = "No Name on File"
		if not activeRecord then fullName = "<strike>" & fullName & "</strike>"
		
		overlayEntryHtml = "<a href=""javascript:setOverlayID(" & ID & ");"" class='linkMed'><img src='images/icon_overlay_graph.gif' height='18' border='0'>&nbsp;<b>Enter " & ID & " in Overlay field 1</b></a>"
		overlayEntryHtml = overlayEntryHtml & "&nbsp;&nbsp;<a href=""javascript:setOverlayID2(" & ID & ");"" class='linkMed'><img src='images/icon_overlay_graph.gif' height='18' border='0'>&nbsp;<b>Enter " & ID & " in Overlay field 2</b></a>"

		else ' ID = 0 : new record
			pageInfo = "<img src='../images/system/icon_system_" & iconName & "_new.gif' width='18' height='18'>&nbsp;<b>Adding a new " & pageSingle & "</b>"
			pageInfo = pageInfo & "<br><a href='../instruments/instrument.asp?lblVersion=XXlblVersionXX' class='linkMed'><img src='../images/system/icon_system_XXreplaceXX_new.gif' width='18' height='18' border='0'>&nbsp;Add a new " & pageSingle & " as a group user would</a>"
			if eCode = "" then ' set defaults
				lblDate = date() ' default date taken
				lblTime = Time() ' default time taken
				activeRecord = true
				personalPrivacy = false ' allow group leader access to personal contact info
				country = 840 ' usa
				lblVersion = Request.QueryString("lblVersion")
				asiLanguage = 840
				
			end if ' if eCode = ""
	end if ' ID > 0
	
'	if not isDate(dateAdded) then dateAdded = date()
	if not isDate(dateAdded) then dateAdded = "N/A"
	
'	session("menuIdNum") = ID ' set in inventory_display.asp frame set up page
	
	pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
'	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=yes&searchField=groupCode&searchText=" & groupCode & "' class='linkMed' target='main'>Exit Without Saving</a>"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='inventory.asp?search=yes&searchField=groupCode&searchText=" & groupCode & "' class='linkMed' target='main'>Exit Without Saving</a>"
	
	onLoad = "document.editForm.firstName.focus();"
	if eCode <> "" then ' error - retrieve entered fields
		eCodeInfo = Request.Form("eCodeInfo")
		dateAdded = Request.Form("dateAdded")
		dateUpdated = Request.Form("dateUpdated")
		activeRecord = Request.Form("activeRecord")
		personalPrivacy = Request.Form("personalPrivacy")
		lblVersion = Request.Form("lblVersion")
		groupCode = Request.Form("groupCode")
	
		lblDate = Request.Form("lblDate")
		lblTime = Request.Form("lblTime")
		firstName = Request.Form("firstName")
		lastName = Request.Form("lastName")
		address = Request.Form("address")
		address2 = Request.Form("address2")
		city = Request.Form("city")
		state = Request.Form("state")
		zip = Request.Form("zip")
		country = Request.Form("country") ' countryCode 840=usa
		phoneNum = Request.Form("phoneNum")
		email = Request.Form("email")
		asiLanguage = Request.Form("asiLanguage") ' changed from text to code#
		fpSupervisor = Request.Form("fpSupervisor")
		fpPrevSupervisor = Request.Form("fpPrevSupervisor")
		fpPeer = Request.Form("fpPeer")
		fpDirectRpt = Request.Form("fpDirectRpt")
		fpClient = Request.Form("fpClient")
		
		dateDeleted = Request.Form("dateDeleted")
		deletedByAdminID = Request.Form("deletedByAdminID")
		
		the45Scores = Request.Form("the45Scores")
		
		for c = 1 to 9
			scores(1,c) = Request.Form("style" & c)
		next
		cMean = Request.Form("cMean")

	'	demog table fields
		for c = 1 to 59
			demog(c,1) = Request.Form(demog(c,0))
		next
		
'		Validation error codes
		dim msgText(9) ' multiple message system : max of 9 codes allowed
		msgText(1) = "The group code you entered is not acceptable.<br>Please enter a valid group code from 1 to 9999."
		msgText(2) = "Please enter style score values between 1.0 and 7.0."
		msgText(3) = "Please enter a cumulative mean value between 1.0 and 7.0."
		msgText(4) = "Please enter a valid email address."
		msgText(5) = "Please enter 45 numeric values from 1 to 9 for the Inventory Values."
		msgText(6) = "Please enter a first name."
		msgText(7) = "Please enter a last name."
		
		select case (right(eCode,1))
			case 1
				onLoad = "document.editForm.groupCode.focus();"
			case 2
				onLoad = "document.editForm.style1.focus();"
			case 3
				onLoad = "document.editForm.cMean.focus();"
			case 4
				onLoad = "document.editForm.email.focus();"
			case 5
				onLoad = "document.editForm.the45Scores.focus();"
			case 6
				onLoad = "document.editForm.firstName.focus();"
			case 7
				onLoad = "document.editForm.lastName.focus();"								
		end select

	end if
	
	select case lblVersion
		case "13EM"
	'		lblType = "Individual 360 focus Inventory (13EM)"
			lblType = "Gender Specific 360&deg; ASI (13EM)"
			invImage = "../images/lbl_360.gif"
			lblVerField = "13EM : 360&deg; ASI"
			iconName = "evaluator"'"360"
			graphColor = application("graphColor360M")
		'	if demog(1,1) = "1" then graphColor = application("graphColor360M")
		'	if demog(1,1) = "2" then graphColor = application("graphColor360F")
			
		case "13AEM"
	'		lblType = "Individual 360 focus Inventory (13AEM)"
			lblType = "Gender Specific Aspirational 360&deg; ASI (13AEM)"
			invImage = "../images/lbl_A-ASI_360.png"
			lblVerField = "13AEM : Aspirational 360&deg; ASI"
			iconName = "evaluator"'"360"
			graphColor = application("graphColor360M")
		'	if demog(1,1) = "1" then graphColor = application("graphColor360M")
		'	if demog(1,1) = "2" then graphColor = application("graphColor360F")
			
		case "13EF"
			lblType = "Gender Specific 360&deg; ASI (13EF)"
			invImage = "../images/lbl_360.gif"
			lblVerField = "13EF : 360&deg; ASI"
			iconName = "evaluator"'"360"
			graphColor = application("graphColor360F")
		'	if demog(1,1) = "1" then graphColor = application("graphColor360M")
		'	if demog(1,1) = "2" then graphColor = application("graphColor360F")
			
		case "13AEF"
			lblType = "Gender Specific Aspirational 360&deg; ASI (13AEF)"
			invImage = "../images/lbl_A-ASI_360.png"
			lblVerField = "13AEF : Aspirational 360&deg; ASI"
			iconName = "evaluator"'"360"
			graphColor = application("graphColor360F")
		'	if demog(1,1) = "1" then graphColor = application("graphColor360M")
		'	if demog(1,1) = "2" then graphColor = application("graphColor360F")
			
		case "13O"
			lblType = "Organizational Inventory (13O)"
			invImage = "../images/lbl_oasi.gif"
			lblVerField = "13O : OASI"
			iconName = "oasi"
			graphColor = application("graphColorDefault")
			if demog(1,1) = "1" then graphColor = application("graphColorOasiM")
			if demog(1,1) = "2" then graphColor = application("graphColorOasiF")
			
		case "13AO"
			lblType = "Aspirational Organizational Inventory (13AO)"
			invImage = "../images/lbl_A-OASI.png"
			lblVerField = "13AO : Aspirational OASI"
			iconName = "oasi"
			graphColor = application("graphColorDefault")
			if demog(1,1) = "1" then graphColor = application("graphColorOasiM")
			if demog(1,1) = "2" then graphColor = application("graphColorOasiF")
			
		case "13AR"
			lblType = "Aspirational Individual Inventory (13AR)"
			invImage = "../images/lbl_A-ASI.png"
			lblVerField = "13AR : Aspirational ASI"
			iconName = "asi"
			graphColor = application("graphColorDefault")
			if demog(1,1) = "1" then graphColor = application("graphColorAsiM")
			if demog(1,1) = "2" then graphColor = application("graphColorAsiF")
			
		case else ' 13R
			lblVersion = "13R"
			lblType = "Individual Inventory (13R)"
			invImage = "../images/lbl_asi.gif"
			lblVerField = "13R : ASI"
			iconName = "asi"
			graphColor = application("graphColorDefault")
			if demog(1,1) = "1" then graphColor = application("graphColorAsiM")
			if demog(1,1) = "2" then graphColor = application("graphColorAsiF")
	end select
	
	If ID > 0 then
		fullName = firstName & " " & lastName
		if fullName = " " then fullName = "No Name on File"
		if not activeRecord then fullName = "<strike>" & fullName & "</strike>"
			
		pageInfo = pageInfo & ", " & fullName & ", "
		select case demog(1,1)
			case 1
				pageInfo = pageInfo & "M"
			case 2
				pageInfo = pageInfo & "F"
		end select
		pageInfo = pageInfo & demog(2,1)' age
		pageInfo = pageInfo & ":&nbsp;<a href='groups_display.asp?groupCode=" & groupCode & "' class='linkMed' target='main'>Group " & groupCode & "</a>"
	end if
		
	pageInfo = replace(pageInfo,"XXreplaceXX",iconName)
	pageInfo = replace(pageInfo,pageSingle,lblType)
	pageInfo = replace(pageInfo,"XXlblVersionXX",lblVersion)
	pageInfoDeleteHtml = replace(pageInfoDeleteHtml,"XXreplaceXX",iconName)
	
	emailLink = "Email"
	if not isNull(email) and email <> "" then emailLink = "<a href='mailto:" & email & "' class='formFieldLink'>Email</a>"

	groupCodeLink = "Group code"
	if not isNull(groupCode) and isNumeric(groupCode) and groupCode > "0" then groupCodeLink = "<a href='groups_display.asp?groupCode=" & groupCode & "' class='formFieldLink' target='main'>Group code</a>"
	
	'test if any new race fields checked, otherwise assume old race fields only
	dim tstnewrace
	tstnewrace=0
	for c = 39 to 58
		if demog(c,1) = "" then demog(c,1) = False
		if demog(c,1) then
			tstnewrace=1
			Exit For
		end if
	next

%>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<!DOCTYPE html>
<html lang="en">
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--

	function setOverlayID (subID) {
		parent.parent.nav.document.overlayRecords.overlayRecord1.value=subID;
	    return;
		}// setOverlayID
		
	function setOverlayID2 (subID) {
		parent.parent.nav.document.overlayRecords.overlayRecord2.value=subID;
	    return;
		}// setOverlayID2
		
	var socWindow // Do not replace with openPopupWindow() - This routine is custom for section 3
	function socOpen () {
		var midLevel = document.editForm.level_within_work[2].checked;
		var upperLevel = document.editForm.level_within_work[0].checked;
		var govWorker = document.editForm.employer_type[0].checked;
		
		if (!socWindow || socWindow.closed) {
			socWindow=window.open('../instruments/lookup_soc.asp?midLevel=' + midLevel + '&upperLevel=' + upperLevel + '&govWorker=' + govWorker,'lookup_soc','scrollbars,height=400,width=620')
			if (!socWindow.opener) {
				socWindow.opener = window;
				}
			} else {
				socWindow.focus();
				}
		}
		
	var naicsWindow // Do not replace with openPopupWindow() - This routine is custom for section 3
	function naicsOpen () {
		var govWorker = document.editForm.employer_type[0].checked;
		
		if (!naicsWindow || naicsWindow.closed) {
			naicsWindow=window.open('../instruments/lookup_naics.asp?govWorker=' + govWorker,'lookup_naics','scrollbars,height=400,width=620')
			if (!naicsWindow.opener) {
				naicsWindow.opener = window;
				}
			} else {
				naicsWindow.focus();
				}
		}

	function send () {
		if (validate()) { 
			if (window.confirm ("This will update this record in the database with any changes you have made.  Do you want to proceed?")) {
				convertNewtoOldEthnicity();
				document.editForm.submit();  // Submit form
				}
			}
	    return;
	}// send

	function convertNewtoOldEthnicity() {
		//look a new ethnicity codes and
		//if one selection 1-18, newrace = 1-18; race = coverted newrace
		//if one selection and 19, newrace = 97; race = 9
		//if more than one selection, newrace = 98; race = 98
		//if no selections, newrace = 99; race = 99
		form = document.editForm;
		var raceChoices=0;
		var raceSel=0;
		var i;
		//get choices
		for (i=1;i<20;i++) {
			eval('if (form.newrace'+i+' && form.newrace'+i+'.checked) {if (form.newrace'+i+'.checked==true) { raceChoices++; raceSel='+i+'; }}');
		}
		if (raceChoices > 0 ) {
			//convert choices for old and new race/ethnicity
			if (form.newrace20.checked==true || raceChoices==0) {//no entry
				form.newrace.value = 99;
				form.race.value = 99;
				form.newrace20.checked=true;
			} else if (raceChoices>1) {//multiple
				form.newrace.value = 98;
				form.race.value = 98;
			} else if (form.newrace19.checked==true) {//other only
				form.newrace.value = 97;
				form.race.value = 9;
			} else {//individual selection conversion
				form.newrace.value = raceSel;
				if (raceSel==3) {
					form.race.value=1;
					form.race1.value=1;
				} else if (raceSel==2) {
					form.race.value=3;
					form.race3.value=1;
				} else if (raceSel >= 8 && raceSel <= 18) {
					form.race.value=4;
					form.race4.value=1;
				} else if (raceSel >= 4 && raceSel <= 7) {
					form.race.value=5;
					form.race5.value=1;
				} else {
					form.race.value=6;
					form.race6.value=1;
				}
			}
		}
		//alert("i="+i+"\nnewrace="+form.newrace.value+"\nrace="+form.race.value+""+"\nrace sel="+raceSel+"\nrace choices="+raceChoices+"\nrace6="+form.race6.value);
	}
		
	function clear() {  // reset form but confirm first
		if (window.confirm ("This will reset all the data to its original values.  Do you want to proceed?")) {
			document.editForm.reset();  //reset the form
			document.editForm.sex[0].focus();
			return;
			}
		}

	function setScores() {
		var form = document.editForm;
		var theField = form.the45Scores;
		var c;
		var x;
		if (theField.value.length != 45 ) {
			alert("45 scores are required for this field. There are " + theField.value.length + " now.");
			theField.focus();
			theField.select();
			return;
			}
		for ( c = 0 ; c < 45 ; c++ ) {
			x = theField.value.charAt( c );
			if ( x < "1" || x > "7" ) {
				alert("Only values between 1 and 7 are acceptable");
				theField.focus();
				theField.select();
				return;
				}
			}
		
//		calculate nine scores
		if (window.confirm ("This will calculate the nine style scores from the 45 questions.  Do you want to proceed?")) {
			var fieldVal = "x" + theField.value// add 'x' so index matches ( 1 - 45 )
			form.style1.value = parseFloat((parseInt(fieldVal.charAt(1)) + parseInt(fieldVal.charAt(8)) + parseInt(fieldVal.charAt(17)) + parseInt(fieldVal.charAt(33)) + parseInt(fieldVal.charAt(43))) / 5.0 )
			form.style2.value = parseFloat((parseInt(fieldVal.charAt(4)) + parseInt(fieldVal.charAt(11)) + parseInt(fieldVal.charAt(14)) + parseInt(fieldVal.charAt(22)) + parseInt(fieldVal.charAt(37))) / 5.0 )
			form.style3.value = parseFloat((parseInt(fieldVal.charAt(7)) + parseInt(fieldVal.charAt(10)) + parseInt(fieldVal.charAt(21)) + parseInt(fieldVal.charAt(28)) + parseInt(fieldVal.charAt(38))) / 5.0 )
			form.style4.value = parseFloat((parseInt(fieldVal.charAt(6)) + parseInt(fieldVal.charAt(13)) + parseInt(fieldVal.charAt(27)) + parseInt(fieldVal.charAt(30)) + parseInt(fieldVal.charAt(39))) / 5.0 )
			form.style5.value = parseFloat((parseInt(fieldVal.charAt(2)) + parseInt(fieldVal.charAt(20)) + parseInt(fieldVal.charAt(26)) + parseInt(fieldVal.charAt(35)) + parseInt(fieldVal.charAt(40))) / 5.0 )
			form.style6.value = parseFloat((parseInt(fieldVal.charAt(5)) + parseInt(fieldVal.charAt(18)) + parseInt(fieldVal.charAt(25)) + parseInt(fieldVal.charAt(31)) + parseInt(fieldVal.charAt(44))) / 5.0 )
			form.style7.value = parseFloat((parseInt(fieldVal.charAt(9)) + parseInt(fieldVal.charAt(15)) + parseInt(fieldVal.charAt(24)) + parseInt(fieldVal.charAt(36)) + parseInt(fieldVal.charAt(45))) / 5.0 )
			form.style8.value = parseFloat((parseInt(fieldVal.charAt(3)) + parseInt(fieldVal.charAt(16)) + parseInt(fieldVal.charAt(23)) + parseInt(fieldVal.charAt(34)) + parseInt(fieldVal.charAt(41))) / 5.0 )
			form.style9.value = parseFloat((parseInt(fieldVal.charAt(12)) + parseInt(fieldVal.charAt(19)) + parseInt(fieldVal.charAt(29)) + parseInt(fieldVal.charAt(32)) + parseInt(fieldVal.charAt(42))) / 5.0 )
			form.newScores.value = "true"
			
			var cMean = (parseFloat(form.style1.value) + parseFloat(form.style2.value) + parseFloat(form.style3.value) + parseFloat(form.style4.value) + parseFloat(form.style5.value) + parseFloat(form.style6.value) + parseFloat(form.style7.value) + parseFloat(form.style8.value) + parseFloat(form.style9.value)) / 9;
			cMean = cMean.toString()
			form.cMean.value = parseFloat(cMean.substr(0,3))
			
			return;
			}	else {
				return; // do not calculate
				}
		}	// setscores()	
	
	function neverWorked () {
		var form = document.editForm
		form.part_time.value = "0"
		form.full_time.value = "0"
		form.employed_full_time[1].checked = true
		form.employed_part_time[1].checked = true
		form.unemployed[0].checked = true
		form.level_within_work[5].checked = true
		form.other_level.value = "Never worked"
		form.years_at_present.value = "0"
		form.current_job_title.value = "Never worked"
		form.employer_type[6].checked = true
		form.other_employer.value = "Never worked"
		form.employers_field_text.value = "Never worked"
		}
	
	function hasWorked () {
		var form = document.editForm
		form.part_time.value = ""
		form.full_time.value = ""
		form.employed_full_time[1].checked = false
		form.employed_part_time[1].checked = false
		form.unemployed[0].checked = false
		form.level_within_work[5].checked = false
		form.other_level.value = ""
		form.years_at_present.value = ""
		form.current_job_title.value = ""
		form.employer_type[6].checked = false
		form.other_employer.value = ""
		form.employers_field_text.value = ""
		}
	
	function validate() {
		var form = document.editForm;

	//	Group code
		var groupVal = 0;
		groupVal = form.groupCode.value;
		if ( groupVal < "1" || groupVal > "9999" ) {
			alert ("Please enter a valid Group code (0001 - 9999)");
			form.groupCode.focus();
			form.groupCode.select();
			return false;
			}

	//	first name
		var firstName = 0;
		firstName = form.firstName.value;
		if ( firstName == "" ) {
			alert ("Please enter a first name");
			form.firstName.focus();
			form.firstName.select();
			return false;
			}

	//	last name
		var lastName = 0;
		lastName = form.lastName.value;
		if ( lastName == "" ) {
			alert ("Please enter a last name");
			form.lastName.focus();
			form.lastName.select();
			return false;
			}

	//	nine style scores
		var styleVal = 0;
		for ( var c = 1 ; c < 10 ; c++ ) {
			styleVal = form["style" + c].value;
				
			if ( styleVal > 7 ) {
				alert ("Please enter a value less than 7.0");
				form["style" + c].focus();
				form["style" + c].select();
				return false;
				}
				
			if ( styleVal < 1 ) {
				alert ("Please enter a value greater than 1.0");
				form["style" + c].focus();
				form["style" + c].select();
				return false;
				}
				
			if ( styleVal < "1.0" || styleVal > "7.0" ) {
				alert ("Please enter a value between 1.0 and 7.0");
				form["style" + c].focus();
				form["style" + c].select();
				return false;
				}
			}// for

		//check new race selections
		var raceChoices=0;
		for (i=1; i<20; i++) {
			eval('if (form.newrace'+i+' && form.newrace'+i+'.checked) {if (form.newrace'+i+'.checked==true) { raceChoices++; }}');
		}// for
		if (form.newrace20 && raceChoices>0 && form.newrace20.checked==true) {
			alert("You cannot decline to provide race/ethnicity\ninformation and also choose a race/ethnicity");
			return false;
		}

		return true;
	}// validate
	
	function selfEmployedSOC() {
		document.editForm.current_occupation_text.value = 'Self employed';
		document.editForm.current_occupation.value = '1210';
		}
		
	function deleteRecord() {
		if (confirm("You are about to delete this <%=pageSingle%> and the action is permanent. Do you wish to proceed?")) {
			document.deleteForm.submit();
			}
		}// deleteRecord()		
//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; width: 60px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatScores { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; width: 30px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatLong { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; width: 260px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormat45Scores { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 18px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 18px; width: 120px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 80px; width: 360px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.chkBoxTextFormat {font-size: 11px;}
</style>

</head>

<body onLoad="<%=onLoad%>" bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='<%=tableWidth-235%>' colspan='<%=colSpan-1%>'><img src='../images/spacer.gif' width='<%=tableWidth-235%>' height='1'></td>
	<td width='235'><img src='../images/spacer.gif' width='235' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=lblType%>:</td>
    <td class='tableStyle2aDiv' align='right'><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfo%><br><%=pageInfoDeleteHtml%><%=pageInfoExitHtml%><br><%=overlayEntryHtml%><br>&nbsp;</td>
  </tr>

<form method="post" action="<%=frameName%>_update.asp?ID=<%=ID%>" ID="editForm" name="editForm">
<input type='hidden' name='dateAdded' value='<%=dateAdded%>'>
<input type='hidden' name='dateUpdated' value='<%=dateUpdated%>'>
<input type='hidden' name='activeRecord' value='<%=activeRecord%>'>
<input type='hidden' name='lblVersion' value='<%=lblVersion%>'>
<input type='hidden' name='lblTime' value='<%=lblTime%>'>
<input type='hidden' name='asiLanguage' value='<%=asiLanguage%>'>
<input type='hidden' name='pdfToken' value='<%=pdfToken%>'>

<%
	call displayValidationMsg(eCode,false) ' false = multiMessage: ../ssi/functions_extras.asp
%>
  <tr>
    <td colspan="<%=colSpan%>">
<%
	if ID > 0 then
		if asiLanguage <> "840" then
			Response.Write( "<font color='#996600'>Submitted in " & getCountryName(asiLanguage) & "</font><br>")
		end if
		
		Response.Write("Inventory added to the database on " & dateAdded & ", " & formatDateTime(lblTime,vblongTime) & " and last updated " & dateUpdated)

		if not activeRecord then
			dateDeletedText = dateDeleted
			if not isDate(dateDeleted) then dateDeletedText = "<i>Date Unknown</i>"
			
			deletedByAdminIDText = getAdminName(deletedByAdminID) ' ../functions_extras
			
			Response.Write("<br>This Inventory was <b>De-Activated</b> on " & dateDeletedText & " by " & deletedByAdminIDText )
			Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""javascript:document.editForm.activeRecord.value='true';document.editForm.submit();"" class='linkMed'>Re-Activate</a>" )
		end if
	end if
%>
	</td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="formField" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td width="<%=tableWidth-550%>"><img src='../images/spacer.gif' width="<%=tableWidth-550%>" height="1"></td>
    <td width="200"><img src='../images/spacer.gif' width="200" height="1"></td>
    <td width="350"><img src='../images/spacer.gif' width="350" height="1"></td>
  </tr>
  <tr>
	<td height="22" colspan="2" align="right">&nbsp;IP Address:&nbsp;</td>
	<td><%=ipaddr%></td>
  </tr>
  <tr>
	<td height="22" colspan="3">&nbsp;</td>
  </tr>

  <tr>
	<td height="22">&nbsp;L-BL version:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><%=lblVerField%></td>
  </tr>
  <tr>
    <td height="22">&nbsp;Date taken:&nbsp;</td>
    <td><input type="text" class='editFormTextFormatShort' name="lblDate" size="10" tabindex="1" value="<%=lblDate%>"></td>
    <td rowspan="13" align="center" valign="top">
<%
	if ID > 0 then
		Response.Write("<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "'>")
	'  	if session("onWeb") then
		if PGRAPH=99 then
			graphImgTag = createPolarGraphImgTag(graphColor,graphColor,brushStyle,"medium","t")
			response.write graphImgTag
			imagePath = createPolarGraphImgTag(graphColor,graphColor,brushStyle,"large","")
			newGraphURL=imagePath
			graphName="Graph Image"
			'newGraphURL = http://assess.connectiveleadership.com/_stage/results/graphs/asi_g_imih.gif
			'imagePath=D:\inetpub\ConnectiveLeadership\_stage\results\graphs\asi_g_imih.gif
			'graphName=asi_g_imih.gif	
		else
			set Image = Server.CreateObject("AspImage.Image") ' Set Image here, not in function because the AspImage object can only be created once
			graphName = createGraph(graphColor,graphColor,brushStyle,"medium") ' ssi/graph.asp, draws and saves graph then returns the graph name
			set Image = nothing
			
			imageUrl = "../" ' local web
			if session("onWeb") then imageUrl = "https://" & application("domainName") & "/"
			URLArray = Split(Request.ServerVariables("URL"), "/")
			if URLArray(1) = "_stage" then imageUrl = imageUrl & URLArray(1) & "/"
			newGraphUrl = imageUrl & "results/graphs/" & graphName
			Response.Write ("<img src='" & newGraphUrl & "' border='0'>")
		end if
	
	 ' 		else
	 ' 			Response.Write("<img src='../images/graph_mini.gif' width='344' height='280' border='0'>")
	 ' 	end if
	'	Response.Write("</a>")
	else ' New record
		Response.Write("<img src='../images/spacer.gif' width='10' height='60'><br><img src='" & invImage & "' border='0' width='211' height='156'>")  	
	end if ' ID <> 0	%></a>
	</td>
  </tr>
  <tr>
	<td height="22">&nbsp;First name:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="firstName" size="20" tabindex="1" value="<%=firstName%>"></td>
  </tr>
  <tr>
	<td height="22">&nbsp;Last name:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="lastName" size="20" tabindex="2" value="<%=lastName%>"></td>
  </tr>
<%
'	if session("adminAccess") then
%>	
	  <tr>
		<td height="22">&nbsp;<%=groupCodeLink%>:<font class="formFieldReq">*</font></td>
		<td><input type="text" class='editFormTextFormatShort' name="groupCode" size="4" maxlength='4' tabindex="3" value="<%=groupCode%>">&nbsp;</td>
	  </tr>
<%'		else	%>
<!--			<tr>
			  <td height="22">&nbsp;Group code:&nbsp;<font class="formFieldReq">*</font></td>
			  <td><input type="hidden" name="groupCode" value="<%=groupCode%>"><%=groupCode%></td>
			</tr>-->
<%
'	end if
%>
  <tr>
	<td height="22">&nbsp;Address:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="address" size="20" tabindex="5" value="<%=address%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;Address2:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="address2" size="20" tabindex="6" value="<%=address2%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;City:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="city" size="20" tabindex="7" value="<%=city%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;State:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="state" size="20" tabindex="8" value="<%=state%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;Zip code:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="zip" size="20" tabindex="9" value="<%=zip%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;Country:&nbsp;</td>
	<td><%call showCountries("country",country)%></td>
  </tr>
  <tr>
	<td height="22">&nbsp;<%=emailLink%>:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="email" size="20" tabindex="11" value="<%=email%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;Phone #:&nbsp;</td>
	<td><input type="text" class='editFormTextFormat' name="phoneNum" size="20" tabindex="12" value="<%=phoneNum%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22">&nbsp;Private info:&nbsp;</td>
	<td><input type="checkbox" value='true' name="personalPrivacy" <%if personalPrivacy then Response.Write(" checked")%>>&nbsp;Yes, keep personal contact info hidden from Group Leaders</td>
  </tr>
</table>
</center></div> 
  
<div align="center"><center>
<table class="formField" border="0" cellpadding="0" cellspacing="0" width="500">
  <tr>
    <td colspan="3" align="center">&nbsp;<br>L-BL scores:&nbsp;<input type="text" class='editFormTextFormat45Scores' name="the45Scores" size="45" maxlength="45" value="<%=the45Scores%>"><br>
    <img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:setScores();" class="linkMed">Calculate the nine style scores</a>&nbsp;<img src="../images/nav_dot.gif" width="10" height="18"><br>&nbsp;</td>
  	<input type="hidden" name="newScores" value="false">
  </tr>
  <tr>
	<td height="22" align="right"><font class="formFieldReq">*</font>&nbsp;Intrinsic:&nbsp;<input type="text" class='editFormTextFormatScores' name="style1" size="4" tabindex="13" value="<%=scores(1,1)%>">&nbsp;</td>
	<td align="right"><font class="formFieldReq">*</font>&nbsp;Personal:&nbsp;<input type="text" class='editFormTextFormatScores' name="style4" size="4" tabindex="16" value="<%=scores(1,4)%>">&nbsp;</td>
	<td align="right"><font class="formFieldReq">*</font>&nbsp;Collaborative:&nbsp;<input type="text" class='editFormTextFormatScores' name="style7" size="4" tabindex="19" value="<%=scores(1,7)%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22" align="right"><font class="formFieldReq">*</font>&nbsp;Competitive:&nbsp;<input type="text" class='editFormTextFormatScores' name="style2" size="4" tabindex="14" value="<%=scores(1,2)%>">&nbsp;</td>
	<td align="right"><font class="formFieldReq">*</font>&nbsp;Social:&nbsp;<input type="text" class='editFormTextFormatScores' name="style5" size="4" tabindex="17" value="<%=scores(1,5)%>">&nbsp;</td>
	<td align="right"><font class="formFieldReq">*</font>&nbsp;Contributory:&nbsp;<input type="text" class='editFormTextFormatScores' name="style8" size="4" tabindex="20" value="<%=scores(1,8)%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22" align="right"><font class="formFieldReq">*</font>&nbsp;Power:&nbsp;<input type="text" class='editFormTextFormatScores' name="style3" size="4" tabindex="15" value="<%=scores(1,3)%>">&nbsp;</td>
	<td align="right"><font class="formFieldReq">*</font>&nbsp;Entrusting:&nbsp;<input type="text" class='editFormTextFormatScores' name="style6" size="4" tabindex="18" value="<%=scores(1,6)%>">&nbsp;</td>
	<td align="right"><font class="formFieldReq">*</font>&nbsp;Vicarious:&nbsp;<input type="text" class='editFormTextFormatScores' name="style9" size="4" tabindex="21" value="<%=scores(1,9)%>">&nbsp;</td>
  </tr>
  <tr>
	<td height="22" align="right" colspan="2">&nbsp;<br><font class="formFieldReq">*</font>&nbsp;Cumulative Mean:&nbsp;<input type="text" class='editFormTextFormatScores' name="cMean" value="<%=cMean%>" size="4">&nbsp;</td>
	<td></td>
  </tr>
</table>
</center></div> 
  
<div align="center"><center>
<table class="formField" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
    <td class='tableStyle2aDiv' colspan='<%=colSpan%>' align='center'>&nbsp;</td>
  </tr>
  <tr class='heading1'>
    <td colspan='<%=colSpan-1%>' height='26'><font class='fontHeading'><%=pageInfoExitHtml%></font></td>
    <td align='right'><%=pageInfoSaveHtml%></td>
  </tr>
</table>
</center></div>

<%
	select case demog(1,1)' sex
		case "1"
			q1m=" checked"
		case "2"
			q1f=" checked"
		'added for nonbinary 01222020
		case "3"
			q1n=" checked"
	end select

	for dg = 33 to 59
		if demog(dg,1) = "" then demog(dg,1) = False
	next
	
	if demog(33,1) then q4a = " checked" ' new race fields
	if demog(34,1) then q4b = " checked"
	if demog(35,1) then q4c = " checked"
	if demog(36,1) then q4d = " checked"
	if demog(37,1) then q4e = " checked"
	if demog(38,1) then q4f = " checked"

	'do conversions from old to new if necessary
	if demog(59,1) >= 1 and demog(59,1) <= 99 then
		'have data
	else
		for i=33 to 38
			if demog(i,1) or demog(i,1) = 1 or demog(i,1) = -1 then
				select case i
					case 33	'1
						demog(41,1)=true	'3
						'response.write("<br><b><font color='red'>" & "converted 1 to 3" & "</font></b>")
					case 34	'2
						demog(41,1)=true	'3
						'response.write("<br><b><font color='red'>" & "converted 2 to 3" & "</font></b>")
					case 35	'3
						demog(40,1)=true	'2
						'response.write("<br><b><font color='red'>" & "converted 3 to 2" & "</font></b>")
					case 36	'4
						demog(52,1)=true	'14
						'response.write("<br><b><font color='red'>" & "converted 4 to 14" & "</font></b>")
					case 37	'5
						demog(45,1)=true	'7
						'response.write("<br><b><font color='red'>" & "converted 5 to 7" & "</font></b>")
					case 38	'6
						demog(39,1)=true	'1
						'response.write("<br><b><font color='red'>" & "converted 6 to 1" & "</font></b>")
				end select
				'response.write("<br><b><font color='red'>" & "converted " & i & "</font></b>")
			end if
		next
	end if
	
	' set new ethnicity fields
	dim q4(20)
	dim newFieldsChecked
	newFieldsChecked = 0
	for i=39 to 58
		if demog(i,1) then
			q4(i-38) = " checked"
			newFieldsChecked=newFieldsChecked+1
		end if
	next
	
	'do checks for data based on old data conversions
	if demog(59,1)=null or demog(59,1)="" or demog(59,1)=0 then
		if newFieldsChecked=0 then
			demog(59,1)=99
			demog(58,1)=true
			q4(58-38) = " checked"
		elseif newFieldsChecked > 1 then
			demog(59,1)=98
		else	'1 field checked
			if demog(57,1) then
				demog(59,1)=97
			end if
		end if
	end if
	
	'for i=33 to 59
	'	response.write("<br>i=" & i & ", " & demog(i,0) & ", value=" & demog(i,1))
	'next
	
	select case demog(5,1)' marital status
		case "1"
			q5a=" selected"
		case "2"
			q5b=" selected"
		case "3"
			q5c=" selected"
		case "4"
			q5d=" selected"
		case "5"
			q5e=" selected"
		case "6"
			q5f=" selected"		
	end select

	select case demog(6,1)' children
		case null
			q6x=" selected"
		case "0"
			q6a=" selected"
		case "1"
			q6b=" selected"
		case "2"
			q6c=" selected"
		case "3"
			q6d=" selected"
		case "4"
			q6e=" selected"
		case "5"
			q6f=" selected"		
	end select
	
	select case demog(8,1)' highest degree
		case "1"
			q8a=" checked"
		case "2"
			q8b=" checked"
		case "3"
			q8c=" checked"
		case "4"
			q8d=" checked"
		case "5"
			q8e=" checked"
		case "6"
			q8f=" checked"
		case "7"
			q8g=" checked"
	end select
	
	select case demog(11,1)' student status
		case "1"
			q10a=" selected"
		case "2"
			q10b=" selected"
		case "3"
			q10c=" selected"
	end select
	
	select case demog(12,1)' work history
		case "1"
			q12n=" checked"
		case "2"
			q12y=" checked"
	end select
	
	select case demog(15,1)' occupational - full
		case "1"
			q12_15n=" checked"
		case "2"
			q12_15y=" checked"
	end select
	
	select case demog(17,1)' occupational - part
		case "1"
			q12_17n=" checked"
		case "2"
			q12_17y=" checked"
	end select
	
	select case demog(19,1)' occupational - unemployed
		case "1"
			q12_19n=" checked"
		case "2"
			q12_19y=" checked"
	end select
	
	select case demog(16,1)' occupational - retired
		case "1"
			q12_16n=" checked"
		case "2"
			q12_16y=" checked"
	end select
	
	select case demog(18,1)' occupational - home part
		case "1"
			q12_18n=" checked"
		case "2"
			q12_18y=" checked"
	end select
	
	select case demog(20,1)' occupational - home full
		case "1"
			q12_20n=" checked"
		case "2"
			q12_20y=" checked"
	end select
	
	select case demog(21,1)' occupational - volunteer
		case "1"
			q12_21n=" checked"
		case "2"
			q12_21y=" checked"
	end select
	
	select case demog(22,1)' level in work
		case "1"
			q13a=" checked"
		case "2"
			q13b=" checked"
		case "3"
			q13c=" checked"
		case "4"
			q13d=" checked"
		case "7"
			q13g=" checked"
		case "8"
			q13h=" checked"
		case "9"
			q13i=" checked"
	end select
	
	select case demog(27,1)' type of employer
		case "1"
			q17a=" checked"
		case "2"
			q17b=" checked"
		case "3"
			q17c=" checked"
		case "4"
			q17d=" checked"
		case "5"
			q17e=" checked"
		case "6"
			q17f=" checked"
		case "7"
			q17g=" checked"	
	end select
	
	colSpan = 4
%>

<!-- Demographics data for ASI  -->

<div align="center"><center>
<table cellspacing="0" class="formField" cellpadding="0" width="640" border="0">
  <tr>
	<td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
	<td width='22'><img src='../images/spacer.gif' width='22' height='1'></td>
	<td width="210"><img src='../images/spacer.gif' width="210" height="1"></td>
	<td width='22'><img src='../images/spacer.gif' width='22' height='1'></td>
	<td width="210"><img src='../images/spacer.gif' width="210" height="1"></td>
	<td width="156"><img src='../images/spacer.gif' width="156" height="1"></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan%>'>&nbsp;<br>&nbsp;<br>Demographic Data:</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;<%if ID > 0 then Response.write("<br>" & pageInfo & "<br>&nbsp;")%></td>
  </tr>
	<tr>
      <td colspan="5"><strong><font color="#0000ff">1.</font> Sex:&nbsp;</strong>&nbsp;&nbsp; 
        <input type="radio" name="sex" value="1" onClick="document.editForm.age.focus();" <%=q1m%>>Male &nbsp;&nbsp;&nbsp;&nbsp; 
        <input type="radio" name="sex" value="2" onClick="document.editForm.age.focus();" <%=q1f%>>Female &nbsp;&nbsp;&nbsp;&nbsp; 
		<!-- add nonbinary 01222020 -->
        <input type="radio" name="sex" value="3" onClick="document.editForm.age.focus();" <%=q1n%>>Non-binary
      <p><strong><font color="#0000ff">2.</font> Age:&nbsp;&nbsp; 
            </strong><input type="text" name="age" class='editFormTextFormatScores' size="2" maxlength="2" value="<%=demog(2,1)%>"></p>
      <p><strong><font color="#0000ff">3.</font> Citizenship:&nbsp;</strong>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
            <%call showCountries("citizenship",demog(3,1))%>
      </p></td>
	<td></td>
  </tr>
  <tr>
	<td colspan="5" height="34" valign="bottom"><p><strong><font color="#0000ff">4.&nbsp;</font>Race / Ethnicity</strong></td>
  </tr>
  <%if tstnewrace=0 then 'old race fields%>
    <tr>
	<td height="30">&nbsp;</td>
	<td><input type="checkbox" name="race1" <%=q4a%>></td><td class="chkBoxTextFormat">American Indian</td>
	<td><input type="checkbox" name="race2" <%=q4b%>></td><td class="chkBoxTextFormat">Alaskan Native</td>
  </tr>
  <tr>
	<td height="30"></td>
	<td><input type="checkbox" name="race3" <%=q4c%>></td><td class="chkBoxTextFormat">Black, not of Hispanic origin</td>
    <td><input type="checkbox" name="race4" <%=q4d%>></td><td class="chkBoxTextFormat">Asian or Pacific Islander</td>
  </tr>
  <tr>
	<td height="30"></td>
	<td><input type="checkbox" name="race5" <%=q4e%>></td><td class="chkBoxTextFormat">Hispanic / Spanish</td>
    <td><input type="checkbox" name="race6" <%=q4f%>></td><td class="chkBoxTextFormat">White, not of Hispanic origin</td>
  </tr>
  <tr><td colspan="5"><small>* This inventory was taken with original ethnicity/race fields.</small></td></tr>
  <tr><td colspan="5" height="20">&nbsp;</td></tr>
  <%for i=1 to 20%>
	  <input type="hidden" name="newrace<%=i%>" value="0">
  <%next%>
<%else 'new race fields%>
  <tr>
	<td height='30'>&nbsp;</td>
	<td><input type='checkbox' name='newrace1'<%=q4(1)%>></td><td class="chkBoxTextFormat">White</td><!-- 6 -->
	<td><input type='checkbox' name='newrace2'<%=q4(2)%>></td><td class="chkBoxTextFormat">Black or African American</td><!-- 3 -->
  </tr>
  <tr>
	<td height='30'>&nbsp;</td>
	<td><input type='checkbox' name='newrace3'<%=q4(3)%>></td><td class="chkBoxTextFormat">American Indian or Alaskan Native</td><!-- 1, 2 -->
    <td><input type='checkbox' name='newrace4'<%=q4(4)%>></td><td class="chkBoxTextFormat">Mexican, Mexican American, or Chicano</td><!-- 5 -->
  </tr>
  <tr>
	<td height='30'>&nbsp;</td>
	<td><input type='checkbox' name='newrace5'<%=q4(5)%>></td><td class="chkBoxTextFormat">Puerto Rican</td><!-- 5 -->
    <td><input type='checkbox' name='newrace6'<%=q4(6)%>></td><td class="chkBoxTextFormat">Cuban</td><!-- 5 -->
  </tr>
  <tr>
	<td height='30'>&nbsp;</td>
	<td><input type='checkbox' name='newrace7'<%=q4(7)%>></td><td class="chkBoxTextFormat">Other Hispanic, Latino, or Spanish origin</td><!-- 5 -->
    <td><input type='checkbox' name='newrace8'<%=q4(8)%>></td><td class="chkBoxTextFormat">Asian Indian</td><!-- 4 -->
  </tr>
  <tr>
	<td height='30'>&nbsp;</td>
    <td><input type='checkbox' name='newrace9'<%=q4(9)%>></td><td class="chkBoxTextFormat">Chinese</td><!-- 4 -->
    <td><input type='checkbox' name='newrace10'<%=q4(10)%>></td><td class="chkBoxTextFormat">Filipino</td><!-- 4 -->
  </tr>
  <tr>
	<td height='30'>&nbsp;</td>
    <td><input type='checkbox' name='newrace11'<%=q4(11)%>></td><td class="chkBoxTextFormat">Japanese</td><!-- 4 -->
    <td><input type='checkbox' name='newrace12'<%=q4(12)%>></td><td class="chkBoxTextFormat">Korean</td><!-- 4 -->
  </tr>
  <tr>
	<td height='30'>&nbsp;</td>
    <td><input type='checkbox' name='newrace13'<%=q4(13)%>></td><td class="chkBoxTextFormat">Vietnamese</td><!-- 4 -->
    <td><input type='checkbox' name='newrace14'<%=q4(14)%>></td><td class="chkBoxTextFormat">Other Asian</td><!-- 4 -->
  </tr>
  <tr>
	<td height='30'>&nbsp;</td>
    <td><input type='checkbox' name='newrace15'<%=q4(15)%>></td><td class="chkBoxTextFormat">Native Hawaiian</td><!-- 4 -->
    <td><input type='checkbox' name='newrace16'<%=q4(16)%>></td><td class="chkBoxTextFormat">Guamanian or Chamorro</td><!-- 4 -->
  </tr>
  <tr>
	<td height='30'>&nbsp;</td>
    <td><input type='checkbox' name='newrace17'<%=q4(17)%>></td><td class="chkBoxTextFormat">Samoan</td><!-- 4 -->
    <td><input type='checkbox' name='newrace18'<%=q4(18)%>></td><td class="chkBoxTextFormat">Other Pacific Islander</td><!-- 4 -->
  </tr>
  <tr>
	<td height='30'>&nbsp;</td>
    <td><input type='checkbox' name='newrace19'<%=q4(19)%>></td><td class="chkBoxTextFormat">Some other race</td><!--97-->
    <td><input type='checkbox' name='newrace20'<%=q4(20)%>></td><td class="chkBoxTextFormat">Decline to provide race/ethnicity information</td><!--99-->
  </tr>
  <tr><td colspan="5"><small>* This inventory was taken with new 2010 census ethnicity/race fields.</small></td></tr>
  <tr><td colspan="5" height="20">&nbsp;</td></tr>
  <%for i=1 to 6%>
	  <input type="hidden" name="race<%=i%>" value="0">
  <%next%>
  <%end if%>  
</table>
  <input type="hidden" name="race" value="0">
  <input type="hidden" name="newrace" value="0">
</center></div>
  
<div align="center"><center>
<table class="formField" width="640" cellspacing="0" cellpadding="0" border="0">
  <tr>
	<td>
<%
'	if lblVersion = "13R" then
		Response.Write("<p><strong><font color='#0000FF'>5.</font> Current Marital Status:&nbsp;</strong>&nbsp;&nbsp;")
		Response.Write("<select class='editFormSelectFieldFormatShort' name='marital_status' size='1'>" & chr(10))
		Response.Write("<option value='0'>- Select</option>" & chr(10))
		Response.Write("<option value='1'" & q5a & ">Never Married</option>" & chr(10))
		Response.Write("<option value='2'" & q5b & ">Married</option>" & chr(10))
		Response.Write("<option value='3'" & q5c & ">Remarried</option>" & chr(10))
		Response.Write("<option value='4'" & q5d & ">Separated</option>" & chr(10))
		Response.Write("<option value='5'" & q5e & ">Divorced</option>" & chr(10))
		Response.Write("<option value='6'" & q5f & ">Widowed</option></select></p>" & chr(10))
		
		Response.Write("<p><strong><font color='#0000FF'>6.</font> Number of Children You Have:</strong>&nbsp;&nbsp;" & chr(10))
		Response.Write("<select class='editFormSelectFieldFormatShort' name='children' size='1'>" & chr(10))
		Response.Write("<option value='9'" & q6x & ">- Select</option>" & chr(10))
		Response.Write("<option value='0'" & q6a & ">0</option>" & chr(10))
		Response.Write("<option value='1'" & q6b & ">1</option>" & chr(10))
		Response.Write("<option value='2'" & q6c & ">2</option>" & chr(10))
		Response.Write("<option value='3'" & q6d & ">3</option>" & chr(10))
		Response.Write("<option value='4'" & q6e & ">4</option>" & chr(10))
		Response.Write("<option value='5'" & q6f & ">5 or more</option></select></p>" & chr(10))
		
'		else if lblVersion = "13O" then
'			Response.Write("<input type='hidden' name='marital_status' value=''>")
'			Response.Write("<input type='hidden' name='children' value='9'>")
'		End if
'	End If
	qNum = 7 ' start numbering at question# 7
%>
      <p><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> Completed Years of Education:&nbsp;</strong>
        <select class='editFormSelectFieldFormatShort' name="completed_education" size="1">
<%			Response.Write("		<option value='0'>- Select</option>" & chr(10))
			for c = 6 to 21
				Response.Write("		<option value='" & c & "'")
				if cStr(c) = cStr(demog(7,1)) then Response.Write(" selected")
				Response.Write(">" & c & chr(10))
			next%>
		</select>
		<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; &nbsp;<small>&nbsp;(e.g., 12 = high school graduate)</small>
	  </p>
      </td>
      <td width="156" valign="top"><img src="<%=invImage%>" border="0" width="156" height="110"></td>
    </tr>
</table>
</center></div>
<%
	colSpan = 3
%>
<div align="center"><center>
<table class="formField" width="640" cellspacing="0" cellpadding="0" border="0">
    <tr>
      <td width="640" colspan="3" height="30"><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> Highest Degree You Currently Hold:</strong></td>
    </tr>
    <tr>
      <td width="200" height="25"></td>
      <td width="200" height="25">
		<input type="radio" name="highest_degree" value="1" <%=q8a%>>High School</td>
      <td width="240" height="25">
		<input type="radio" name="highest_degree" value="5" <%=q8e%>>Ph.D/LLD</td>
    </tr>
    <tr>
      <td height="25"></td>
      <td><input type="radio" name="highest_degree" value="2" <%=q8b%>>AA/AA RN</td>
      <td><input type="radio" name="highest_degree" value="6" <%=q8f%>>MD/DDS/DVM</td>
    </tr>
    <tr>
      <td height="25"></td>
      <td><input type="radio" name="highest_degree" value="3" <%=q8c%>>BA/BS/AB/BS RN</td>
      <td><input type="radio" name="highest_degree" value="4" <%=q8d%>>MA/MS/MBA/LLB/JD</td>
    </tr>
    <tr>
      <td height="25"></td>
      <td colspan="2"><input type="radio" name="highest_degree" value="7" <%=q8g%> onClick="document.editForm.Other_degree.focus()">Other:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; <input type="text" class='editFormTextFormatLong' name="Other_degree" size="30" value="<%=demog(9,1)%>"></td>
    </tr>
    <tr>
      <td width="640" colspan="3">&nbsp;</td>
    </tr>
    <%
'	if lblVersion = "13R" then
		editSelect = " selected"
		newSelect = ""
		if ID = 0 then
			editSelect = ""
			newSelect = " selected"
		end if
		
'		degree field		
		Response.Write("<tr><td width='640' colspan='3' height='25' class='formField'><strong><font color='#0000FF'>" & qNum & ".</font>Field in Which Highest Degree Was Earned:</strong></td></tr>")
		Response.Write("<tr><td></td><td colspan='2' height='25' class='formField'><select class='editFormSelectFieldFormat' name='degree_field' size='1' size='30'>" & chr(10))
		Response.Write("<option value='0'>- Select a college degree field")

		if not isNumeric(demog(10,1)) then demog(10,1) = 2
		SQL = "SELECT degree_field.field, degree_field.fieldCode FROM codes.degree_field ORDER BY field"
		rsDB.Open SQL, codesConn,0,1
		while not rsDB.EOF
			Response.Write( chr(10) & "<option value='" & rsDB("fieldCode") & "'")
			if int(rsDB("fieldCode")) = int(demog(10,1)) then Response.Write(editSelect)
			Response.Write(">" & rsDB("field")  & chr(10))
			rsDB.MoveNext
		wend
		Response.Write("</select>" & chr(10))

'		MAJOR2
		Response.Write("<tr><td></td><td colspan='2' height='25'>")
		Response.Write("<select class='editFormSelectFieldFormat' name='MAJOR2' size='1' size='30'>" & chr(10))
		Response.Write("<option value=''>- Select a minor or second degree" & chr(10))
		Response.Write("<option value='104'>- No second degree")

		rsDB.moveFirst
		while not rsDB.EOF
			Response.Write( chr(10) & "<option value='" & rsDB("fieldCode") & "'")
			if int(rsDB("fieldCode")) = int(demog(32,1)) then Response.Write(editSelect)
			Response.Write(">" & rsDB("field"))
			rsDB.MoveNext
		wend
		Response.Write("</select></td></tr>" & chr(10))
		rsDB.Close
		Set rsDB = Nothing
		Response.Write("<tr><td></td><td colspan='2' height='25' class='formField'><small>(If currently a student, indicate college major)</small></td></tr>" & chr(10))
		
		Response.Write("<tr><td width='640' colspan='3' height='25'></td></tr>")
		qNum=qNum+1' current student status	
		Response.Write ("<tr><td width='200' height='25' class='formField'><strong><font color='#0000FF'>" & qNum & ".</font> Current Student Status</strong>:&nbsp;</td><td width='400' colspan='2' height='25'>" & chr(10))
		Response.Write ("  <select class='editFormSelectFieldFormat' name='student_status'>" & chr(10))
		Response.Write ("	<option value='0'>- Select" & chr(10))
		Response.Write ("	<option value='1'" & q10a & ">Full-Time Student" & chr(10))
		Response.Write ("	<option value='2'" & q10b & "" & adminUser & ">Part-Time Student" & chr(10))
		Response.Write ("	<option value='3'" & q10c & ">Not a Student at This Time" & chr(10))
		Response.Write ("  </select></td></tr>" & chr(10))
		
		Response.Write("<tr><td width='640' height='25' colspan='3'></td></tr>")
		Response.Write("</table></center></div><div align='center'><center><table border='0' cellpadding='0' cellspacing='0' width='640'>")
		qNum=qNum+1' Work History
		Response.Write("<tr><td colspan='4' width='640' height='25' class='formField'><strong><font color='#0000FF'>" & qNum & ".</font> Work History:&nbsp;Ever Employed Outside the Home? </strong>&nbsp;&nbsp; <input type='radio' name='work_history' value='1'" & q12n & " onClick='neverWorked()'>No&nbsp;&nbsp; <input type='radio' name='work_history' value='2'" & q12y & " onClick='hasWorked()'>Yes</td></tr>")
		
		Response.Write("<tr><td width='300' align='right' colspan='2' height='25' class='formField'>If yes ,&nbsp; Total years worked part-time:&nbsp;</td><td width='300' colspan='2' height='25'><input type='text' class='editFormTextFormatScores' name='part_time' size='2' value='" & demog(13,1) & "'></td></tr>")
		Response.Write("<tr><td align='right' colspan='2' height='25' class='formField'>Total years worked full-time:&nbsp;</td><td colspan='2' height='25'><input type='text' class='editFormTextFormatScores' name='full_time' size='2' value='" & demog(14,1) & "'></td></tr>")
		Response.Write("<tr><td width='640' align='right' height='25' colspan='4'></td></tr>")
		qNum=qNum+1' Current Occupational Status
		Response.Write("<tr><td width='640' align='left' colspan='4' height='25' class='formField'><strong><font color='#0000FF'>" & qNum & ".</font>Current Occupational Status:&nbsp;</strong><small>(Please answer all)</small></td></tr>")
		Response.Write("<tr><td width='180' align='right' height='25' class='formField'>Employed Full-time:&nbsp;</td><td width='120' align='left' height='25' class='formField'><input type='radio' name='employed_full_time' value='2'" & q12_15y & ">Yes &nbsp; <input type='radio' name='employed_full_time' value='1'" & q12_15n & ">No</td>" & chr(10))
		Response.Write("<td width='180' align='right' height='25' class='formField'>Retired:&nbsp;</td><td align='left' width='120' height='25' class='formField'><input type='radio' name='retired' value='2'" & q12_16y & ">Yes&nbsp; <input type='radio' name='retired' value='1'" & q12_16n & ">No</td></tr>" & chr(10))
		Response.Write("<tr><td align='right' height='25' class='formField'>Employed Part-time:&nbsp;</td><td align='left' height='25' class='formField'><input type='radio' name='employed_part_time' value='2'" & q12_17y & ">Yes &nbsp; <input type='radio' name='employed_part_time' value='1'" & q12_17n & ">No</td>" & chr(10))
		Response.Write("<td align='right' height='25' class='formField'>Homemaker Part-time:&nbsp;</td><td align='left' height='25' class='formField'><input type='radio' name='homemaker_part_time' value='2'" & q12_18y & ">Yes&nbsp; <input type='radio' name='homemaker_part_time' value='1'" & q12_18n & ">No</td></tr>")
		Response.Write("<tr><td align='right' height='25' class='formField'>Unemployed:&nbsp;</td><td align='left' height='25' class='formField'><input type='radio' name='unemployed' value='2'" & q12_19y & ">Yes &nbsp; <input type='radio' name='unemployed' value='1'" & q12_19n & ">No</td>" & chr(10))
		Response.Write("<td align='right' height='25' class='formField'>Homemaker Full-time:&nbsp;</td><td align='left' height='25' class='formField'><input type='radio' name='homemaker_full_time' value='2'" & q12_20y & ">Yes&nbsp; <input type='radio' name='homemaker_full_time' value='1'" & q12_20n & ">No</td></tr>")
		Response.Write("<tr><td align='right' height='25' class='formField'></td><td width='156' align='right' height='25'></td><td align='right' height='25' class='formField'>Volunteer:&nbsp;</td><td align='left' height='25' class='formField'><input type='radio' name='volunteer' value='2'" & q12_21y & ">Yes&nbsp; <input type='radio' name='volunteer' value='1'" & q12_21n & ">No</td></tr>")
		qNum=qNum+1
'		else if lblVersion = "13O" then
'			Response.Write("<input type='hidden' name='degree_field' value=''>")
'			Response.Write("<input type='hidden' name='student_status' value=''>")
'			Response.Write("<input type='hidden' name='work_history' value=''>")
'			Response.Write("<input type='hidden' name='part_time' value=''>")
'			Response.Write("<input type='hidden' name='full_time' value=''>")
'			Response.Write("<input type='hidden' name='employed_full_time' value=''>")
'			Response.Write("<input type='hidden' name='retired' value=''>")
'			Response.Write("<input type='hidden' name='employed_part_time' value=''>")
'			Response.Write("<input type='hidden' name='homemaker_part_time' value=''>")
'			Response.Write("<input type='hidden' name='unemployed' value=''>")
'			Response.Write("<input type='hidden' name='homemaker_full_time' value=''>")
'			Response.Write("<input type='hidden' name='volunteer' value=''>")
'			Response.Write("</table></center></div><div align='center'><center><table border='0' cellpadding='0' cellspacing='0' width='640'>")
'		End if
'	End If
	'Level within work organization 
%>
    <tr>
      <td width="640" align="right" colspan="4" height="25"></td>
    </tr>
</table>
</center></div>
  
<div align="center"><center>
<table class="formField" border="0" cellpadding="0" cellspacing="0" width="600">
    <tr>
      <td width="100"><img src='../images/spacer.gif' height="1" width="100"></td>
      <td width="200"><img src='../images/spacer.gif' height="1" width="200"></td>
      <td width="300"><img src='../images/spacer.gif' height="1" width="300"></td>
    </tr>
    <tr>
      <td height="36" colspan="3"><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> Level Within Work Organization:</strong><small> (If you are currently employed, answer in terms 
            of your present job.&nbsp; If you are NOT currently employed, then please indicate the period of LONGEST paid employment.)</small></td>
    </tr>
    <tr>
      <td height="25"></td>
      <td><input type="radio" name="level_within_work" value="1" <%=q13a%>>Upper Management</td>
      <td><input type="radio" name="level_within_work" value="4" <%=q13d%>>Professional Non-Supervisory</td>
    </tr>
    <tr>
      <td height="25"></td>
      <td><input type="radio" name="level_within_work" value="2" <%=q13b%>>Middle Management</td>
      <td><input type="radio" name="level_within_work" value="7" <%=q13g%>>Secretarial / Clerical</td>
    </tr>
    <tr>
      <td height="25"></td>
      <td height="25"><input type="radio" name="level_within_work" value="3" <%=q13c%>>First-Line Supervisory</td>
      <td height="25"><input type="radio" name="level_within_work" value="8" <%=q13h%> onClick="document.editForm.other_level.focus()">Other:&nbsp;<input type="text" class='editFormTextFormatLong' name="other_level" size="24" value="<%=demog(23,1)%>"></td>
    </tr>
    <tr>
      <td height="25"></td>
      <td><input type="radio" name="level_within_work" value="9" <%=q13i%>>Not Applicable</td>
      <td></td>
    </tr>
    <tr>
      <td height="25" colspan="3">&nbsp;</td>
    </tr>
    <tr>
      <td height="25" colspan="3"><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> If Employed, Years at Present Organizational Level:&nbsp;</strong>
      <input type="text" class='editFormTextFormatScores' name="years_at_present" size="2" value="<%=demog(24,1)%>"></td>
    </tr>
    <tr>
      <td height="25" colspan="3">&nbsp;</td>
    </tr>
    <tr>
      <td height="25" colspan="3"><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> If Employed, Type of Employer:&nbsp;</strong></td>
    </tr>
    <tr>
      <td height="26"></td>
      <td><input type="radio" name="employer_type" value="1" <%=q17a%>>Government</td>
      <td><input type="radio" name="employer_type" value="5" <%=q17e%>>Educational Institution</td>
    </tr>
    <tr>
      <td height="25"></td>
      <td><input type="radio" name="employer_type" value="2" <%=q17b%>>Large Corporation</td>
      <td><input type="radio" name="employer_type" value="6" <%=q17f%>>Non-Profit Organization <small>(other than education)</small></td>
    </tr>
    <tr>
      <td height="25"></td>
      <td><input type="radio" name="employer_type" value="3" <%=q17c%>>Medium / Small Business</td>
      <td><input type="radio" name="employer_type" value="4" <%=q17d%> onClick="selfEmployedSOC();">Self-Employed</td>
    </tr>
    <tr>
      <td height="25"></td>
      <td width="500" colspan="2"><input type="radio" name="employer_type" value="7" <%=q17g%>>Other:&nbsp;<input type="text" class='editFormTextFormatLong' name="other_employer" size="24" value="<%=demog(28,1)%>"></td>
    </tr>
    <tr>
      <td height="25" colspan="3">&nbsp;</td>
    </tr>
    <tr>
      <td height="25" colspan="2"><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> Current (or Most Recent) Occupation:</strong></td>
      <td><input type="text" class='editFormTextFormatLong' name="current_occupation_text" size="30" value="<%=demog(25,1)%>"></td>
    </tr>
    <tr>
      <td height="25" colspan="2"></td>
      <td><input type="text" class='editFormTextFormatShort' name="current_occupation" size="4" maxlength="4" value="<%=demog(30,1)%>">&nbsp;&nbsp;SOC code&nbsp;&nbsp;<img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="javascript:socOpen()" class="linkMed">SOC lookup utility</a></td>
    </tr>
    <tr>
      <td height="25" colspan="3">&nbsp;</td>
    </tr>
    <tr>
      <td height='26' colspan="2"><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> Current (or Most Recent) Job Title:</strong></td>
      <td><input type="text" class='editFormTextFormatLong' name="current_job_title" size="30" value="<%=demog(26,1)%>"></td>
    </tr>
    <tr>
      <td height="25" colspan="3">&nbsp;</td>
    </tr>
    <tr>
      <td colspan="2"><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> Employer's Field or Business&nbsp;:&nbsp;</strong><br>
      <small>(e.g., aerospace, health, etc.)</small></td>
      <td><input type="text" class='editFormTextFormatLong' name="employers_field_text" size="30" value="<%=demog(29,1)%>"></td>
    </tr>
    <tr>
      <td height="25" colspan="2">&nbsp;</td>
      <td><input type="text" class='editFormTextFormatShort' name="naicsCode" maxlength='6' size="6" value="<%=demog(31,1)%>">&nbsp;&nbsp;NAICS code&nbsp;&nbsp;<img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="javascript:naicsOpen();" class="linkMed">NAICS lookup utility</a></td>
    </tr>
	
	<% if lblVersion="13EM" or lblVersion="13EF" then %>
	<tr class='heading1'>
		<td class='tableStyle2aDiv' colspan='<%=colSpan%>'>&nbsp;<br>&nbsp;<br>Focal Person Relationship Data:</td>
	</tr>
	<tr>
		<td colspan='<%=colSpan%>'>&nbsp;</td>
	</tr>
	<tr>
	  <td height='25' colspan="2"><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> Focal Persons's Current Supervisor&nbsp;</td>
	  <td class='chkBoxTextFormat'><input type="radio" name="fpSupervisor" value="2"<%if fpSupervisor="2" then%> checked<%end if%>>Yes
	  &nbsp;<input type="radio" name="fpSupervisor" value="1"<%if fpSupervisor="1" then%> checked<%end if%>>No</td>
	</tr>
	<tr>
	  <td height='25' colspan="2"><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> Focal Persons's Previous Supervisor&nbsp;</td>
	  <td class='chkBoxTextFormat'><input type="radio" name="fpPrevSupervisor" value="2"<%if fpPrevSupervisor="2" then%> checked<%end if%>>Yes
	  &nbsp;<input type="radio" name="fpPrevSupervisor" value="1"<%if fpPrevSupervisor="1" then%> checked<%end if%>>No</td>
	</tr>
	<tr>
	  <td height='25' colspan="2"><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> Focal Persons's Current Peer&nbsp;</td>
	  <td class='chkBoxTextFormat'><input type="radio" name="fpPeer" value="2"<%if fpPeer="2" then%> checked<%end if%>>Yes
	  &nbsp;<input type="radio" name="fpPeer" value="1"<%if fpPeer="1" then%> checked<%end if%>>No</td>
	</tr>
	<tr>
	  <td height='25' colspan="2"><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> Focal Persons's Direct Report&nbsp;</td>
	  <td class='chkBoxTextFormat'><input type="radio" name="fpDirectRpt" value="2"<%if fpDirectRpt="2" then%> checked<%end if%>>Yes
	  &nbsp;<input type="radio" name="fpDirectRpt" value="1"<%if fpDirectRpt="1" then%> checked<%end if%>>No</td>
	</tr>
	<tr>
	  <td height='25' colspan="2"><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> Focal Persons's Client&nbsp;</td>
	  <td class='chkBoxTextFormat'><input type="radio" name="fpClient" value="2"<%if fpClient="2" then%> checked<%end if%>>Yes
	  &nbsp;<input type="radio" name="fpClient" value="1"<%if fpClient="1" then%> checked<%end if%>>No</td>
	</tr>
  <tr>
    <td class='tableStyle2aDiv' colspan='<%=colSpan%>' align='center'>&nbsp;</td>
  </tr>
	<% end if %>
	
	<% if lblVersion="13AEM" or lblVersion="13AEF" then %>
	<tr class='heading1'>
		<td class='tableStyle2aDiv' colspan='<%=colSpan%>'>&nbsp;<br>&nbsp;<br>Aspirational Focal Person Relationship Data:</td>
	</tr>
	<tr>
		<td colspan='<%=colSpan%>'>&nbsp;</td>
	</tr>
	<tr>
	  <td height='25' colspan="2"><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> Focal Persons's Current Supervisor&nbsp;</td>
	  <td class='chkBoxTextFormat'><input type="radio" name="fpSupervisor" value="2"<%if fpSupervisor="2" then%> checked<%end if%>>Yes
	  &nbsp;<input type="radio" name="fpSupervisor" value="1"<%if fpSupervisor="1" then%> checked<%end if%>>No</td>
	</tr>
	<tr>
	  <td height='25' colspan="2"><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> Focal Persons's Previous Supervisor&nbsp;</td>
	  <td class='chkBoxTextFormat'><input type="radio" name="fpPrevSupervisor" value="2"<%if fpPrevSupervisor="2" then%> checked<%end if%>>Yes
	  &nbsp;<input type="radio" name="fpPrevSupervisor" value="1"<%if fpPrevSupervisor="1" then%> checked<%end if%>>No</td>
	</tr>
	<tr>
	  <td height='25' colspan="2"><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> Focal Persons's Current Peer&nbsp;</td>
	  <td class='chkBoxTextFormat'><input type="radio" name="fpPeer" value="2"<%if fpPeer="2" then%> checked<%end if%>>Yes
	  &nbsp;<input type="radio" name="fpPeer" value="1"<%if fpPeer="1" then%> checked<%end if%>>No</td>
	</tr>
	<tr>
	  <td height='25' colspan="2"><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> Focal Persons's Direct Report&nbsp;</td>
	  <td class='chkBoxTextFormat'><input type="radio" name="fpDirectRpt" value="2"<%if fpDirectRpt="2" then%> checked<%end if%>>Yes
	  &nbsp;<input type="radio" name="fpDirectRpt" value="1"<%if fpDirectRpt="1" then%> checked<%end if%>>No</td>
	</tr>
	<tr>
	  <td height='25' colspan="2"><strong><font color="#0000ff"><%Response.Write( qNum ):qNum=qNum+1%>.</font> Focal Persons's Client&nbsp;</td>
	  <td class='chkBoxTextFormat'><input type="radio" name="fpClient" value="2"<%if fpClient="2" then%> checked<%end if%>>Yes
	  &nbsp;<input type="radio" name="fpClient" value="1"<%if fpClient="1" then%> checked<%end if%>>No</td>
	</tr>
  <tr>
    <td class='tableStyle2aDiv' colspan='<%=colSpan%>' align='center'>&nbsp;</td>
  </tr>
	<% end if %>
	
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;<%if ID > 0 then Response.write("<br>" & pageInfo & "<br>&nbsp;")%></td>
  </tr>
  <tr>
    <td class='tableStyle2aDiv' colspan='<%=colSpan%>' align='center'>&nbsp;</td>
  </tr>
  <tr class='heading1'>
    <td colspan='<%=colSpan-1%>' height='26'><%=pageInfoExitHtml%></td>
    <td align='right'><%=pageInfoSaveHtml%></td>
  </tr>
    <tr>
	  <td colspan="3" align="center"><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="javascript:clear();" class="linkMed">Reset the data fields</a>&nbsp;<img src="../images/nav_dot.gif" width="10" height="18"></td>
    </tr>
</table>
</center></div>

</form>

<form method='post' action="<%=frameName%>_remove.asp?task=remove" id="deleteForm" name="deleteForm">
	<input type='hidden' name='box1' value='<%=ID%>'>
</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
