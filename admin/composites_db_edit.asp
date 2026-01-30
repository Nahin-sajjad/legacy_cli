<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("../login.asp?task=logout")
'	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->
	
<!--#include virtual='/ssi/display_style_scores.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/graph.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "Database Composite"
	pageMultiple = "Database Composites"
	frameName = "composites_db"
	tableWidth = 644
	colspan = 3
	
	pageTitle = "Database Composites"
	basePageTitle = "<a href='../kb/menu_composites.asp' class='linkHeading'>Composites:</a>&nbsp;"
	
	eCode = Request.QueryString("eCode")
	compositeID = Request.QueryString("compositeID")
	if lcase(right(compositeID,1)) = "c" then compositeID = left(compositeID,len(compositeID)-1)
'	if compositeID = "" or not isNumeric(compositeID) then Response.Redirect("inventory.asp?search=hold&msgCode=13")
	PGRAPH = Request.QueryString("PGRAPH") '99=From PHP -> createPolarGraph.PHP
	PGRAPH = 99 'JWTEMP

'	Add ID# to nav search menu
	onLoadMenu = "parent.nav.document.menuIdNum.searchText.value='" & compositeID & "C';"

	dim demog(44,3)' 0-field name : 1-field value : 3-field name for build text
	demog(1,0) = "sex"' fields 1 - 21 all radio or drop down
	demog(2,0) = "citizenship"
	demog(3,0) = "race"
	demog(4,0) = "marital_status"
	demog(5,0) = "children"
	demog(6,0) = "completed_education"
	demog(7,0) = "highest_degree"
	demog(8,0) = "degree_field"
	demog(9,0) = "MAJOR2" ' added 8/13/1
	demog(10,0) = "student_status"
	demog(11,0) = "work_history"
	demog(12,0) = "employed_full_time"
	demog(13,0) = "retired"
	demog(14,0) = "employed_part_time"
	demog(15,0) = "homemaker_part_time"
	demog(16,0) = "unemployed"
	demog(17,0) = "homemaker_full_time"
	demog(18,0) = "volunteer"
	demog(19,0) = "level_within_work" '19 no longer used, old level-within radio-button field
	demog(20,0) = "employer_type"

	demog(22,0) = "age"' numeric fields
	demog(23,0) = "age2"
	demog(24,0) = "part_time"
	demog(25,0) = "full_time"
	demog(26,0) = "years_at_present"
	demog(27,0) = "current_occupation" '  soc code - added 3/23/1
	demog(28,0) = "naicsCode" '  sic code - added 3/23/1
	
	demog(33,0) = "race1" ' added 3/12/2003 : race category split to allow multi select
	demog(34,0) = "race2"
	demog(35,0) = "race3"
	demog(36,0) = "race4"
	demog(37,0) = "race5"
	demog(38,0) = "race6"
	
	demog(39,0) = "levelWithinUM" ' level-within category split to allow multi select
	demog(40,0) = "levelWithinMM"
	demog(41,0) = "levelWithinFLS"
	demog(42,0) = "levelWithinPNS"
	demog(43,0) = "levelWithinSC"
	demog(44,0) = "levelWithinOther"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")

	if compositeID > 0 then ' existing record
		if eCode = "" then ' no error - first time to page - set fields from db
			SQL = "SELECT composites.*, demog.* FROM composites.composites INNER JOIN composites.demog ON demog.compositeID = composites.compositeID WHERE (composites.compositeID = " & compositeID & ")"
			rsDB.Open SQL, comConn,1,3
			if rsDB.BOF and rsDB.EOF then ' was this a group composite with no Demog table?
				rsDB.Close
				set rsDB = Nothing
		'		Response.Redirect("inventory.asp?msgCode=14&search=hold")
				Response.Redirect("../" & application("graphFolder") & "/graph_setup.asp?ID=" & compositeID & "C")
			end if
			
			dateAdded = rsDB("dateAdded")
			dateUpdated = rsDB("dateUpdated")
			title = rsDB("title")
			groupCode = rsDB("groupCode")
			lblVersion = rsDB("lblVersion")
			
			buildLblVersion = rsDB("buildLblVersion")
			groupRange1 = rsDB("groupRange1")
			groupRange2 = rsDB("groupRange2")
			groupRange3 = rsDB("groupRange3")
			rangeGroupSingle = rsDB("rangeGroupSingle")
			if not isNull(rangeGroupSingle) and rangeGroupSingle <> "" then groupRange0 = true
			
			comCount = rsDB("comCount")
			avgAge = rsDB("avgAge")
			avgEdu = rsDB("avgEdu")
			cMean = addZero(rsDB("cMean"))
			buildText = rsDB("buildText")
				
			call getScores()'../ssi/display_style_scores.asp
				
		'	demog
			for count = 1 to 20 '19 no longer used, old level-within radio-button field
				demog(count,1) = rsDB(demog(count,0))
			next
				
			for count = 22 to 28
				demog(count,1) = rsDB(demog(count,0))
			next
				
			for count = 33 to 38
				demog(count,1) = rsDB(demog(count,0))
			next
			
			'level-within has been split to allow multi select vs single select radio button
			for count = 39 to 44 ' level-within category split to allow multi select
				demog(count,1) = rsDB(demog(count,0))
			next
				
			SOC_text = rsDB("SOC_text")
			if isNull(SOC_text) then SOC_text = ""
			NAICS_text = rsDB("NAICS_text")
			if isNull(NAICS_text) then NAICS_text = ""
			
			rsDB.close
			
'			rangeInventoryList stored in their own table
			rangeInventoryList = null
			if not isNull(compositeID) and compositeID <> "" then
				rsDB.Open "SELECT rangeInventoryListOnly.rangeInventoryList FROM composites.rangeInventoryListOnly WHERE compositeID=" & compositeID, comConn, 0,1
				if not rsDB.BOF and not rsDB.EOF then rangeInventoryList = rsDB("rangeInventoryList")
				rsDB.close
			end if
			
'			rangeGroupList stored in their own table
			rangeGroupList = null
			if not isNull(compositeID) and compositeID <> "" then
				rsDB.Open "SELECT rangeGroupListOnly.rangeGroupList FROM composites.rangeGroupListOnly WHERE compositeID=" & compositeID, comConn, 0,1
				if not rsDB.BOF and not rsDB.EOF then rangeGroupList = rsDB("rangeGroupList")
				rsDB.close
			end if
			if not isNull(rangeGroupList) and rangeGroupList <> "" then groupRange4 = true
			
		end if ' if eCode = ""
		
		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<b>Editing " & pageSingle & " #" & compositeID & "C"
		pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
		if not activeRecord then pageInfoDeleteHtml = ""
		
		else ' ID = 0 : new record
			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b>Building a new " & pageSingle & "</b>"
			if eCode = "" then ' set defaults
				dateAdded = date()
				for c = 1 to 9
					session( "style" & c ) = ""
				next
				buildLblVersion = "13R"
				groupRange1 = true
				groupRange2 = false
				groupRange3 = true
				groupRange4 = false
				groupRange0 = false
				
				groupCode = Request.QueryString("groupCode")
				if isNumeric(groupCode) and groupCode <> "" then
					groupRange1 = false
					groupRange3 = false
					groupRange4 = false
					groupRange0 = true
					rangeGroupSingle = groupCode
				end if
				
			end if ' if eCode = ""
	end if ' compositeID > 0
	
	pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Build / Rebuild Composite</a>&nbsp;"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"
	
	groupCodeLink = "Group code"
	if not isNull(groupCode) and isNumeric(groupCode) and groupCode > "0" then groupCodeLink = "<a href='groups_display.asp?groupCode=" & groupCode & "' class='formFieldLink'>Group code</a>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--

	function selectRecords() {
		subGroupCode = document.editForm.rangeGroupSingle.value;

		var subrangeInventoryList = "," + document.editForm.rangeInventoryList.value + ",";
		var subBuildLblVersion = document.editForm.buildLblVersion.options[document.editForm.buildLblVersion.selectedIndex].value;
	//	alert(subBuildLblVersion);
		
		openPopupWindow('composites_db_select.asp?groupCode=' + subGroupCode + '&l=' + subrangeInventoryList + '&lbl=' + subBuildLblVersion,500,640);
		} //
		
	function clear() {  // reset form but confirm first
		if (window.confirm ("This will reset all the data to its original values.  Do you want to proceed?")) {
			document.editForm.reset();  //reset the form
			document.editForm.sex[0].focus();
			return;
			}else {
				return; // do not reset
				}
		}
		
	function clearSex() {
		var form = document.editForm;
		form.sex[0].checked = false
		form.sex[1].checked = false
		}
	
	function clearHighDegree() {
		var form = document.editForm;
		form.highest_degree[0].checked = false
		form.highest_degree[1].checked = false
		form.highest_degree[2].checked = false
		form.highest_degree[3].checked = false
		form.highest_degree[4].checked = false
		form.highest_degree[5].checked = false
		form.highest_degree[6].checked = false
		}
	
	function clearWork() {
		var form = document.editForm;
		form.work_history[0].checked = false
		form.work_history[1].checked = false
		}
	
	function clearOcc() {
		var form = document.editForm;
		form.employed_full_time[0].checked = false
		form.employed_full_time[1].checked = false
		form.retired[0].checked = false
		form.retired[1].checked = false
		form.employed_part_time[0].checked = false
		form.employed_part_time[1].checked = false
		form.homemaker_part_time[0].checked = false
		form.homemaker_part_time[1].checked = false
		form.unemployed[0].checked = false
		form.unemployed[1].checked = false
		form.homemaker_full_time[0].checked = false
		form.homemaker_full_time[1].checked = false
		form.volunteer[0].checked = false
		form.volunteer[1].checked = false
		}
	
	function clearLevel() {
		var form = document.editForm;
		form.levelWithinUM.checked = false
		form.levelWithinMM.checked = false
		form.levelWithinFLS.checked = false
		form.levelWithinPNS.checked = false
		form.levelWithinSC.checked = false
		form.levelWithinOther.checked = false
		}
	
	function clearEmp() {
		var form = document.editForm;
		form.employer_type[0].checked = false
		form.employer_type[1].checked = false
		form.employer_type[2].checked = false
		form.employer_type[3].checked = false
		form.employer_type[4].checked = false
		form.employer_type[5].checked = false
		form.employer_type[6].checked = false
		}	
	
	function send() {
		if (validate()) {
			if (window.confirm ("This will build or rebuild a database composite from the criteria you selected.  Do you want to proceed?")) {
				if ( document.editForm.current_occupation.value == ''){
					document.editForm.current_occupation_text.value = ''
					}
				
				if ( document.editForm.naicsCode.value == ''){
					document.editForm.employers_field_text.value = ''
					}
			
				document.editForm.codeTextF27.value = document.editForm.current_occupation_text.value
				document.editForm.codeTextF28.value = document.editForm.employers_field_text.value
				document.editForm.submit();  // Submit form
				}
			}
			return;
		}// send
	
	function validate() {
		var form = document.editForm;
		
	//	Group code
		var groupCode = form.groupCode.value;
		if ( groupCode != "" ) {
			if ( groupCode < "1" || groupCode > "9999" ) {
				alert ("Please enter a valid Group Code (0001 - 9999)");
				form.groupCode.focus();
				form.groupCode.select();
				return false;
				}
			}
			
		//	title
		if ( form.title.value.length < 5 ) {
			alert ("Please enter at least five characters as the title for this composite");
			form.title.focus();
			form.title.select();
			return false;
			}
		return true;
		}// validate

//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; width: 160px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; width: 60px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatScores { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; width: 40px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatLong { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; width: 500px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 18px; width: 180px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 18px; width: 120px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 80px; width: 360px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="document.editForm.title.focus();<%=onLoadMenu%>" bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->
	
<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='<%=tableWidth-235%>' colspan='<%=colSpan-1%>'><img src='../images/spacer.gif' width='<%=tableWidth-235%>' height='1'></td>
	<td width='235'><img src='../images/spacer.gif' width='235' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfo%><br><%=pageInfoDeleteHtml%><%=pageInfoExitHtml%><br>&nbsp;</td>
  </tr>

<form method="post" action="<%=frameName%>_build.asp?compositeID=<%=compositeID%>" ID="editForm" name="editForm">
<input type="hidden" name="dateAdded" value="<%=dateAdded%>">

<%
call displayValidationMsg(eCode,false) ' false = multiMessage: ../ssi/functions_extras.asp
%>

</table>
</center></div>

<div align="center"><center>
<table class="formField" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td width="<%=tableWidth-510%>"><img src='../images/spacer.gif' width="<%=tableWidth-510%>" height="1"></td>
    <td width="160"><img src='../images/spacer.gif' width="160" height="1"></td>
    <td width="350"><img src='../images/spacer.gif' width="350" height="1"></td>
  </tr>
  <tr>
    <td height='22'>&nbsp;Title:&nbsp;<font class="formFieldReq">*</font></td>
    <td colspan='<%=colSpan-1%>'><input type="text" class='editFormTextFormatLong' name="title" size="50" tabindex="1" value="<%=title%>"></td>
  </tr>
  <tr>
	<td height="22">&nbsp;<%=groupCodeLink%>:<font class="formFieldReq"></font></td>
	<td colspan='<%=colSpan-1%>'><input type="text" class='editFormTextFormatScores' name="groupCode" size="4" maxlength='4' tabindex="3" value="<%=groupCode%>">&nbsp;&nbsp;<font class='fontSmall'>(The Group Code assigned to this composite)</font></td>
  </tr>

<%	if compositeID > 0 then	%>    
    <tr>
      <td height='22'>&nbsp;Build criteria:&nbsp;</td>
      <td colspan='<%=colSpan-1%>'><%=buildText%></td>
    </tr>
    <tr>
      <td height='22'>&nbsp;Composite ID#:&nbsp;</td>
      <td><%=compositeID%>C</td>
      <td rowspan="8" align="center" valign="top"><a href="../<%=application("graphFolder")%>/graph_setup.asp?ID=<%=compositeID%>C"><%
	'	if session("onWeb") then
		if PGRAPH=99 then
			graphImgTag = createPolarGraphImgTag(graphColor,graphColor,brushStyle,"medium","t")
			ljust=""
'			for c=1 to 12
'				ljust = ljust & "&nbsp;"
'			next
			response.write ljust & graphImgTag
		else
			set Image = Server.CreateObject("AspImage.Image") ' Set Image here, not in function because the AspImage object can only be created once
			graphName = createGraph(application("graphColorComposite"),application("graphColorComposite"),0,"medium") ' ssi/graph.asp, draws and saves graph then returns the graph name
			set Image = nothing
			
			imageUrl = "../" ' local web
			if session("onWeb") then imageUrl = "https://" & application("domainName") & "/"
			newGraphUrl = imageUrl & "results/graphs/" & graphName
			Response.Write ("<img src='" & newGraphUrl & "' border='0'>")
		end if
  	'		else
	'			Response.Write("<img src='../images/graph_mini.gif' width='344' height='280' border='0'>")
	'	end if' ID <> 0	%></a></td>
    </tr>
    <tr>
      <td height='22'>&nbsp;Record Count:&nbsp;</td>
      <td><%=comCount%></td>
    </tr>
    <tr>
      <td height='22'>&nbsp;Date Re-Built:&nbsp;</td>
      <td><%=dateUpdated%></td>
    </tr>
    <tr>
      <td height='22'>&nbsp;Date Created:&nbsp;</td>
      <td><%=dateAdded%></td>
    </tr>
    <tr>
      <td height='22'>&nbsp;Average Age:&nbsp;</td>
      <td><%=avgAge%></td>
    </tr>
    <tr>
      <td height='22'>&nbsp;Average Edu.:&nbsp;</td>
      <td><%=avgEdu%></td>
    </tr>
    <tr>
      <td height='22'>&nbsp;Cum. Mean:&nbsp;</td>
      <td><%=cMean%></td>
    </tr>
    <tr>
      <td height='22'>&nbsp;<br>&nbsp;<br>&nbsp;<br></td>
      <td></td>
    </tr>
     
<%	end if	%>
			
  </table>
  </center></div> 
<%
	select case demog(4,1)' marital status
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

	select case demog(5,1)' children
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
	
	select case demog(7,1)' highest degree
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
	
	select case demog(10,1)' student status
		case "1"
			q10a=" selected"
		case "2"
			q10b=" selected"
		case "3"
			q10c=" selected"
	end select
	
	select case demog(11,1)' work history
		case "1"
			q12n=" checked"
		case "2"
			q12y=" checked"
	end select
	
	select case demog(12,1)' occupational - full
		case "1"
			q12_15n=" checked"
		case "2"
			q12_15y=" checked"
	end select
	
	select case demog(14,1)' occupational - part
		case "1"
			q12_17n=" checked"
		case "2"
			q12_17y=" checked"
	end select
	
	select case demog(16,1)' occupational - unemployed
		case "1"
			q12_19n=" checked"
		case "2"
			q12_19y=" checked"
	end select
	
	select case demog(13,1)' occupational - retired
		case "1"
			q12_16n=" checked"
		case "2"
			q12_16y=" checked"
	end select
	
	select case demog(15,1)' occupational - home part
		case "1"
			q12_18n=" checked"
		case "2"
			q12_18y=" checked"
	end select
	
	select case demog(17,1)' occupational - home full
		case "1"
			q12_20n=" checked"
		case "2"
			q12_20y=" checked"
	end select
	
	select case demog(18,1)' occupational - volunteer
		case "1"
			q12_21n=" checked"
		case "2"
			q12_21y=" checked"
	end select
	
	select case demog(19,1)' level in work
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
	
	select case demog(20,1)' type of employer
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
%>

<!-- Composite Criteria  -->
<div align="center"><center>
<table class='fontMed' cellspacing="0" cellpadding="0" width="<%=tableWidth%>" border="0">
  <tr>
	<td width="<%=tableWidth-510%>"><img src='../images/spacer.gif' width="<%=tableWidth-510%>" height="1"></td>
    <td width="160"><img src='../images/spacer.gif' width="160" height="1"></td>
    <td width="350"><img src='../images/spacer.gif' width="350" height="1"></td>
  </tr>
  <tr>
	<td class="fontSmall" colspan='<%=colSpan%>'><font class="fontHeading">&nbsp;<br>Composite Criteria:&nbsp;</font><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:send();" class="linkMed">Build / Rebuild Composite</a>
	<br><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td height="22">&nbsp;L-BL Version:<font class="formFieldReq">*</font></td>
	<td colspan='<%=colSpan-1%>'><select name='buildLblVersion' class='editFormSelectFieldFormat'>
		<option value=''>- Select an Inventory Type</option>-->
		<option value='13R'<%if buildLblVersion="13R" then Response.Write(" selected")%>>L-BL ASI (13R)</option>
		<option value='13O'<%if buildLblVersion="13O" then Response.Write(" selected")%>>L-BL OASI (13O)</option>
		<option value='13AR'<%if buildLblVersion="13AR" then Response.Write(" selected")%>>L-BL A-ASI (13AR)</option>
		<option value='13AO'<%if buildLblVersion="13AO" then Response.Write(" selected")%>>L-BL A-OASI (13AO)</option>
		</select></td>
  </tr>
  <tr>
	<td height="22">&nbsp;Group Range:<font class="formFieldReq">*</font></td>
	<td colspan='<%=colSpan-1%>'><input type='checkbox' name='groupRange1' value='true'<%if groupRange1 then Response.Write(" checked")%> onClick='document.editForm.groupRange0.checked=false;document.editForm.groupRange4.checked=false;'>&nbsp;Groups 1 to 8999</td>
  </tr>
  <tr>
	<td height="22">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><input type='checkbox' name='groupRange2' value='true'<%if groupRange2 then Response.Write(" checked")%> onClick='document.editForm.groupRange0.checked=false;document.editForm.groupRange4.checked=false;'>&nbsp;Groups 9000 to 9998 (Administrators)</td>
  </tr>
  <tr>
	<td height="22">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><input type='checkbox' name='groupRange3' value='true'<%if groupRange3 then Response.Write(" checked")%> onClick='document.editForm.groupRange0.checked=false;document.editForm.groupRange4.checked=false;'>&nbsp;Group 9999 (Web Visitors)</td>
  </tr>
  <tr>
	<td height="22">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><input type='checkbox' name='groupRange0' value='true'<%if groupRange0 then Response.Write(" checked")%> onClick='document.editForm.groupRange1.checked=false;document.editForm.groupRange2.checked=false;document.editForm.groupRange3.checked=false;document.editForm.groupRange4.checked=false;'>&nbsp;Single Group&nbsp;&nbsp;<input type='text' class='editFormTextFormatScores' name='rangeGroupSingle' value='<%=rangeGroupSingle%>'>&nbsp;&nbsp;<img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:selectRecords();" class="linkMed">Select individual records from the group</a>
	<br><%if rangeInventoryList <> "" then Response.Write("Created with Inventories:&nbsp;" & replace(rangeInventoryList,",",", "))%>
	<input type='hidden' name="rangeInventoryList" value='<%=rangeInventoryList%>'></td>
  </tr>
  <tr>
	<td height="22">&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><input type='checkbox' name='groupRange4' value='true'<%if groupRange4 then Response.Write(" checked")%> onClick='document.editForm.groupRange1.checked=false;document.editForm.groupRange2.checked=false;document.editForm.groupRange3.checked=false;document.editForm.groupRange0.checked=false;'>&nbsp;Multiple Groups&nbsp;&nbsp;<input type='text' class='editFormTextFormat' name='rangeGroupList' value='<%=rangeGroupList%>'></td>
  </tr>
</center></div>
</table>

<!-- Demographic Composite Criteria  -->
<div align="center"><center>
<table class='fontMed' cellspacing="0" cellpadding="0" width="<%=tableWidth%>" border="0">
  <tr>
	<td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
	<td width="210"><img src='../images/spacer.gif' width="210" height="1"></td>
	<td width="370"><img src='../images/spacer.gif' width="370" height="1"></td>
  </tr>
  <tr>
	<td class="fontSmall" colspan="3"><font class="fontHeading">&nbsp;<br>Demographic Composite Criteria:&nbsp;</font><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:send();" class="linkMed">Build / Rebuild Composite</a>
	<br><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
  </tr>
  <tr>
      <td colspan="3">
      <strong><font color="#0000ff">1.&nbsp;</font>Sex:&nbsp;</strong>&nbsp;&nbsp; 
            <input type="radio" name="sex" value="1!Males" onClick="document.editForm.age.focus();" <%if demog(1,1)="1" then Response.Write(" checked")%>>Male&nbsp;&nbsp;&nbsp;&nbsp; 
            <input type="radio" name="sex" value="2!Females" onClick="document.editForm.age.focus();" <%if demog(1,1)="2" then Response.Write(" checked")%>>Female&nbsp;&nbsp;&nbsp;<img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:clearSex()" class="linkMed">Clear</a>
      <p><strong><font color="#0000ff">2.&nbsp;</font>Age:&nbsp;&nbsp;</strong><input type="text" class='editFormTextFormatScores' name="age" size="2" maxlength="2" value="<%=demog(22,1)%>">&nbsp;to&nbsp;</strong><input type="text" class='editFormTextFormatScores' name="age2" size="2" maxlength="2" value="<%=demog(23,1)%>"></p>
      <p><strong><font color="#0000ff">3.&nbsp;</font>Citizenship:&nbsp;</strong>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
            <select name="citizenship" class='editFormSelectFieldFormat' size="1">
            <option>International (non-US)</option>
			<option value=''>- Not used<% ' do not use showCountries()
				SQL = "SELECT countries.countryCode, countries.country FROM codes.countries ORDER BY country"
				rsDB.Open SQL, codesConn,0,1
				if not rsDB.BOF and not rsDB.EOF then
					Response.Write( chr(10) & "<option value='840!From the United States of America'>United States of America")
					while not rsDB.EOF
						Response.Write( chr(10) & "<option value='" & rsDB("countryCode") & "!From " & rsDB("country") & "'")
						if not isNull(rsDB("countryCode")) and not isNull(demog(2,1)) then
							if cStr(rsDB("countryCode")) = cStr(demog(2,1)) then Response.Write(" selected")
						end if
						Response.Write(">" & rsDB("country"))
						rsDB.MoveNext
					wend
				end if
				rsDB.Close
      %></select></p></td>
  </tr>
  <tr>
	<td colspan="3" height="34" valign="bottom"><p><strong><font color="#0000ff">4.&nbsp;</font>Race / Ethnicity:</td>
  </tr>
  <tr>
	<td height="25"><input type="hidden" name="race" value><!-- old field name : changed 3/12/2003 --></td>
	<td><input type="checkbox" name="race1" id="race1" value="American Indians" <%if demog(33,1) then Response.Write(" checked")%>> <label for="race1">American Indian</label></td>
	<td><input type="checkbox" name="race2" id="race2" value="Alaskan Natives" <%if demog(34,1) then Response.Write(" checked")%>> <label for="race2">Alaskan Native</td>
  </tr>
  <tr>
	<td height="34"></td>
	<td><input type="checkbox" name="race3" id="race3" value="Blacks, not of Hispanic origin" <%if demog(35,1) then Response.Write(" checked")%>> <label for="race3">Black, not of Hispanic Origin</td>
    <td><input type="checkbox" name="race4" id="race4" value="Asians or Pacific Islanders" <%if demog(36,1) then Response.Write(" checked")%>> <label for="race4">Asian or Pacific Islander</td>
  </tr>
  <tr>
	<td height="34"></td>
	<td><input type="checkbox" name="race5" id="race5" value="Hispanics / Spaniards" <%if demog(37,1) then Response.Write(" checked")%>> <label for="race5">Hispanic / Spanish</td>
    <td><input type="checkbox" name="race6" id="race6" value="Whites, not of Hispanic origin" <%if demog(38,1) then Response.Write(" checked")%>> <label for="race6">White, Not of Hispanic Origin</td>
  </tr>
</table>
</center></div>
  
<div align="center"><center>
<table class='fontMed' width="<%=tableWidth%>" cellspacing="0" cellpadding="0" border="0">
  <tr>
	<td>
<%
		Response.Write("<p><strong><font color='#0000FF'>5.&nbsp;</font>Current Marital Status:&nbsp;</strong>&nbsp;&nbsp;")
		Response.Write("<select class='editFormSelectFieldFormatShort' name='marital_status' size='1'>" & chr(10))
		Response.Write("<option value=''>- Not used</option>" & chr(10))
		Response.Write("<option value='1!Never Married'" & q5a & ">Never Married</option>" & chr(10))
		Response.Write("<option value='2!Married'" & q5b & ">Married</option>" & chr(10))
		Response.Write("<option value='3!Remarried'" & q5c & ">Remarried</option>" & chr(10))
		Response.Write("<option value='4!Separated'" & q5d & ">Separated</option>" & chr(10))
		Response.Write("<option value='5!Divorced'" & q5e & ">Divorced</option>" & chr(10))
		Response.Write("<option value='6!Widowed'" & q5f & ">Widowed</option></select></p>" & chr(10))
		
		Response.Write("<p><strong><font color='#0000FF'>6.&nbsp;</font>Number of Children:</strong>&nbsp;&nbsp;" & chr(10))
		Response.Write("<select class='editFormSelectFieldFormatShort' name='children' size='1'>" & chr(10))
		Response.Write("<option value=''" & q6x & ">- Not used</option>" & chr(10))
		Response.Write("<option value='0!No children'" & q6a & ">0</option>" & chr(10))
		Response.Write("<option value='1!One child'" & q6b & ">1</option>" & chr(10))
		Response.Write("<option value='2!Two children'" & q6c & ">2</option>" & chr(10))
		Response.Write("<option value='3!Three children'" & q6d & ">3</option>" & chr(10))
		Response.Write("<option value='4!Four children'" & q6e & ">4</option>" & chr(10))
		Response.Write("<option value='5!Five or more children'" & q6f & ">5 or more</option></select></p>" & chr(10))

%>
      <p><strong><font color="#0000ff">7.&nbsp;</font>Completed Years of Education:&nbsp;</strong>
        <select class='editFormSelectFieldFormatShort' name="completed_education" size="1">
<%			Response.Write("		<option value=''>- Not used</option>" & chr(10))
			for c = 6 to 20
				Response.Write("		<option value='" & c & "!" & c & " years of education'")
				if c = demog(6,1) then Response.Write(" selected")
				Response.Write(">" & c & chr(10))
			next%>
			<option value="21!21+ years of education"<%if demog(6,1)="21" then Response.Write(" selected")%>>
		</select><small>&nbsp;(e.g., 12 = high school graduate)</small><br>&nbsp;</p>
      </td>
    </tr>
  </table>
  </center></div>
  
  <div align="center"><center>
  <table class='fontMed' width="<%=tableWidth%>" cellspacing="0" cellpadding="0" border="0">
    <tr>
      <td width="<%=tableWidth%>" colspan="3" height="30"><strong><font color="#0000ff">8.&nbsp;</font>Highest Degree Currently Held:&nbsp;&nbsp;&nbsp;<img src="../images/nav_dot.gif" width="10" height="18">&nbsp;</strong><a href="javascript:clearHighDegree()" class="linkMed">Clear</a></td>
    </tr>
    <tr>
      <td width="200" height="25"></td>
      <td width="200" height="25"><input type="radio" name="highest_degree" value="1!High school degree" <%=q8a%>>High School</td>
      <td width="200" height="25"><input type="radio" name="highest_degree" value="5!Ph.D/LLD" <%=q8e%>>Ph.D/LLD</td>
    </tr>
    <tr>
      <td height="25"></td>
      <td><input type="radio" name="highest_degree" value="2!AA/AA RN" <%=q8b%>>AA/AA RN</td>
      <td><input type="radio" name="highest_degree" value="6!MD/DDS/DVM" <%=q8f%>>MD/DDS/DVM</td>
    </tr>
    <tr>
      <td height="25"></td>
      <td><input type="radio" name="highest_degree" value="3!BA/BS/AB/BS RN" <%=q8c%>>BA/BS/AB/BS RN</td>
      <td><input type="radio" name="highest_degree" value="4!MA/MS/MBA/LLB/JD" <%=q8d%>>MA/MS/MBA/LLB/JD</td>
    </tr>
    <tr>
      <td height="25"></td>
      <td colspan="2"><input type="radio" name="highest_degree" value="7!Other degree" <%=q8g%>>Other</td>
    </tr>
    <tr>
      <td width="<%=tableWidth%>" colspan="3">&nbsp;</td>
    </tr>
<%

	editSelect = " selected"
	newSelect = ""
	if compositeID = 0 then
		editSelect = ""
		newSelect = " selected"
	end if

'	degree field		
	Response.Write("<tr><td width='" & tableWidth & "' colspan='3' height='25' class='formField'><strong><font color='#0000FF'>9.&nbsp;</font>Field in Which Highest Degree Was Earned:</strong><br>")
	Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;<select class='editFormSelectFieldFormat' name='degree_field' size='1' size='30'>" & chr(10))
	Response.Write("<option value=''>- College degree not used")

	if not isNumeric(demog(10,1)) then demog(10,1) = 2
	SQL = "SELECT degree_field.field, degree_field.fieldCode FROM codes.degree_field ORDER BY field"
	rsDB.Open SQL, codesConn,0,1
	while not rsDB.EOF
		Response.Write( chr(10) & "<option value='" & rsDB("fieldCode") & "!College degree: " & rsDB("field") & "'")
		if int(rsDB("fieldCode")) = int(demog(8,1)) then Response.Write(editSelect)
		Response.Write(">" & rsDB("field"))
		rsDB.MoveNext
	wend
	Response.Write("</select>" & chr(10))

'	MAJOR2
	Response.Write("<tr><td colspan='3' height='25' class='formField'><br>")
	Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;<select class='editFormSelectFieldFormat' name='MAJOR2' size='1' size='30'>" & chr(10))
	Response.Write("<option value=''>- Minor or second degree not used" & chr(10))
	Response.Write("<option value='104'>- No second degree")

	rsDB.moveFirst
	while not rsDB.EOF
		Response.Write( chr(10) & "<option value='" & rsDB("fieldCode") & "!Second degree: " & rsDB("field") & "'")
		if int(rsDB("fieldCode")) = int(demog(9,1)) then Response.Write(editSelect)
		Response.Write(">" & rsDB("field"))
		rsDB.MoveNext
	wend
	Response.Write("</select></td></tr>" & chr(10))
	rsDB.Close
	Set rsDB = Nothing
	
	Response.Write("<tr><td width='" & tableWidth & "' colspan='3' height='25'></td></tr>")
'	current student status	
	Response.Write ("<tr><td width='200' height='25' class='formField'><strong><font color='#0000FF'>10.&nbsp;</font>Current Student Status</strong>:&nbsp;</td><td width='400' colspan='2' height='25'>" & chr(10))
	Response.Write ("  <select class='editFormSelectFieldFormat' name='student_status'>" & chr(10))
	Response.Write ("	<option value=''>- Not used" & chr(10))
	Response.Write ("	<option value='1!Full-time student'" & q10a & ">Full-Time Student" & chr(10))
	Response.Write ("	<option value='2!Part-time student'" & q10b & "" & adminUser & ">Part-Time Student" & chr(10))
	Response.Write ("	<option value='3!Not a student'" & q10c & ">Not a Student at This Time" & chr(10))
	Response.Write ("  </select></td></tr>" & chr(10))
		
	Response.Write("<tr><td width='" & tableWidth & "' height='25' colspan='3'></td></tr>")
	Response.Write("</table></center></div>")
	
	Response.Write("<div align='center'><center><table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='" & tableWidth & "'>")
'	Work History
	Response.Write("<tr><td colspan='4' width='" & tableWidth & "' height='25' class='formField'><strong><font color='#0000FF'>11.&nbsp;</font>Work History:&nbsp;Ever Employed Outside the Home? </strong>&nbsp;&nbsp; <input type='radio' name='work_history' value='1!Never worked outside the home'" & q12n & ">No&nbsp;&nbsp; <input type='radio' name='work_history' value='2!Has worked outside the home'" & q12y & ">Yes&nbsp;&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:clearWork()' class='linkMed'>Clear</a></td></tr>")
	Response.Write("<tr><td width='300' align='right' colspan='2' height='25'>Total Years Worked Part-Time:&nbsp;</td><td width='300' colspan='2' height='25'><input type='text' class='editFormTextFormatScores' name='part_time' size='2' value='" & demog(24,1) & "'></td></tr>")
	Response.Write("<tr><td align='right' colspan='2' height='25'>Total Years Worked Full-Time:&nbsp;</td><td colspan='2' height='25'><input type='text' class='editFormTextFormatScores' name='full_time' size='2' value='" & demog(25,1) & "'></td></tr>")
	Response.Write("<tr><td width='" & tableWidth & "' align='right' height='25' colspan='4'></td></tr>")
'	Current Occupational Status
	Response.Write("<tr><td width='" & tableWidth & "' align='left' colspan='4' height='25' class='formField'><strong><font color='#0000FF'>12.&nbsp;</font>Current Occupational Status:&nbsp;</strong>&nbsp;&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:clearOcc()' class='linkMed'>Clear</a></td></tr>")
	Response.Write("<tr><td width='180' align='right' height='25'>Employed Full-Time:&nbsp;</td><td width='120' align='left' height='25'><input type='radio' name='employed_full_time' value='2!Currently employed full-time'" & q12_15y & ">Yes &nbsp; <input type='radio' name='employed_full_time' value='1!Not currently employed full-time'" & q12_15n & ">No</td>" & chr(10))
	Response.Write("<td width='180' align='right' height='25'>Retired:&nbsp;</td><td align='left' width='120' height='25'><input type='radio' name='retired' value='2!Retired'" & q12_16y & ">Yes&nbsp; <input type='radio' name='retired' value='1!Not retired'" & q12_16n & ">No</td></tr>" & chr(10))
	Response.Write("<tr><td align='right' height='25'>Employed Part-Time:&nbsp;</td><td align='left' height='25'><input type='radio' name='employed_part_time' value='2!Currently employed part-time'" & q12_17y & ">Yes &nbsp; <input type='radio' name='employed_part_time' value='1!Not currently employed part-time'" & q12_17n & ">No</td>" & chr(10))
	Response.Write("<td align='right' height='25'>Homemaker Part-Time:&nbsp;</td><td align='left' height='25'><input type='radio' name='homemaker_part_time' value='2!Part-time homemakers'" & q12_18y & ">Yes&nbsp; <input type='radio' name='homemaker_part_time' value='1!Not a part-time homemaker'" & q12_18n & ">No</td></tr>")
	Response.Write("<tr><td align='right' height='25'>Unemployed:&nbsp;</td><td align='left' height='25'><input type='radio' name='unemployed' value='2!Currently unemployed'" & q12_19y & ">Yes &nbsp; <input type='radio' name='unemployed' value='1!Not currently unemployed'" & q12_19n & ">No</td>" & chr(10))
	Response.Write("<td align='right' height='25'>Homemaker Full-Time:&nbsp;</td><td align='left' height='25'><input type='radio' name='homemaker_full_time' value='2!Full-time homemakers'" & q12_20y & ">Yes&nbsp; <input type='radio' name='homemaker_full_time' value='1!Not a full-time homemaker'" & q12_20n & ">No</td></tr>")
	Response.Write("<tr><td align='right' height='25'></td><td width='156' align='right' height='25'></td><td align='right' height='25'>Volunteer:&nbsp;</td><td align='left' height='25'><input type='radio' name='volunteer' value='2!Volunteers'" & q12_21y & ">Yes&nbsp; <input type='radio' name='volunteer' value='1!Not a volunteer'" & q12_21n & ">No</td></tr>")
%>
    <tr>
      <td width="<%=tableWidth%>" align="right" colspan="4" height="25"></td>
    </tr>
  </table>
  </center></div>
  
  <div align="center"><center>
  <table class='fontMed' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
    <tr>
      <td height="1" width="100"><img src='../images/spacer.gif' height="1" width="100"></td>
      <td height="1" width="200"><img src='../images/spacer.gif' height="1" width="200"></td>
      <td height="1" width="300"><img src='../images/spacer.gif' height="1" width="300"></td>
    </tr>
    <tr><!-- Level within work organization  -->
      <td height="36" colspan="3"><strong><font color="#0000ff">13.&nbsp;</font>Level Within Work Organization:</strong>&nbsp;&nbsp;&nbsp;<img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:clearLevel()" class="linkMed">Clear</a></td>
    </tr>

    <tr>
      <td height="25"></td>
      <td height="25"><input type="checkbox" name="levelWithinUM" value="1"<%if demog(39,1) then Response.Write(" checked")%>>Upper Management</td>
      <td height="25"><input type="checkbox" name="levelWithinPNS" value="4"<%if demog(42,1) then Response.Write(" checked")%>>Professional Non-Supervisory</td>
    </tr>
    <tr>
      <td height="25"></td>
      <td height="25"><input type="checkbox" name="levelWithinMM" value="2"<%if demog(40,1) then Response.Write(" checked")%>>Middle Management</td>
      <td height="25"><input type="checkbox" name="levelWithinSC" value="7"<%if demog(43,1) then Response.Write(" checked")%>>Secretarial / Clerical</td>
    </tr>
    <tr>
      <td height="25"></td>
      <td height="25"><input type="checkbox" name="levelWithinFLS" value="3"<%if demog(41,1) then Response.Write(" checked")%>>First-Line Supervisory</td>
      <td height="25"><input type="checkbox" name="levelWithinOther" value="8"<%if demog(44,1) then Response.Write(" checked")%>>Other</td>
    </tr>
    <tr>
      <td height="25" colspan="3"></td>
    </tr>
    <tr>
      <td height="25" colspan="3"><strong><font color="#0000ff">14.&nbsp;</font>Years at Present Organizational Level:&nbsp;</strong>
      <input type="text" class='editFormTextFormatScores' name="years_at_present" size="2" value="<%=demog(26,1)%>"></td>
    </tr>
    <tr>
      <td height="25" colspan="3"></td>
    </tr>
    <tr>
      <td height="25" colspan="2"><strong><font color="#0000ff">15.&nbsp;</font>Current (or Most Recent) Occupation:</strong></td>
      <td height="25"><input type="text" class='editFormTextFormatShort' name="current_occupation" size="4" value="<%=demog(27,1)%>">&nbsp;&nbsp;4 digit SOC&nbsp;<img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:openPopupWindow('../instruments/lookup_soc.asp',400,620);" class="linkMed">SOC lookup utility</a></td>
    </tr>
  <%
	if SOC_text <> "" then
		Response.Write("<tr><td></td><td></td><td>(" & SOC_text & ")</td></tr>" & chr(10))
	end if
  %>
    <input type="hidden" name="current_occupation_text" value="<%=SOC_text%>">
    <input type="hidden" name="codeTextF27" value>
    <tr>
      <td height="25" colspan="3"></td>
    </tr>
    <tr>
      <td height="25" colspan="3"><strong><font color="#0000ff">17.&nbsp;</font>If Employed, Type of Employer:&nbsp;</strong>&nbsp;&nbsp;&nbsp;<img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:clearEmp()" class="linkMed">Clear</a></td>
    </tr>
    <tr>
      <td height='26'></td>
      <td ><input type="radio" name="employer_type" value="1!Employed by the government" <%=q17a%>>Government</td>
      <td ><input type="radio" name="employer_type" value="5!Employed by an educational institution" <%=q17e%>>Educational Institution</td>
    </tr>
    <tr>
      <td height="25"></td>
      <td height="25"><input type="radio" name="employer_type" value="2!Employed by a large Corporation" <%=q17b%>>Large Corporation</td>
      <td height="25"><input type="radio" name="employer_type" value="6!Employed by a non-profit organization" <%=q17f%>>Non-Profit Organization <small>(Other Than Education)</small></td>
    </tr>
    <tr>
      <td height="25"></td>
      <td height="25"><input type="radio" name="employer_type" value="3!Employed by a Medium / Small Business" <%=q17c%>>Medium / Small Business</td>
      <td height="25"><input type="radio" name="employer_type" value="4!Self-employed" <%=q17d%>>Self-Employed</td>
    </tr>
    <tr>
      <td height="25"></td>
      <td height="25" width="500" colspan="2"><input type="radio" name="employer_type" value="7!Employed by an unlisted company" <%=q17g%>>Other</td>
    </tr>
    <tr>
      <td height="25" width="<%=tableWidth%>" colspan="3"></td>
    </tr>
    <tr>
      <td colspan="2"><strong><font color="#0000ff">18.&nbsp;</font>Employer's Field or Business&nbsp;:&nbsp;</strong></td>
      <td height="25"><input type="text" class='editFormTextFormatShort' name="naicsCode" maxlength='6' size="6" value="<%=demog(28,1)%>">&nbsp;&nbsp;6 digit NAICS&nbsp;<img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="javascript:openPopupWindow('../instruments/lookup_naics.asp',400,620);" class="linkMed">NAICS lookup utility</a></td>
    </tr>
  <%
	if NAICS_text <> "" then
		Response.Write("<tr><td></td><td></td><td>(" & NAICS_text & ")</td></tr>" & chr(10))
	end if
  %>
    <input type="hidden" name="employers_field_text" value="<%=NAICS_text%>">
    <input type="hidden" name="codeTextF28" value>
  <!--
    <tr>
	  <td colspan="3" align="center"><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="javascript:send();" class="linkMed">Build/rebuild the composite</a>&nbsp;<img src="../images/nav_dot.gif" width="10" height="18"><br><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="groups_display.asp?groupCode=<%=groupCode%>" target="main" class="linkMed">Exit Without Saving</a>&nbsp;<img src="../images/nav_dot.gif" width="10" height="18"><img src='../images/spacer.gif' width="250" height="1"><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="javascript:clear()" class="linkMed">Reset the data fields</a>&nbsp;<img src="../images/nav_dot.gif" width="10" height="18"></td>
    </tr>-->

  <tr>
    <td class='tableStyle2aDiv' colspan='<%=colSpan%>' align='center'>&nbsp;</td>
  </tr>
  <tr class='heading1'>
    <td colspan='<%=colSpan-1%>' height='26'><font class='fontHeading'><%=pageInfoExitHtml%></font></td>
    <td align='right'><%=pageInfoSaveHtml%></td>
  </tr>
</table>
</center></div>

</form>

<form method='post' action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">
	<input type='hidden' name='box1' value='<%=ID%>'>
</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
