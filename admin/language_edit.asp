<%
	Response.Buffer = true
	if session("translatorAccess") then
	  'allow language consultants access to page
	 else
		'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
		if not session("passAccess") then Response.Redirect("/admin/login.asp?task=logout")
	end if
codePage = 65001
Response.Charset = "utf-8"
%>

<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/functions_formatting.asp'-->
<!--#include virtual='/ssi/functions_extras.asp'-->

<%
	eCode = cInt(Request.QueryString("msgCode"))
	
'	+++++	Define page vars
	frameName = "language_edit"
	tableWidth = 800
	colSpan = 3
	
	pageTitle = "Administrative Area Language Management"
	
	pageIconHtml = "<img src='/images/system/icon_system_" & frameName & ".png' width='18' height='18' border='0'>"

dim language, page_id
langName = Request.QueryString("language")
page_id  = Request.QueryString("page_id")
translatorID = session("adminID")
Function langNameToID(languageName) 'get the lang_id for a language based on the language name
	langNameToIDSQL = "select * from languages where description = '" & languageName & "' "
	set rslangNameToID = Server.CreateObject("ADODB.Recordset")
	rslangNameToID.Open langNameToIDSQL, languageConn, 0, 1	
	Do While not rslangNameToID.EOF   'get language text
		langNameToID = rslangNameToID("lang_id")
		rslangNameToID.MoveNext
	Loop
	rslangNameToID.Close
end Function

function GetPath()
	query_string = request.ServerVariables("QUERY_STRING")
	if query_string <> "" then
		query_string = "?" & query_string
	end if
 
	GetPath = "https://" & request.ServerVariables("SERVER_NAME") & request.ServerVariables("URL") & query_string
end function

Function AlmostUniqueID()

  Randomize 
  for iCtr = 1 to 10
	sChar = Chr(Int((90 - 65 + 1) * Rnd) + 65)
  	sID = sID & sChar
  Next
  
  sID = sID & Month(Now) & Day(Now) & Year(Now) & Hour(Now) _
    & Minute(Now) & Second(Now)

  AlmostUniqueID = sID
End Function

'	+++++	Prepare status message if needed
		dim msgText(5) ' multiple message system : max of 9 codes allowed
		msgText(1) = "The translation field was empty, please try again."
		msgText(2) = "Your translation has been submitted to the system.  It will now be retranslated back to English by the second translator."
		msgText(3) = "Your retranslation back to English was a perfect match, this text block has been updated!"
		msgText(4) = "The retranslation back to English failed as it did not match the original source English."
		msgText(5) = "Woops, it looks like the other translator already submitted this translation before you refreshed the page.  Please scroll down and complete the next translation."
	

%>

<html>
<head>
<meta charset="utf-8">
<title><%=application("baseTitle")%><%=pageTitle%></title>
<link rel="stylesheet" href="/styles.css" type="text/css">
<!-- Latest compiled and minified CSS -->
<link rel="stylesheet" href="https://maxcdn.bootstrapcdn.com/bootstrap/3.3.5/css/bootstrap.min.css">

<!-- jQuery library -->
<script src="https://ajax.googleapis.com/ajax/libs/jquery/1.11.3/jquery.min.js"></script>

<!-- Latest compiled JavaScript -->
<script src="https://maxcdn.bootstrapcdn.com/bootstrap/3.3.5/js/bootstrap.min.js"></script>

<script type="text/javascript">
   function preventBack(){window.history.forward();}
    setTimeout("preventBack()", 0);
    window.onunload=function(){null};
</script>
<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 60px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 40px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 100px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}

div#screenshot {
/* you must include "div" for IE */
height: auto;
width:550px;
float:right;
clear:right;
border:none;
}

div#screenshot-header {
/* you must include "div" for IE */
height: auto;
width:550px;
float:right;
clear:right;
}

div#section-header {
/* you must include "div" for IE */
height: auto;
width:530px;
float:left;
clear:left;
}
body, p{
	font-family:'MS Sans Serif', Geneva, sans-serif;
}
h1,h2,h3,h4,h5,h6{
	font-family:'Trebuchet MS', Helvetica, sans-serif;
}
.btn-info{
	background-color:#ED575A;	
}
.btn-info.hover, .btn-info:hover{
	background-color:#F5383B;	
}
.btn-info.focus, .btn-info:focus{
	background-color:#F5383B;	
}
</style>
    <script type="text/javascript">
        $(function() {
            var offset = $("#screenshot").offset();
            var topPadding = 15;
            $(window).scroll(function() {
                if ($(window).scrollTop() > offset.top) {
                    $("#screenshot").stop().animate({
                        marginTop: $(window).scrollTop() - offset.top + topPadding
                    });
                } else {
                    $("#screenshot").stop().animate({
                        marginTop: 0
                    });
                };
            });
        });
    </script>

<script type="text/javascript">
	function showDivTranslator(divIdToShow,translatorNumber) {
	   document.getElementById('divTranslator' + translatorNumber +'_' + divIdToShow).style.display = "table";
	   document.getElementById('clickhere_' + divIdToShow).style.display = "none";
	   document.getElementById('textarea' + divIdToShow).focus();
	   document.getElementById('sectionDiv_' + divIdToShow).style.background = "#444444";
	   document.getElementById('sectionDiv_' + divIdToShow).style.color = "#444444";
	   document.getElementById('translateStatusText_' + divIdToShow).style.color = "#444444";
	}
	
	function cancelEdit(divIdToShow,translatorNumber) {
	   document.getElementById('divTranslator' + translatorNumber +'_' + divIdToShow).style.display = "none";
	   document.getElementById('clickhere_' + divIdToShow).style.display = "block";
	   document.getElementById('sectionDiv_' + divIdToShow).style.background = "#ffffff";
	   document.getElementById('translateStatusText_' + divIdToShow).style.color = "red";
	}
	
</script>
<script>
$(document).ready(function(){
    $(".btn-primary").click(function(){
        $(".collapse").collapse('toggle');
    });
    $(".btn-success").click(function(){
        $(".collapse").collapse('show');
    });
    $(".btn-warning").click(function(){
        $(".collapse").collapse('hide');
    });
});
</script>

<script type="text/javascript">
$(document).ready(function(){
	$( ".toggleFormatting" ).click(function() {
	  $( ".translationText" ).toggle();
	});
});

$(document).ready(function() {
    $('.submittedTranslation').keypress(function(key) {
        if(key.keyCode == 13) return false;
    });
});
</script>
</head>
<body>
<!--#include virtual='/ssi/banner_admin.asp'-->
<%

'Dim adoCon			'Holds the Database Connection Object
Dim rsevent10		'Holds the recordset for the records in the database
Dim strSQL1			'Holds the SQL query to query the database
Dim strSQL2			'Holds the SQL query to query the database
Dim strCount		'Holds the Recordset Count
Dim recCount		'Holds the Current Counter

'languagePath = Server.MapPath("/_private/language.mdb")
'languageConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & languagePath & ";"
Set rs_pages= Server.CreateObject("ADODB.Recordset")
Set rs_language_select= Server.CreateObject("ADODB.Recordset")
Set rs_language= Server.CreateObject("ADODB.Recordset")
Set rs_lang_en= Server.CreateObject("ADODB.Recordset")
Set rsLangLog= Server.CreateObject("ADODB.Recordset")
Set rsDB= Server.CreateObject("ADODB.Recordset")
Set rsDB1= Server.CreateObject("ADODB.Recordset")
Set rsDB2= Server.CreateObject("ADODB.Recordset")
Set rsDB3= Server.CreateObject("ADODB.Recordset")

strSQL2 = "SELECT * FROM languages WHERE description='"&langName&"'"
strSQL4 = "SELECT * FROM pages WHERE page_id='"&page_id&"'"

rs_pages.Open strSQL4, languageConn
screenshot = rs_pages("screenshot")
rs_pages.Close

rs_language.Open strSQL2, languageConn
Do While not rs_language.EOF

dim active_language
	active_language = rs_language("description")
rs_language.MoveNext
Loop
rs_language.Close



divIDNumber = 0 
strSQL1 = "SELECT section_code,page_id,active,lang_usa,lang_"&langName&",eng_"&langName&" FROM foreign_text WHERE page_id="&page_id&" and active=1 ORDER BY section_code"
rs_language_select.Open strSQL1, languageConn
update_count = 0
Do While not rs_language_select.EOF
	
	english_source = rs_language_select("eng_"&langName)
	section_code = rs_language_select("section_code")	
	
	
	strSQL3 = "SELECT section_code,page_id,lang_usa FROM foreign_text WHERE section_code='"& section_code &"' AND page_id="&page_id&" "
	rs_lang_en.Open strSQL3, languageConn
	Do While not rs_lang_en.EOF
		
		' generate html for language boxes
		lang_usa = rs_language_select("lang_usa")
		foreign_language_text = rs_language_select("lang_"&langName)
		
		outputBlock1 = outputBlock1 & "<div style='width:800px; display: block; margin:25px 0px !important; ' class='tableStyle2m' id='sectionDiv_"&divIDNumber&"'>"
		outputBlock1 = outputBlock1 & "<div style='padding:0px; display: block;'>"
		outputBlock1 = outputBlock1 & "<div style='text-align:left; float:left;'>Block: "&section_code&"</div>"
		outputBlock1 = outputBlock1 & "</div>"
		outputBlock1 = outputBlock1 & "<div style='text-align:right; float:right;'>Language: " & active_language & "</div>"
		outputBlock1 = outputBlock1 & "<div style='display:table; clear:both;'>"
		outputBlock1 = outputBlock1 & "<div style='padding:10px; text-align:left;'>"

		' check to see if this block of text has been translated to a foreign language from English,
		' and if so, does the current translation match the current language USA text
		update_required = 0 'reset at start of each loop
		if isNULL(english_source) then
			update_required = 1
		end if
		
		if english_source = "" then
			update_required = 1
		end if
		
		if isNULL(lang_usa) then
			update_required = 1
		end if
		
		if lang_usa = "" then
			update_required = 1
		end if
		
		if isNULL(foreign_language_text) then
			update_required = 1
		end if
		
		if foreign_language_text = "" then
			update_required = 1
		end if
		
		if english_source <> lang_usa Then
			update_required = 1
		end if
		
		update_count = update_required + update_count
		
		if update_required = 0 Then ' This block of text is fine and does not need to be translated
			outputBlock1 = outputBlock1 & "This translation text is current and no updates are needed."
			outputBlock1 = outputBlock1 & "<br><br>Original English:"
			outputBlock1 = outputBlock1 & "<div id='text1_" & divIDNumber & "''>" & english_source & "</div>"
			outputBlock1 = outputBlock1 & "<br>"&active_language&" translation:<br>"
			outputBlock1 = outputBlock1 & "<div id='text2_"&divIDNumber&"' >" & foreign_language_text & "</div>"

	else	' An update is required to this block of text.  We will check soon (after next step)  
			' if the update is required by translator 1 or translator 2.  

	
	'We need to now check the stage of its translation.
	langID = cStr(langNameToID(langName))
	translatorOneOutput = ""
	translatorTwoOutput = ""
	historyOutput = ""
	
	' make sure there is a log entry in the activeTranslation table for this item
	' if not, create one
	strSQL6 = "SELECT * FROM translationsactive WHERE "
	strSQL6 = strSQL6 & "sectionCode='" & section_code & "' and "
	strSQL6 = strSQL6 & "lang_id = '" & langID & "' "
	rsLangLog.Open strSQL6, languageConn, 1, 3
	If rsLangLog.BOF And rsLangLog.EOF Then
		if ( rs_language_select("active") = 1 ) then
					rsLangLog.Addnew
					rsLangLog("sectionCode") = section_code
					rsLangLog("lang_id") = langID
					rsLangLog("english1") = rs_language_select("lang_usa")
					rsLangLog("caseID") = AlmostUniqueID & AlmostUniqueID
					rsLangLog.Update
		end if
	end if
	rsLangLog.Close
	
	
	
	' Begin translator 1
	strSQL5 = "SELECT * FROM translationsactive WHERE "
	strSQL5 = strSQL5 & "sectionCode='" & section_code & "' and "
	strSQL5 = strSQL5 & "lang_id = '" & langID & "' and "
	strSQL5 = strSQL5 & "translator1ID IS NULL "
	strSQL5 = strSQL5 & "ORDER BY sectionCode"
	rsLangLog.Open strSQL5, languageConn, 0, 1
	Do While not rsLangLog.EOF   'get language text
'		translatorOneOutput = "<div style='color:red;' id='translateStatusText_" & divIDNumber & "'>This text needs to be translated from <strong>English to " & langName & "</strong>.</div><br>"
'		translatorOneOutput = translatorOneOutput & "<input type='button' name='asdf' value='Click here to translate the text' id='clickhere_"&divIDNumber&"' onclick=showDivTranslator('" & divIDNumber & "','1')>"
'	translatorOneOutput = " "
		transNum = "1" '1st translator
		formTextToTranslate1 = rsLangLog("english1")	
		activeID = rsLangLog("ID")
		caseID = rsLangLog("caseID")
		rsLangLog.MoveNext
	Loop
	rsLangLog.Close
	
	'End translator 1

	' Begin translator 2
	strSQL5 = "SELECT * FROM translationsactive WHERE "
	strSQL5 = strSQL5 & "sectionCode='" & section_code & "' and "
	strSQL5 = strSQL5 & "lang_id = '" & langID & "' and "
	strSQL5 = strSQL5 & "translator1ID IS NOT NULL and "
	strSQL5 = strSQL5 & "translator2ID IS NULL "
	strSQL5 = strSQL5 & "ORDER BY sectionCode"
	rsLangLog.Open strSQL5, languageConn, 0, 1
	Do While not rsLangLog.EOF   'get language text
'		translatorTwoOutput = "<div style='color:red;' id='translateStatusText_" & divIDNumber & "'>This text needs to be translated from <strong>" & langName & " to English</strong>.</div>"
'		translatorTwoOutput = translatorTwoOutput & "<input type='button' name='asdf' value='Click here to translate the text' id='clickhere_"&divIDNumber&"' onclick=showDivTranslator('" & divIDNumber & "','2')>"
'	translatorTwoOutput = " "
		trans1 = rsLangLog("translator1ID")
		transNum = "2" '2nd translator
		formTextToTranslate2 = rsLangLog("foreign")
		activeID = rsLangLog("ID")
		caseID = rsLangLog("caseID")	
		if 	Cstr(trans1) = Cstr(translatorID) then '
			translatorTwoOutput = "<div id='translateStatusText_" & divIDNumber & "'>This block of text is awaiting translation from the second translator.</div>"
		end if	
		rsLangLog.MoveNext
	Loop
	rsLangLog.Close

	'End translator 2

	rsDB2.Open "SELECT * FROM translationsLog WHERE caseID = '" & caseID & "' ORDER BY ID desc ", languageConn, 0, 1
	Do While not rsDB2.EOF 
	
		translator1ID = rsDB2("translator1ID")
		translator2ID = rsDB2("translator2ID")
	
		rsDB3.Open "SELECT firstName,lastName,email FROM users WHERE ID = " & translator1ID & " ", adminConn, 0, 1
		if not rsDB3.BOF and not rsDB3.EOF then
			translator1Name = rsDB3("firstName") & " " & rsDB3("lastName")
			translator1email = rsDB3("email")
		end if
		rsDB3.Close
		rsDB3.Open "SELECT firstName,lastName,email FROM users WHERE ID = '" & translator2ID & "' ", adminConn, 0, 1
		if not rsDB3.BOF and not rsDB3.EOF then
			translator2Name = rsDB3("firstName") & " " & rsDB3("lastName")
			translator2email = rsDB3("email")
		end if
		rsDB3.Close

		historyOutput = historyOutput & "<div style='background-color: #f5f5f5;margin:10px 0px 40px 0px; padding:5px; border:1px solid #ddd;display:table;width:48%;float:left;clear:both;'><h5 style='margin:5px;color:#666;'>Translation to " & langName & "<br>by " & translator1Name  & "<br>&lt;" & translator1email & "&gt;</h5><div style='border-top:1px solid #ddd;'><p style='line-height:26px;margin-top:5px;'>" & rsDB2("foreign") & "</p></div><div style='border-top:1px solid #ddd;color:#666;'><h5 style='margin-bottom:0px;'>NOTES</h5><p>" & rsDB2("translator1Notes") & "</p></div></div>"
		historyOutput = historyOutput & "<div style='background-color: #fff;margin:10px 3px 0px 7px; padding:0px; border:0px solid red;display:table;width:1%;float:left;'><br><br><br>&rarr;</div>"
		if isNull(rsDB2("translator2ID")) then
		else
			historyOutput = historyOutput & "<div style='background-color: #f5f5f5;margin:10px 0px 0px 0px; padding:5px; border:1px solid #ddd;display:table;width:48%;float:right;'><h5 style='margin:5px;color:#666;'>Retranslation to English<br>by " & translator2Name  & "<br>&lt;" & translator2email & "&gt;</h5><div style='border-top:1px solid #ddd;'><p style='line-height:26px;margin-top:5px;'>" & rsDB2("english2") & "</p></div><div style='border-top:1px solid #ddd;color:#666;'><h5 style='margin-bottom:0px;'>NOTES</h5><p>" & rsDB2("translator2Notes") & "</p></div></div>"
		end if
	
	rsDB2.MoveNext
	Loop
	rsDB2.Close

		
	if (transNum = "1") then
		formLang1 = "English"
		formLang2 = active_language
		formTextToTranslate = formTextToTranslate1
		outputBlock1 = outputBlock1 &  translatorOneOutput
	else
		formLang1 = active_language
		formLang2 = "English"		
		formTextToTranslate = formTextToTranslate2
		outputBlock1 = outputBlock1 &  translatorTwoOutput
	end if
	
	if (translatorTwoOutput = "") then
		if isNULL(formTextToTranslate) then
		else
			formTextToTranslateFormatted = replace(formTextToTranslate, " ", " &#x25AA; ")
		end if
		outputBlock1 = outputBlock1 & "<div id='divTranslator" & transNum & "_" & divIDNumber & "' style='display:table; border:0px solid red;margin:10px 0px; padding:0px; background:#fff; color:#000; width:750px;'>"
		outputBlock1 = outputBlock1 & "<div style='float:left; display:table; width:750px;'><form method='post' action='"&frameName&"_update.asp' ID='editForm' name='editForm"&divIDNumber&"'>Please translate the text in the green box below from <strong>"&formLang1&" to "&formLang2&"</strong>. You should only include punctuation if it is applicable and matches what is displayed in the green box.  ONLY INCLUDE the direct translation for what appears in the green box -- NOTHING ELSE. Every single character must match (capitalizations, spaces, periods, commas, etc); otherwise, the retranslation attempt will fail.<br><br><button class='toggleFormatting' type='button'>Show Space Indicators ( &#x25AA; ) Between Characters</button><br>"
		outputBlock1 = outputBlock1 & "<div class='translationText' id='translationText_" & divIDNumber & "'>" & formTextToTranslate & "</div>"
		outputBlock1 = outputBlock1 & "<div class='translationText' id='translationText_" & divIDNumber & "' style='display: none'>" & formTextToTranslateFormatted & "</div><div style='width:100%; clear:both; float:left;background-color:#eee;padding:3px;'><textarea name='submittedTranslation' class='submittedTranslation' id='textarea"&divIDNumber&"' style='padding:5px; width:100%; height:150px; font-size:16px; font-weight:bold; color:#000000;' placeholder='" & formLang2 &" text goes here...'></textarea><p style='margin:0px;color:#666;'>Line breaks are not allowed.</div><div style='width:50%; clear:both; float:right; background-color:#eee;padding:3px;'><textarea name='submittedTranslatorNotes' id='note"&divIDNumber&"' style='padding:0px; width:100%; font-size:14px; color:#000000; height:100px;' placeholder='Notes'></textarea><p style='margin:0px;color:#666;'>If necessary, place any notes you would like to save for this translation attempt here.  These notes will be viewable by the other translator and will be used to assist him/her in translating the "&langName&" back to English..</div><div style='clear:both; width:100%;'><input name='update_submit' type='hidden' value='1'><input name='section_code' type='hidden' value='"&section_code&"'><input name='formTextToTranslate' type='hidden' value='"&formTextToTranslate&"'><input name='langID' type='hidden' value='"&langID&"'><input name='langName' type='hidden' value='"&langName&"'><input name='translatorNum' type='hidden' value='"&transNum&"'><input name='page_id' type='hidden' value='"&page_id&"'><input name='translatorID' type='hidden' value='"&translatorID&"'><input name='translatorName' type='hidden' value='"&session("adminFullName")&"'><input name='activeID' type='hidden' value='"&activeID&"'><input name='caseID' type='hidden' value='"&caseID&"'><input type='button' value='Submit' onclick='send"&divIDNumber&"()'></div></form></div>"
	
		if historyOutput <> "" then 
			outputBlock1 = outputBlock1 & "<button  type='button' class='btn btn-info' data-toggle='collapse' data-target='#historyDiv"& divIDNumber & "'>Previous Translation Attempts</button>" 'begin history div
			outputBlock1 = outputBlock1 &  "<div id='historyDiv" & divIDNumber & "' class='collapse' style='border-left:1px solid #efefef;height:auto;margin-top:5px; background-color:#fff;padding-left:5px;'><div style='width:100%; border:0px solid #ccc;display:table;padding:5px;'>This block of text was unsuccessfully translated.  This is a log of the previously failed translation attempts.  Both translators should review these attempts in order to agree on an exact match." & historyOutput & "</div></div>"
			outputBlock1 = outputBlock1 &  "</div></div>" 'end history div
		end if
		
		outputBlock1 = outputBlock1 &  "</div>"

	end if
	%>
	<script type="text/javascript">



function send<%=divIDNumber %> () {
	if (window.confirm ("Are you sure you want to proceed?")) {
		document.editForm<%=divIDNumber %>.submit();  // Submit form
		}
return;
}// send
	</script>
	<%
	end if
	outputBlock1 = outputBlock1 & "</div>"
	outputBlock1 = outputBlock1 & "</div>"
	outputBlock1 = outputBlock1 & "</div>"
	rs_lang_en.MoveNext
	Loop
	rs_lang_en.Close
			
	divIDNumber = divIDNumber + 1 'inc record count
				
	rs_language_select.MoveNext
Loop
	Set rs_lang_en = Nothing
langName = LCase(langName)
rs_language_select.Close

%>

<div style="width:<%=tableWidth%>; margin:0 auto;">
<table class="tableStyle1a" cellpadding="0" cellspacing="0">
  <tr class="heading1">
	<td width="<%=tableWidth-20%>"><img src="/images/spacer.gif" width="<%=tableWidth-20%>" height="1"></td>
	<td width="20"><img src="/images/spacer.gif" width="20" height="1"></td>
  </tr>
  <tr class="heading1">
    <td align="left" height="26"><%=pageTitle%></td>
    <td align="right"><%=pageIconHtml%></td>
  </tr>
  <tr>
    <td align="left" height="26" colspan="2">Translator: <%=session("adminFullName")%>, Assigned Language: <%=session("translatorLanguage")%></td>
  </tr>
</table>
<a href="languages.asp" style="text-align:left;" class="linkMed">&#60;&#60;Return to Languages home</a>
</div>
<div style="width:800px; display:table; margin:0 auto; position:relative;">
	<%
        response.Write("<div style='text-align:center; padding:10px; font-weight:bold;'>")
'        call displayMsg(msgText) ' functions_record_display
		if eCode = 1 OR eCode = 4 OR eCode = 5 then call displayValidationMsg(eCode,true) ' false = multiMessage: ../ssi/functions_extras.asp
		if eCode = 2 then call displayMsg(msgText(2))
		if eCode = 3 then call displayMsg(msgText(3))
        response.Write("</div>")
'        end if
		

    %>
    <div style="display:table;">
    <p>
    <%
	rs_language_select.CursorLocation = 3
        rs_language_select.Open strSQL1, languageConn,1,3
        num_records = rs_language_select.RecordCount
        dim updateColor
        if(update_count)=0 Then
            updateColor = "green"
            else
            updateColor = "red"
        end if
		response.Write("")
        rs_language_select.Close
    %>
	<p class="fontMed" style="line-height:22px;">Listed below are blocks of text for a certain area of the website.  <span style='color: <%=updateColor%>'><%=update_count%></span> out of a total of <%=num_records%> blocks on this page need to be translated.  Please review the following instructions, and if you have any questions &mdash; techinical or procedural &mdash; please do not hesitate to contact CLI.
	<ul class="fontMed" style="line-height:22px;">
    <li>The translation system works with two translators. One translator translates a block of text from English to <%=langName%>, and a second translator retranslates that <%=langName%> back to English. If the retranslation matches the English from the original translation, then the translation attempt has succeeded.</li>
    <li>The English versions that are compared (source and retranslation) must be identical, including all punction and styling (capitalizations, spaces, periods, commas, etc). Every single character must match, otherwise the retranslation attempt will fail.</li>
    <li>If the original English text DOES NOT perfectly match the English-retranslation, the translation has failed. If a translation attempt fails, the block of text  must go through the translation/retranslation process again.</li>
    <li>Each time a retranslation attempt fails, the details of the translation attempt are logged. The log is available for both of the translators to review when they attempt to translate the block again. The purpose of making this log available is to help the translators understand the differences in each others' translations, with the goal of the translators completing a successful translation. The translation log can be found for each block when you click the 'Click here to translate this text' button.</li>
    <li>Some blocks may need to be translated from <%=langName%> to English, and others will need to be translated from English to <%=langName%>.  The system will indicate which language it is expecting.</li>
    </ul>
   <p class="fontLarge"><strong> To encapsulate all of the instructions above: if a block of text needs to be translated and is eligible to be translated by you, then do so; the system will not allow you to translate the wrong items.</strong></p>
  </div>
    <div class="tableStyle1a" id="section-header">
    <h2 align="center">Edit Sections</h2>
    </div>
<!--    <div class="tableStyle1a" id="screenshot-header">
    <h2 align="center">Screenshot</h2>
    </div>
    <div class="tableStyle1a" id="screenshot">
    <img style="max-width:100%" src="language/images/<%=screenshot%>">
    </div>-->
    <div style="width:800px; display: table;">
        <div class="tableStyle1a"  style="margin:0 auto;">
            <% 	if newRecord = "1" then ' at least one new record was added
					response.Redirect(GetPath) 'reload the page so it can be rebuilt with the new record(s) added
				else 'no new records added to translationsactive table
					response.Write(outputBlock1 & outputBlock2 & outputBlock3) 'output the content of the page
				end if
				
			 %>
        </div>
    </div>
</div>


<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
