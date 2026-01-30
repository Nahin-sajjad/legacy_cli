<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "category"
	frameName = "category"
	tableWidth = 600
	colSpan = 3
	
	pageTitle = "Category Management"
	basePageTitle = "<a href='products.asp' class='linkHeading'>Products:</a>&nbsp;"

	eCode = Request.QueryString("eCode")
	ID = Request.QueryString("ID")
	if ID = "" or not isNumeric(ID) then Response.Redirect( frameName & ".asp?msgCode=1&search=hold")

	Set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	if ID > 0 then
		if eCode = "" then ' no error - first time to page - set fields from db
			SQL = "SELECT category.* FROM category WHERE catID = " & ID
			rsDB.Open SQL,productsConn,0,1
			if rsDB.BOF and rsDB.EOF then ' no account found
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect( frameName & ".asp?msgCode=0&search=hold")
			end if

			dateAdded = rsDB("dateAdded")
			if not isDate(dateAdded) then dateAdded = date()
			activeRecord = CBool(rsDB("activeRecord"))
						
			categoryName = rsDB("categoryName")
			keywords = rsDB("keywords")' <title> & <meta keyword> tags
			desc = rsDB("desc")' <meta description> tag
			
			rsDB.close
		end if ' if eCode = ""
		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<b><font class='fontMed'>Editing " & pageSingle & " #" & ID & ", " & categoryName & "</font></b>"
		pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
		viewAllHtml = "<br><img src='../images/system/icon_system_products_display.gif' width='18' height='18'>&nbsp;<a href='products.asp?search=yes&searchField=catID&searchText=" & ID & "' class='linkMed'>View all products in this " & pageSingle & "</a>"
		viewStoreHtml = "&nbsp;&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_category_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("itemListsFolder") & "/category_" & ID & ".asp',600,800);"" class='linkMed'>View the store front page for this " & pageSingle & "</a>"
		if not activeRecord then viewStoreHtml = "&nbsp;"
		
		else ' ID = 0 : new record
			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b><font class='fontMed'>Adding a new " & pageSingle & "</font></b>"
			if eCode = "" then ' set defaults
				categoryName = ""
				keywords = ""
				desc = ""
				dateAdded = date()
				activeRecord = true
			end if
	end if ' ID > 0
	
	pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"

	onLoad = "document.editForm.categoryName.focus();"
	if eCode <> "" then ' error - retrieve entered fields
		eCodeInfo = Request.Form("eCodeInfo")
		dateAdded = Request.Form("dateAdded")	
		activeRecord = Request.Form("activeRecord")
		categoryName = Request.Form("categoryName")
		keywords = Request.Form("keywords")
		desc = Request.Form("desc")
		
'		validation error codes
		dim eText(5) ' max of 9 codes allowed
			eText(1) = "Please enter a name for this category. ( min 8 chars.)"
			eText(2) = "Please enter &lt;title&gt; tag text for this category."
			eText(3) = "The &lt;title&gt; tag text you entered is " & eCodeInfo & " characters long.<br>Please limit it to 200 characters."
			eText(4) = "Please enter &lt;meta description&gt; tag text for this category."
			eText(5) = "The &lt;meta description&gt; tag text you entered is " & eCodeInfo & " characters long.<br>Please limit it to 250 characters."
			
		select case (right(eCode,1))
			case 1
				onLoad = "document.editForm.categoryName.focus();"
			case 2,3
				onLoad = "document.editForm.keywords.focus();"
			case 4,5
				onLoad = "document.editForm.desc.focus();"
		end select
	end if
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="javascript">
<!--
	function send() {
		if (validate()) {
			document.editForm.submit();  // Submit form
			}
		return;
		}

	function validate() {
		form = document.editForm;			
		// categoryName
		var categoryName = (form.categoryName.value)
		if ( categoryName.length < 3 ) {
			alert("Please enter a name for this category. ( min 3 chars.)");
			form.categoryName.focus();
			form.categoryName.select();
			return (false);
			}

		// keywords
		var keywords = (form.keywords.value)
		if ( keywords.length > 200 ) {
			alert("The <title> tag text you entered is " + keywords.length + " characters long.  Please limit it to 200 characters.");
			form.keywords.focus();
			form.keywords.select();
			return (false);
			}
			
		// desc
		var desc = (form.desc.value)
		if ( desc.length > 250 ) {
			alert("The <meta description> tag text you entered is " + desc.length + " characters long.  Please limit it to 250 characters.");
			form.desc.focus();
			form.desc.select();
			return (false);
			}
		return true;
		}
		
	function deleteRecord() {
		if (confirm("You are about to delete this <%=pageSingle%> and the action is permanent. Do you wish to proceed?")) {
			document.deleteForm.submit();
			}
		}// deleteRecord()		
//-->
</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 360px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 360px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="<%=onLoad%>" background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' border='0' cellspacing='0' cellpadding='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td width='205'><img src='../images/spacer.gif' width='205' height='1'></td>
    <td width='<%=tableWidth-205-195%>'><img src='../images/spacer.gif' width='<%=tableWidth-205-195%>' height='1'></td>
	<td width='195'><img src='../images/spacer.gif' width='195' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right'><%=pageInfoSaveHtml%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfo%><br><%=pageInfoDeleteHtml%><%=pageInfoExitHtml%><%=viewAllHtml%><%=viewStoreHtml%><br>&nbsp;</td>
  </tr>
  
<form method='post' action='<%=frameName%>_update.asp?ID=<%=ID%>' id='editForm' name='editForm'>
<%
	call displayValidationMsg(eCode,false) ' false = multiMessage: ../ssi/functions_extras.asp
%>
  <tr class='formField'>
    <td height='22'>&nbsp;Date added:&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><input type='hidden' name='dateAdded' value='<%=dateAdded%>'><%=dateAdded%>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<font class='formFieldReq'>* Required fields</font></td>
  </tr>
  <tr class='formField'>
	<td height='22'>&nbsp;Active category:&nbsp;</td>
	<td colspan='<%=colSpan-1%>'><input type='checkbox' name='activeRecord' value='true' <%if activeRecord then Response.Write(" checked")%>>Yes, display this <%=pageSingle%> to customers</td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Category name:&nbsp;<font class='formFieldReq'>*</font></td>
    <td colspan='<%=colSpan-1%>'><input type='text' class='editFormTextFormat' size='42' maxlength='100' name="categoryName" value='<%=categoryName%>'></td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Html page &lt;title&gt; tag:&nbsp;<br>&nbsp;<font class='fontSmall'>(Used in &lt;meta keywords&gt; tag also)</font>&nbsp;&nbsp;<br>&nbsp;(200 chars. max.)&nbsp;&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><textarea class='editFormTextAreaFormat' rows='4' name='keywords' cols='35' wrap='virtual'><%=keywords%></textarea></td>
  </tr>
  <tr>
    <td height='12' colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
  <tr class='formField'>
    <td height='22'>&nbsp;Html page&nbsp;&nbsp;<br>&nbsp;&lt;meta description&gt; tag:&nbsp;<br>&nbsp;(250 chars. max.)&nbsp;&nbsp;</td>
    <td colspan='<%=colSpan-1%>'><textarea class='editFormTextAreaFormat' rows='5' name='desc' cols='35' wrap='virtual'><%=desc%></textarea></td>
  </tr>
  <tr>
    <td class='tableStyle2aDiv' colspan='<%=colSpan%>' align='center'><img src='../images/spacer.gif' width="10" height="10"></td>
  </tr>
  <tr class='heading1'>
    <td colspan='<%=colSpan-1%>' height='26'><font class='fontHeading'><%=pageInfoExitHtml%></font></td>
    <td align='right'><%=pageInfoSaveHtml%></td>
  </tr>
</table>
</center></div>
  
<noscript>
  <p><div align='center'><center><input type='submit' value='Save Information' id='submit1' name='submit1'></center></div></p>
</noscript>

</form>

<form method='post' action='<%=frameName%>_update.asp?task=remove' id='deleteForm' name='deleteForm'>
	<input type='hidden' name='box1' value='<%=ID%>'>
</form>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
