<%
	Response.Buffer = true
	menuName = "cart"

%>

<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/functions_formatting.asp'-->
<!--#include virtual='/ssi/functions_extras.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "customer"
	frameName = "password"
	colSpan = 3
	
	pageTitle = "Account Profile Change Password"
	checkOutStep = 2
		
	if not session("memberAccess") and not session("passAccess") then Response.Redirect("account_login.asp?task=logout")
	
	ID = session("memberID")
	if not isNumeric(ID) or ID = "" then ID = Request.QueryString("ID")' account ID' 0 means this is a new record
	if not isNumeric(ID) or ID = "" then Response.Redirect("account_login.asp")
	accountID = ID
	Set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	if eCode = "" then ' no validation error - first time to page - set fields from db
'			+++++	Begin account variable retreival: 9/21/5
		SQL = "SELECT account.*, accountInfo.* FROM (records.account LEFT JOIN records.accountInfo ON account.ID=accountInfo.ID) WHERE account.ID=" & ID
'			Response.Write("<br>SQL=" & SQL )
		rsDB.Open SQL, recordsConn, 0,1
		if rsDB.BOF and rsDB.EOF then ' no account found
			rsDB.Close
			set rsDB = Nothing
			Response.Redirect( frameName & ".asp?msgCode=0&search=hold")
		end if
		
		activeRecord = rsDB("activeRecord")
				
		accountType = rsDB("accountType")
		proCatID = rsDB("proCatID")
			
		password = rsDB("password")
		rsDB.close

	
'			+++++	End account variable retreival

	end if ' if eCode = ""	

	
	pageInfo = "<b>Update your password here"
	
	
	onLoad = "document.editForm.newPassword.focus();"

	msgCode = Request.QueryString("msgCode")
	dim msgText(5)
	msgText(1) = "Please enter 8 to 32 characters for a password.<br>&nbsp;"
	msgText(2) = "enter 8 to 32 characters for a password.<br>&nbsp;"
	
	pageIconHtml = "<img src='../images/system/icon_system_intranet.gif' width='18' height='18' border='0'>"
	
	
%>

<html>
<head>
<!--#include virtual='/ssi/responsive/head3.asp'-->
<title><%=application("baseTitle")%><%=pageTitle%></title>
<script src="/Scripts/jquery.passwordstrengthverification.js"></script>

<script language="javascript">
<!--
	function send() {
		if (validate()) { document.editForm.submit(); }  // Submit form
	    return;
		}// send
	
	function validate() {
		form = document.editForm;
		
		return true;
		}// validate
		
//-->


$( document ).ready(function() {
	$('#newPassword').val('');
	$('#newPasswordConfirm').val('');
	$('#requirementsMetNewPass').val('');
});
</script>

<script src="../Scripts/jquery.passwordstrengthverification.js"></script>
<script src="../Scripts/generatePassword.js"></script>

<style>
	.editFormTextFormat {width: 180px;}
	.editFormSelectFieldFormat { 
	background-color: #eeeeee;
	font-family: arial, helvetica;
	font-size: 12px;
	width: 200px;
	border: 1px solid #6699CC;
	}


input {
    border:1px solid #ccc;
}
input:focus {
    border:1px solid #034d91;
}

#pswd_info {
    width:100%;
    padding:15px;
    font-size:.875em;
    border-radius:1px;
    box-shadow:0 1px 1px #333;
    border:1px solid #ddd;
}
#pswd_info2 {
    width:100%;
    padding:15px;
    font-size:.875em;
    border-radius:1px;
    box-shadow:0 1px 1px #333;
    border:1px solid #ddd;
}
#pswd_info h4,#pswd_info2 h4 {
    margin:0 0 10px 0;
    padding:0;
    font-weight:normal;
}
#pswd_info::before,#pswd_info2::before {
    content: "\25B2";
    position:absolute;
    top:-12px;
    left:10%;
    font-size:14px;
    line-height:14px;
    color:#ddd;
    text-shadow:none;
    display:none;
}
.invalid {
    background:url(../images/silkiconset/cross.png) no-repeat 0 50%;
    padding-left:22px;
    line-height:24px;
    color:#ec3f41;
}
.valid {
    background:url(../images/silkiconset/accept.png) no-repeat 0 50%;
    padding-left:22px;
    line-height:24px;
    color:#3a7d34;
}

ul, li {
    margin:0;
    padding:0;
    list-style-type:none;
}

#pswd_info2 {
    display:none;
}

</style>

</head>

<body onLoad="<%=onLoad%>">
<!--#include virtual='/ssi/navBarRC.asp'-->

<div class="container">

<div class="row">
	<div class="col-lg-12"><h1 class="page-header"><%=pageTitle%></h1>
<%
	msgCode = msgCode & ""
	if msgCode = "" then
		call displayValidationMsgNoErrors(msgCode,true) ' functions_extras.asp
	else
		call displayValidationMsg(msgCode,true) ' functions_extras.asp
	end if
%>  </div>
</div>

<div class="panel panel-default">
  <div class="panel-body">

<div class="row">

	<div class="col-lg-7">
		
		<form method='post' action='<%=frameName%>Update.asp?' id='editForm' name='editForm' class="form-horizontal">
		<input type='hidden' name='dateAdded' value="<%=dateAdded%>">
		<input type='hidden' name='task' value="<%=task%>">
		<input type='hidden' name='accountType' value='<%=accountType%>'>
		<input type='hidden' name='activeRecord' value='<%=activeRecord%>'>

  <div class="form-group">
    <label class="col-sm-3 control-label">New Password</label>
    <div class="col-sm-5">
		<input type="password" class="form-control" name="newPassword" id="newPassword" placeholder="">
    </div>
  </div>
  <div class="form-group">
    <label for="inputPassword" class="col-sm-3 control-label">Confirm Password</label>
    <div class="col-sm-5">
        <input type="password" name="newPasswordConfirm" id="newPasswordConfirm" class="form-control" placeholder="">
    </div>
  </div>

			<div class="text-center">
		    <button name="Generate Random Password" onClick="generatePassword()" class="btn btn-default btn-sm" type="button">Generate Random Strong Password</button>
		    <button name="Show Password" id="viewPassword" type="button" onClick="togglePasswordDisplay()" class="btn btn-default btn-sm">Show Password</button>

			</div>
			<hr>
			<p>This password is used to access the CLI Certified Associates' Resource Center. It is different than the password used by participants using an online Assessment.</p>
			<p><em>Never share your password with anyone. CLI staff will never ask you for your password.</em></p>
			<hr>
			<div class="text-center">
		    <input type="hidden" id="requirementsMetNewPass">
			<button onClick="submitForm()" class='btn btn-primary' value='Save Information' id='submit1' name='submit1'>Save Password</button>
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			<input type='button' class='btn btn-default' onClick="window.location.href='account_edit.asp'" value='Exit Without Saving' id='button2' name='button2'>
		    
		    <script type="text/javascript">
			function submitForm() {

				var requirementsMetNewPass = $('#requirementsMetNewPass').val()		
				var newPasswordConfirm1 = $("#newPasswordConfirm").val();
				var newPasswordConfirm2 = $("#newPassword").val();
			
				//validate the both password fields match
				if ( newPasswordConfirm1 ==  newPasswordConfirm2 ) {
					requirement5 = 1;			
				} else {
					requirement5 = 0;			
				}
				
				if (requirement5 == 1 && requirementsMetNewPass == 4) {
					$( "#editForm" ).submit();
				} else {
				alert("There is a problem with your password.  Please fix it and try again.");
				}
			};
			
			</script>
			</form>
			</div>
	</div>

	<div class="col-lg-3">
	    <div id="pswd_info">
		    <h4>New password must contain:</h4>
		    <ul>
		        <li id="length" class="invalid"><strong>8 - 32 characters</strong></li>
		        <li id="capital" class="invalid"><strong>One uppercase letter</strong></li>
		        <li id="letter" class="invalid"><strong>One lowercase letter</strong></li>
		        <li id="number" class="invalid"><strong>One number</strong></li>
		    </ul>
	    </div>

	    <div id="pswd_info2">
	    <h4><b>Confirm password</b> must meet the following requirements:</h4>
	    <ul>
	        <li id="match" class="invalid">Passwords <strong>must match</strong></li>
	    </ul>
	    </div>
	</div>

  </div>
</div>




</div>

<!--#include virtual='/ssi/responsive/footer.asp'-->

</div>
<script type="text/javascript">
$(document).ready(function(){
	$(".navPages").removeClass("active");
	$("#navPRFL").addClass("active");
});
</script>

</body>
</html>
