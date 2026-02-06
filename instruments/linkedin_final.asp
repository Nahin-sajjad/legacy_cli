<%
	dim qmsg, emsg
	qmsg = Request.QueryString("qmsg") & ""	'application message returned from linkedin login
	emsg = Request.QueryString("emsg") & ""	'error message returned from linkedin login
	
	dim maxEmployers
	maxEmployers = 5
%>

<script language='JavaScript'>
<!--
	
	function sortColumn( sortByField ) { // 1/20/2005
		if (document.searchForm.sortBy.value == sortByField ) {// sort by same column 
			if (document.searchForm.lowHigh.value == 'true' ) {
				document.searchForm.lowHigh.value = 'false';
				} else { document.searchForm.lowHigh.value = 'true'	}
			} else {// reset column sort to Ascending
				document.searchForm.lowHigh.value = 'true';
			}
		
		document.searchForm.sortBy.value = sortByField;
		document.searchForm.submit();
		}

//-->
</script>

<!-- From ssi/display_funtions-->

<script language='JavaScript'>
<!--

//	help popup window
	var GlossaryWindow
	function openGlossaryWindow(term) {
		if (!GlossaryWindow || GlossaryWindow.closed) {
			GlossaryWindow=window.open( 'kb/glossary.asp?term=' + term ,'glossary','scrollbars,resizable,height=500,width=640' );
			if (!GlossaryWindow.opener) {
				GlossaryWindow.opener = window;
				}
			} else {
				GlossaryWindow.location.href = 'kb/glossary.asp?term=' + term; // pass in ID to the same window
				GlossaryWindow.focus();
			}
		}

//	popup_table editor window
	var updateTableWindow
	function updateTable(tableName,windowWidth,windowHeight) {

		var pageName = 'popup_table_display.asp?tableName=' + tableName;
		
		if (!updateTableWindow || updateTableWindow.closed) {
			updateTableWindow=window.open( pageName ,'popup_table','scrollbars,height=' + windowHeight + ',width=' + windowWidth );
			if (!updateTableWindow.opener) {
				updateTableWindow.opener = window;
				}
			} else {
				updateTableWindow.location.href = pageName; // pass in ID to the same window
				updateTableWindow.focus();
			}
		}

//-->
</script>
<script src="https://ajax.aspnetcdn.com/ajax/jquery.validate/1.15.0/jquery.validate.js"></script>

<!-- delete_selected 1.3 11/2/2001 -->
<script language='JavaScript'>
<!--
	
	var delete_normal = new Image(); delete_normal.src = '../images/system/icon_delete.gif';
	var delete_hov = new Image(); delete_hov.src = '../images/system/icon_delete_hover.gif';
	var delete_select = new Image(); delete_select.src = '../images/system/icon_delete_select.gif';
	var delSelected = new Image(100,22); delSelected.src = '../images/system/text_delete_selected.gif';
	var delSelected_hov = new Image(100,22); delSelected_hov.src = '../images/system/text_delete_selected_hover.gif';
	var spacer = new Image(); spacer.src = '../images/spacer.gif'
	var deleteCount = 0

	function addDel(delNum) {// if delete field is not already checked, check it
		if (document.deleteForm ["box" + delNum].value == "false") {
			document ["del" + delNum].src = delete_select.src;
			document.deleteForm ["box" + delNum].value = delNum;
			deleteCount += 1
			document.delSelected.src = '../images/system/text_delete_selected.gif'
			} else {// uncheck the delete field
				document ["del" + delNum].src = delete_normal.src;
				document.deleteForm ["box" + delNum].value = "false";
				deleteCount -= 1
				}// else
		
			if (deleteCount == 0 ) {
				document.delSelected.src = spacer.src
				}
		}// addDel
	
	function delHov(delNum) {
		if (document.deleteForm ["box" + delNum].value == "false") {
			document ["del" + delNum].src = delete_hov.src;
			}
		}// delHov
		
	function delOut(delNum) {
		if (document.deleteForm ["box" + delNum].value == "false") {
			document ["del" + delNum].src = delete_normal.src;
			}
		}// delOut
		
	function deleteSelected() {
		if (deleteCount != 0 ) {
			if (confirm("This will remove all selected rows and this action is permanent. Do you want to proceed?")) {
				document.deleteForm.submit();
				}
			}
		}// deleteSelected()
		
	function sendHov() {
		if (deleteCount != 0 ) {
			document.delSelected.src = delSelected_hov.src
			
			}
		}// sendHov
		
	function sendOut() {
		if (deleteCount != 0 ) {
			document.delSelected.src = delSelected.src
			}
		}// sendOut
		
//-->
</script><!-- end delete_selected -->

<!-- getGroupLeaderName() &	getGroupLeaderEmail() -->


<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="utf-8">
    <meta http-equiv="X-UA-Compatible" content="IE=edge">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <!-- The above 3 meta tags *must* come first in the head; any other head content must come *after* these tags -->

    <!-- jQuery (necessary for Bootstrap's JavaScript plugins) -->
    <script src="https://ajax.googleapis.com/ajax/libs/jquery/1.11.3/jquery.min.js"></script>

    <!-- Bootstrap -->
    <link href="/Scripts/bootstrap/css/bootstrap.min.css" rel="stylesheet">
    <!-- Bootstrap theme -->
    <link href="http://v4-alpha.getbootstrap.com/dist/css/bootstrap.min.css" rel="stylesheet">
    
    <!-- Custom CLI styles for this template -->
    <link href="/css/bootstrap-cli.css" rel="stylesheet">

    <!-- HTML5 shim and Respond.js for IE8 support of HTML5 elements and media queries -->
    <!-- WARNING: Respond.js doesn't work if you view the page via file:// -->
    <!--[if lt IE 9]>
      <script src="https://oss.maxcdn.com/html5shiv/3.7.2/html5shiv.min.js"></script>
      <script src="https://oss.maxcdn.com/respond/1.4.2/respond.min.js"></script>
    <![endif]-->
	<script src="https://cdnjs.cloudflare.com/ajax/libs/modernizr/2.8.2/modernizr.js"></script>
    <script>
    $(window).load(function() {
    // Animate loader off screen
        $(".se-pre-con").fadeOut("fast");	
    });
    </script>

    <title>CLI: The Connective Leadership Institute : Inventory Log In</title>
    <script language="JavaScript">
    <!--
    if (top != self){ top.location.href = "login_inventory.asp"; } // check for frames
    
    
    var formSubmitted = false;
    
    function setSubmit() {
		$(".se-pre-con").fadeIn("fast");
		var ele=document.getElementById('trSubBtn');
		ele.setAttribute("disabled","disabled");
        if (formSubmitted) {
            return false; //don't allow multple submits
        } else {
            formSubmitted = true; //set submit clicked
            return true;
        }
    }
    
    function clearSubmit() {
        formSubmitted = false; //clear submit clicked
    }
    // -->

$(window).load(function() {
// Animate loader off screen
	$(".se-pre-con").hide();
	
});
	
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">
<!-- Custom styles for this template -->
<link href="/css/jumbotron-narrow.css" rel="stylesheet">

</head>  
<body onLoad="document.passAccess.userName.focus();">
<div class="se-pre-con"></div>
    <!-- Include all compiled plugins (below), or include individual files as needed -->
<div class="se-pre-con"></div>
<script src="/Scripts/bootstrap/js/bootstrap.min.js"></script>

<script src="/Scripts/msdropdown/jquery.dd.min.js" type="text/javascript"></script>
<link rel="stylesheet" type="text/css" href="/Scripts/msdropdown/css/dd.css" />


<style>
.bannerMenu {
	font-weight: bold;
	font-size: 14px;
	color: #333333;
	font-family: verdana, helvetica, arial;
	text-decoration: none;
}
.bannerMenu:hover {
	font-weight: bold;
	font-size: 14px;
	color: #9933cc;
	font-family: verdana, helvetica, arial;
	text-decoration: none;
	background-color: #cccccc;
}

.bannerMenuA {
	font-weight: bold;
	font-size: 14px;
	color: #9933cc;
	background-color: #cccccc;
	font-family: verdana, helvetica, arial;
	text-decoration: none;
}
.bannerMenuA:hover {
	font-weight: bold;
	font-size: 14px;
	color: #9933cc;
	font-family: verdana, helvetica, arial;
	text-decoration: none;
	background-color: #cccccc;
}
#languageSelectDiv{
	position:relative;
	top: 0px;
	right: 0px;
	display:table;
	float:right;
	z-index:1000;
	font-size:14px;
	font-family: Helvetica, Arial, sans-serif;
	text-transform:uppercase;
	color:#999;
	font-weight:bold;
	padding:0px;
	margin:0px;
}
#languageSelectMenu{
	width:160px;
	color:#999;
}
</style>
<script language="javascript">
	$(document).ready(function(e) {
	try {
	$("#languageSelectMenu").msDropDown();
	} catch(e) {
	alert(e.message);
	}
});




</script>


<div class="container-fluid" style="border-bottom:1px solid #7b150b; background-color:#efefef;">
<div class="container">
  <div class="row">
    <div class="col-sm-8">
    </div>
<!--    <div class="col-sm-4">
      <p class="text-center" style="text-transform:uppercase; color:#999;">Non-English versions available for ASI and OASI only.</p>
    </div>-->
    <div class="col-sm-4 text-center">
            <form method="post" action="/ssi/bannerv2_process.asp" style="margin:0px">
            <select name="language" id="languageSelectMenu" onchange='this.form.submit()' style="margin:5px auto;">
              <option data-image="/images/flags/english.png" value="usa" selected >English</option>
<!--              <option data-image="/images/flags/bulgarian.png" value="bulgarian" >Bulgarian</option>-->
              <option data-image="/images/flags/chinese.png" value="chinese" >Chinese</option>
              <option data-image="/images/flags/korean.png" value="korean" >Korean</option>
<!--              <option data-image="/images/flags/thai.png" value="thai" >Thai</option>-->
            </select>
            </form>
    </div>
  </div>
</div>
</div>
    
    <div class="container">
				<div class="row">
        	<div class="col-md-12" style="margin:20px auto;">
            <img src="/images/banner_asi.gif" alt="Go to the CLI home page" class="img-responsive hidden-xs">
            <img src="/images/logo-trans.png" alt="Go to the CLI home page" class="img-responsive visible-xs center-block" width="100px">
					</div>
				</div>
        <div class="well">
            <div class="row">
							<%if emsg <> "" then%>
                <div class="col-md-12" >
                    <div class="center-block">
                    <h3><%=emsg%></h3>
                    </div>
                    <div>
                    <p><%=qmsg%></p>
                </div>
							<%else%>
                <div class="col-md-12" >
                    <div class="center-block">
                    <h3><%=qmsg%></h3>
                    </div>
                    <div>
                    <p>Thanks for finishing the questionnaire.  We'll save your information confidentially and alert you when we have a match from the employer side.  You won’t be on any mailing list, and CLI won’t sell our database list. Good luck, and we hope to be in touch soon!</p>
                    <%
					session("invEmailChk") = "cheechster@gmail.com"
					session("socialLoginGroupCode") = "1428"
					%>
                    </div>
                </div>
							<%end if%>
            </div>
        </div> 
        <div class="row">
			<div class="col-md-12" >
            	<p class="lead">Let us contact some potential employers on your behalf.</p>
                <p>We will invite them to take an Assessment for their organization to match your scores.  This could help speed up the process for finding a match.</p>
                <p class="lead">Enter up to <%=maxEmployers%> prospective employers/recruiters:</p>
            
            </div>
        </div>
			<form  method="post"  data-toggle="validator" id="myForm" role="form" action="linkedin_final_process.asp">
			<%
			dim line1, showLine1
			line1 = True
			For i = 1 To maxEmployers
			
            if line1 = True then
				showLine1 = " in "
				else
					showLine1 = ""
			end if
			%>
            <div class="row collapse <%=showLine1%> allLines"  style="border-top:1px solid #ddd; padding-top:15px;" id="rowNum<%=i%>">
				<div class="col-md-6" >
                <div class="form-group has-feedback" id="divEmailTo<%=i%>">
                    <label for="emailTo<%=i%>" class="control-label">Email:</label>
                      <input type="email" class="form-control" id="emailTo<%=i%>" name="emailTo<%=i%>" placeholder="">
                      <span class="glyphicon  form-control-feedback" aria-hidden="true" id="glyphEmailTo<%=i%>"></span>
                  </div>
                </div>
				<div class="col-md-6" >               
                  <div class="form-group">
                        <label for="jobTitle<%=i%>" class="control-label">Job Title:</label>
                         <input type="text" class="form-control" id="jobTitle<%=i%>" name="jobTitle<%=i%>">
                  </div>
              </div>
          </div>
          
			<%
			line1 = False
			Next
			%>
        <div class="row">
            <div class="col-md-6">
                <button type="button" class="btn btn-default collapse in text-left" id="addAnotherBtn">
                <span class="glyphicon glyphicon-plus" aria-hidden="true"></span> Add Another Employer/Recruiter</button>
                <input type="hidden" name="rowCounter" id="rowCounter" value="1">
            </div>
            <div class="col-md-6 text-right">
	            <button type="button" class="btn btn-primary" id="submitBtn" onClick="validate();">Submit</button>
            </div>
			<input type="hidden" name="userEmail" value="<%=session("invEmailChk")%>">
			<input type="hidden" name="groupCode" value="<%=session("socialLoginGroupCode")%>">
            </form>
        </div>
    </div> <!-- /container -->    
<!-- footer -->


<div class="container-fluid">
	<div class="row">
    	<div class="col-md-12 text-center">
			<small>&copy; &nbsp; 2016 Jean Lipman-Blumen | All rights reserved</small>
	    </div>
	</div>
</div>

<!-- end footer -->

<img src='../images/spacer.gif' width='10' height='400'>

<script>
$( "#addAnotherBtn" ).click(function() {
	var currentRow = $('#rowCounter').val();
	currentRow = parseInt(currentRow);
	if (currentRow > <%=maxEmployers%>) 
		{}
		else
		{
			currentRow = currentRow+1
			$('#rowNum'+currentRow).collapse();
			$('#rowCounter').val(currentRow);
			
			if (currentRow == <%=maxEmployers%>) {
				$('#addAnotherBtn').collapse('hide');
			}
		}
});

function validateEmail(email) {
    var re = /^(([^<>()\[\]\\.,;:\s@"]+(\.[^<>()\[\]\\.,;:\s@"]+)*)|(".+"))@((\[[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}])|(([a-zA-Z\-0-9]+\.)+[a-zA-Z]{2,}))$/;
    return re.test(email);
}

function checkAllEmpty(){
//	alert("validate");
	var maxEmployers = <%=maxEmployers%>;
	var validate = 0;
	for (i = 1; i <= maxEmployers ; i++) {
		var email = $("#emailTo" +i).val();
		if (email) {
			validate = validate + 1;
		}
	return validate;
	}
}

function validate() {
	var maxEmployers = <%=maxEmployers%>;
	var checkEmpty = checkAllEmpty();
	if (checkEmpty > 0) {
		var validateOK = 1;
		for (i = 1; i <= maxEmployers ; i++) { 	
			var email = $("#emailTo" +i).val();
			
			if (email) {
				if (validateEmail(email)) {
					$("#divEmailTo" +i).removeClass("has-error");
					$("#divEmailTo" +i).addClass("has-success");
					$("#glyphEmailTo" +i).removeClass("glyphicon-remove");
					$("#glyphEmailTo" +i).addClass("glyphicon-ok");
					} else {
					$("#divEmailTo" +i).addClass("has-error");
					$("#glyphEmailTo" +i).addClass("glyphicon-remove");
					validateOK = 0;
					//		alert("fail: #divEmailTo" +i);
				}
					//	  return false;
			}
		}
	}else{
		validateOK = 0;
		alert("Please fill in at least one email address before you submit the form.");
	}
	
	if 	(validateOK != 0) {
		submitForm();
	}
}

function submitForm(){
	$(document).ready(function(){
			$.ajax({
			type: "POST",
			url: "linkedin_final_process.asp",
			data:  $("#myForm").serialize(),
			cache: false,
			dataType: "html",
			success: function(responseText){
//				alert("success:" + responseText);
				$('.allLines').collapse('hide');
				$('#addAnotherBtn').collapse('hide');
				$('#submitBtn').hide();

				alert("Thank you!");
			},
			error: function(resposeText){
//				alert(resposeText);
			},
		});
		
		return false;
	 });
 }

</script>
</body>
</html>