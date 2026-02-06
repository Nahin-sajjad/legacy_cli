<%
	menuName = "about"
	submenuName = "peace"


	if application("siteDown") then Response.Redirect("index_down.asp")

	pageTitle = "How the Model and Inventories can be used"
	basePageTitle = "<a href='instrument_applications.asp' class='linkHeading'>Applications:</a>&nbsp;"
%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<link rel="stylesheet" type="text/css" media="screen" href="/css/milk.css" />
<link rel="stylesheet" type="text/css" media="screen" href="/css/chili.css" />
<script src="/Scripts/jquery-validation/lib/jquery.js" type="text/javascript"></script>
<script src="/Scripts/jquery-validation/dist/jquery.validate.js" type="text/javascript"></script>
<script id="demo" type="text/javascript">
$(document).ready(function() {
	// validate signup form on keyup and submit
	var validator = $("#signupform").validate({
		rules: {
			Name: {
				required: true,
				minlength: 5
			},
			Email: {
				required: true,
				email: true				
			},
			Email_confirm: {
				required: true,
				equalTo: "#Email"
			},
			Phone: {
				required: false,
				minlength: 10
			}
		},
		messages: {
			Name: "Enter your name",
			Email: {
				required: "Provide an email",
				minlength: "Please enter a valid email address"
			},
			Email_confirm: {
				required: "Repeat your email",
				equalTo: "Enter the same email as above"
			},
			Phone: "Enter your phone number"
		},
		// the errorPlacement has to take the table layout into account
		errorPlacement: function(error, element) {
			if ( element.is(":radio") )
				error.appendTo( element.parent().next().next() );
			else if ( element.is(":checkbox") )
				error.appendTo ( element.next() );
			else
				error.appendTo( element.parent().next() );
		},
		// specifying a submitHandler prevents the default submit, good for the demo
/*		submitHandler: function() {
			alert("submitted!");
		}, */
		// set this class to error-labels to indicate valid fields
		success: function(label) {
			// set &nbsp; as text for IE
			label.html("&nbsp;").addClass("checked");
		}
	});
	

});
</script>
<title><%=application("baseTitle")%>How the Model and Inventories have been used</title>
<!--#include virtual="/includes/stylesheet.asp" -->
</head>

<body>
<!--#include virtual="/../includes/banner.asp" -->
    
    <div id="main_content">

<div style="width:950px; margin-left:25px; float:left;">
<h1 style="margin-top:15px; font-size:20px; font-weight:bold; text-shadow: 1px 1px #999;"><strong>Connective Leadership Strategy for Global, Enduring, and Sustainable Peace</strong></h1>
</div>
<div style="width:950px; margin-left:25px; height:50px; background-image:url(/images/peace_olive_tree.jpg); background-repeat: no-repeat; float:left;">
</div>

    <div id="center_content_fill_with_sidebar_full">

    <div style="float:left; height:300px;">
      <p style="font-size:large; line-height:30px;">Thank you for submitting your Peace Plan suggestion.  <a href="../peace_plan.asp">Click here to return.</a></p>
		
    </div>      
    </div>
        


    <div style=" clear:both;"></div>
    </div><!--end of main content-->
 

<!--#include virtual="/includes/cli_footer.asp" -->
    
    
 
   

</div> <!--end of main container-->
</body>
</html>
