<!-- footer -->
<%
	noBack = true
	noHome = true
%>

<div class="container-fluid">
	<div class="row">
    	<div class="col-md-12 text-center">
			<small style="color:#777;">&copy;<%=year(date())%> Jean Lipman-Blumen | All rights reserved</small>
	    </div>
	</div>
</div>
<%
'diagnostic info, for diagnostic purposes only, should be disabled during normal production circumstances
acttype = session("accountType")
mgc = session("memberGroupCode")
mbrid = session("memberID")

diagnosticInfoText = "<span style='color:#cccccc;'>acttpe: " & acttype
diagnosticInfoText = diagnosticInfoText & "<br>mgc:" & mgc
diagnosticInfoText = diagnosticInfoText & "<br>mbrid:" & mbrid &"</span>"

'response.Write(diagnosticInfoText)

%>


<script>

$( document ).ready(function() {
// Animate loader off screen
    $(".se-pre-con").fadeOut("fast");

    $('#btnNewGroup').click(function () {
        window.location = "/tools/group_request.asp";
    });
<%
if iFrameDelayedLoad = true then response.Write("delayHtmlLoad();showPdfTooltip();")
%>

});
</script>

<!-- end footer -->
