<div class="se-pre-con">
<div style="top:50%; left:50%; margin-right:-50%;transform: translate(-50%, -50%);position: absolute;" id="customLoadingMessage">
<img src="/images/loader-64x/ellipsis.svg"><h2>Please wait while your custom report is being generated...</h2></div>
</div>
<%
if application("siteDown") then Response.Redirect("/index_down.asp")

Select Case selectedlanguage
    Case "bulgarian"
        setLanguage = selectedlanguage
        setBulgarian = "selected"
    Case "chinese"
        setLanguage = selectedlanguage
        setChinese = "selected"
    Case "dutch"
        setLanguage = selectedlanguage
        setDutch = "selected"
    Case "korean"
        setLanguage = selectedlanguage
        setKorean = "selected"
    Case "thai"
        setLanguage = selectedlanguage
        setThai = "selected"
    Case Else
        setLanguage = "usa"
        setUsa = "selected"
    End Select

    languageLabel_01 = languageGetText(22, "languageLabel_01", activeLanguage)
    languageLabel_02 = languageGetText(22, "languageLabel_02", activeLanguage)
    languageLabel_03 = languageGetText(22, "languageLabel_03", activeLanguage)
    languageLabel_04 = languageGetText(22, "languageLabel_04", activeLanguage)

%>

<!-- Latest compiled and minified CSS -->
<link rel="stylesheet" href="/Scripts/bootstrap-select/bootstrap-select.min.css">
<!-- Latest compiled and minified JavaScript -->
<script src="/Scripts/bootstrap-select/bootstrap-select.min.js"></script>

<style>
body { padding-top: 50px; }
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

.btn-arrow-right,
.btn-arrow-left {
    position: relative;
    padding-left: 18px;
    padding-right: 18px;
}
.btn-arrow-right {
    padding-left: 36px;
}
.btn-arrow-left {
    padding-right: 36px;
}
.btn-arrow-right:before,
.btn-arrow-right:after,
.btn-arrow-left:before,
.btn-arrow-left:after { /* make two squares (before and after), looking similar to the button */
    content:"";
    position: absolute;
    top: 5px; /* move it down because of rounded corners */
    width: 22px; /* same as height */
    height: 22px; /* button_outer_height / sqrt(2) */
    background: inherit; /* use parent background */
    border: inherit; /* use parent border */
    border-left-color: transparent; /* hide left border */
    border-bottom-color: transparent; /* hide bottom border */
    border-radius: 0px 4px 0px 0px; /* round arrow corner, the shorthand property doesn't accept "inherit" so it is set to 4px */
    -webkit-border-radius: 0px 4px 0px 0px;
    -moz-border-radius: 0px 4px 0px 0px;
}
.btn-arrow-right:before,
.btn-arrow-right:after {
    transform: rotate(45deg); /* rotate right arrow squares 45 deg to point right */
    -webkit-transform: rotate(45deg);
    -moz-transform: rotate(45deg);
    -o-transform: rotate(45deg);
    -ms-transform: rotate(45deg);
}
.btn-arrow-left:before,
.btn-arrow-left:after {
    transform: rotate(225deg); /* rotate left arrow squares 225 deg to point left */
    -webkit-transform: rotate(225deg);
    -moz-transform: rotate(225deg);
    -o-transform: rotate(225deg);
    -ms-transform: rotate(225deg);
}
.btn-arrow-right:before,
.btn-arrow-left:before { /* align the "before" square to the left */
    left: -11px;
}
.btn-arrow-right:after,
.btn-arrow-left:after { /* align the "after" square to the right */
    right: -11px;
}
.btn-arrow-right:after,
.btn-arrow-left:before { /* bring arrow pointers to front */
    z-index: 1;
}
.btn-arrow-right:before,
.btn-arrow-left:after { /* hide arrow tails background */
    background-color: f8f8f8;
}
</style>
<script>
function changeLanguage() {
    $(".se-pre-con").fadeIn("fast");
    $( "#languageForm" ).submit();
}

</script>
<%
    if application("siteDown") then Response.Redirect("/index_down.asp")
    if showBsBanner = "1" then
        if session("adminAccess") = True then
            session("assessmentAccess") = False
            else
                if (session("asiAllowed") = True) OR (session("oasiAllowed") = True) OR (session("aspAsiAllowed") = True) OR (session("aspOasiAllowed") = True) OR (session("asi360Allowed") = True) OR (session("aspAsi360Allowed") = True) OR (session("assetPosAllowed") = True) OR (session("assetTaskAllowed") = True) then
                    session("assessmentAccess") = True
                end if
        end if
%>

<nav class="navbar navbar-default navbar-fixed-top">
  <div class="container-fluid">
    <!-- Brand and toggle get grouped for better mobile display -->
    <div class="navbar-header">
      <button type="button" class="navbar-toggle collapsed" data-toggle="collapse" data-target="#bs-example-navbar-collapse-1" aria-expanded="false">
        <span class="sr-only">Toggle navigation</span>
        <span class="icon-bar"></span>
        <span class="icon-bar"></span>
        <span class="icon-bar"></span>
      </button>

<% if session("resultsAccess") = True then %>
    <% if session("assessmentAccess") <> True then %>
    <!--<a class="navbar-brand" href="/"><img src="/images/logo-for-rc-white-40h.png"></a>-->
    <% end if %>
<% end if %>


   </div>
    <!-- Collect the nav links, forms, and other content for toggling -->
    <div class="collapse navbar-collapse" id="bs-example-navbar-collapse-1">

        <div class="btn-group navbar-right">        
            <% if session("resultsAccess") = True AND passLevel <> "inventory" then %>
                    <button type="button" class="btn btn-default navbar-btn" id="btnLogOut">
                        <span class="glyphicon glyphicon-log-out" aria-hidden="true"></span> Log Out
                    </button>
            <% end if %>
        </div>    




        
        <form method="post" action="/ssi/bannerv2_process.asp" id="languageForm" class="navbar-form navbar-right">
        <select name="language" id="languageSelectMenu" onchange='changeLanguage()' class="selectpicker">
          <option data-content="<img src='/images/flags/english.png'> <%=languageLabel_01%> (English)" value="usa" <% response.Write(setUsa)%> ></option>
<!--              <option data-image="/images/flags/bulgarian.png" value="bulgarian" <% response.Write(setBulgarian)%>>Bulgarian</option>-->
          <option data-content="<img src='/images/flags/chinese.png'> <%=languageLabel_02%> (Chinese)" value="chinese" <% response.Write(setChinese)%>><%=languageLabel_02%> (Chinese)</option>
          <option data-content="<img src='/images/flags/dutch.png'> <%=languageLabel_03%> (Dutch)" value="dutch" <% response.Write(setDutch)%>><%=languageLabel_03%> (Dutch)</option>
          <option data-content="<img src='/images/flags/korean.png'> <%=languageLabel_04%> (Korean)" value="korean" <% response.Write(setKorean)%>><%=languageLabel_04%> (Korean)</option>
<!--              <option data-image="/images/flags/thai.png" value="thai" <% response.Write(setThai)%>>Thai</option>-->
        </select>
       </form>

        <% if session("assessmentAccess") <> True then %>       
            <div class="btn-group navbar-right" style="margin-left:15px;">            
                <button type="button" class="btn btn-default navbar-btn" id="btnUserInfo" data-toggle="modal" data-target="#userInfo">
                <span class="glyphicon glyphicon-list" aria-hidden="true"></span> Additional Data
                </button>
            </div>
            <div class="btn-group navbar-right">
                <button type="button" class="btn btn-default navbar-btn" data-toggle="modal" data-target="#emailModal" id="btnEmail" disabled>
                    <span class="glyphicon glyphicon-envelope" aria-hidden="true"></span> <img class="pdfSpinner" src="/images/preloaders/ajax-loader.gif" style="width: 12px; height: 12px;"><span class="delayedBtnText" style="display: none;">Email</span>
                </button>
                <button type="button" class="btn btn-default navbar-btn" id="btnPDF" data-toggle="tooltip" data-placement="bottom" title="Generating PDF, please wait" disabled>
                    <span class="glyphicon glyphicon glyphicon-save-file" aria-hidden="true"></span> <img class="pdfSpinner" src="/images/preloaders/ajax-loader.gif" style="width: 12px; height: 12px;"><span class="delayedBtnText" style="display: none;">PDF</span>
                </button>


            </div>

            </div>
        <% end if %>


            
    </div><!-- /.navbar-collapse -->
  </div><!-- /.container-fluid -->
</nav>
<% end if %>
