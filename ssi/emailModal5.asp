
<script src="../Scripts/bootstrap-tokenfield/bootstrap-tokenfield.min.js"></script>
<link href="../Scripts/bootstrap-tokenfield/css/bootstrap-tokenfield.min.css" rel="stylesheet">
<style>
.token-label{
  max-width: 350px !important;
}
</style>
<!-- Email This Page Modal -->
<div class="modal fade" id="emailModal" tabindex="-1" role="dialog" aria-labelledby="emailModalLabel" data-keyboard='false' data-backdrop='static'>
  <div class="modal-dialog" role="document">
    <div class="modal-content">
      <div class="modal-header">
        <button type="button" class="close" data-dismiss="modal" aria-label="Close"><span aria-hidden="true">&times;</span></button>
        <h4 class="modal-title" id="emailModalLabel">Email This Report</h4>
        <p class="small">This report will be sent as a PDF to the email(s) specified below.</p>
      </div>
      <div class="modal-body">

            <form class="form-horizontal" data-toggle="validator" id="myForm" role="form">
              <div class=" form-group has-feedback " style="margin-bottom:2px;">
                <label for="emailTo" class="col-sm-3 control-label">Email(s)</label>
                <div class="col-sm-9" id="emailToParentDiv">
                  <input type="email" class="form-control" id="emailTo" name="emailTo">
                  <small>Type in or paste emails, each separated by a comma.</small>
                </div>
              </div>

              <div class="form-group" style="margin-top:20px;">
                <label for="emailBody" class="col-sm-3 control-label">Extra text for the body of the email (optional)</label>
                <div class="col-sm-9">
                  <textarea class="form-control" rows="5" id="emailBody" name="emailBody" maxlength="500" placeholder="Max characters: 500"></textarea>
                </div>
              </div>
              <div class="form-group">
                <div class="col-sm-offset-3 col-sm-9">
                  <button type="button" class="btn btn-primary" id="submitBtn" onClick="validate();">Send</button>
                </div>
              </div>
            </form>


      </div>
      <div class="modal-footer">
        <button type="button" class="btn btn-default" data-dismiss="modal">Close</button>
      </div>
    </div>
  </div>
</div>

<script type="text/javascript">

$(document).ready(function(){

  //tokenfield begin
  $('#emailTo')

    .on('tokenfield:createtoken', function (e) {
      var data = e.attrs.value.split('|')
      e.attrs.value = data[1] || data[0]
      e.attrs.label = data[1] ? data[0] + ' (' + data[1] + ')' : data[0]

      // e-mail validation
      var re = /^(([^<>()\[\]\\.,;:\s@"]+(\.[^<>()\[\]\\.,;:\s@"]+)*)|(".+"))@((\[[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}])|(([a-zA-Z\-0-9]+\.)+[a-zA-Z]{2,}))$/;
      var valid = re.test(e.attrs.value)
      if (!valid) {
        $("#emailToParentDiv").addClass('has-error')  
        return false
      }

    })

    .on('tokenfield:createdtoken', function (e) {
      // e-mail validation
        var re = /^(([^<>()\[\]\\.,;:\s@"]+(\.[^<>()\[\]\\.,;:\s@"]+)*)|(".+"))@((\[[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}])|(([a-zA-Z\-0-9]+\.)+[a-zA-Z]{2,}))$/;

      var valid = re.test(e.attrs.value)
      if (!valid) {
        $(e.relatedTarget).addClass('invalid')
      } else {
        $("#emailToParentDiv").removeClass('has-error')
      }
    })

    .on('tokenfield:edittoken', function (e) {
      if (e.attrs.label !== e.attrs.value) {
        var label = e.attrs.label.split(' (')
        e.attrs.value = label[0] + '|' + e.attrs.value
      }
    })

    .on('tokenfield:removedtoken', function (e) {
      //alert('Token removed! Token value was: ' + e.attrs.value)
    })

    $('#emailTo').tokenfield({
      createTokensOnBlur: true,
      inputType: 'email',
      tokens: "<%=fullName%>|<%=email%>"
    })

  $( "#emailTo-tokenfield" ).keyup(function() {
    if ( $( "#emailTo-tokenfield" ).val() == "" ) {
        $("#emailToParentDiv").removeClass('has-error')   
    }
  });
  //tokenfield end

});

function createPdfOutput(emailFlag,lastName,ID,emailPDF,emailTo,emailSubject,emailBody,token) {

  var xmlhttp;
  if (window.XMLHttpRequest)
    {// code for IE7+, Firefox, Chrome, Opera, Safari
    xmlhttp=new XMLHttpRequest();
    }
  else
    {// code for IE6, IE5
    xmlhttp=new ActiveXObject("Microsoft.XMLHTTP");
    }
  xmlhttp.onreadystatechange=function()
    {
    if (xmlhttp.readyState==4 && xmlhttp.status==200)
      {
      }
    }

  if (emailFlag != "1") { emailFlag = "0" };
  //var epochTimeStamp = '<%=uniqueKey%>';
  if (emailPDF != "1") {
    var pdfDlLocation = '/results/pdf/single/' + token + '/' + ID + '.pdf';

    savePDFtoBrowser(pdfDlLocation,lastName,ID);

    $(".se-pre-con").fadeOut("slow");
    $.notify({
      title: 'PDF created!',
      message: 'Please check your downloads folder.'
    },{
      type: 'success'
    });

  } else {

    URL2 = "../instruments/pdfToEmail3.asp?lastName="+lastName+"&ID="+ID+"&emailTo="+emailTo+"&emailSubject="+emailSubject+"&emailBody="+emailBody+"&token=" + token +"";
    xmlhttp=new XMLHttpRequest();
    xmlhttp.open("GET",URL2,true);
    xmlhttp.setRequestHeader("Content-type", "application/x-www-form-urlencoded");
    xmlhttp.send();
  }
  $('.btn').blur();
}

function emailToPDF(validEmailArr,pdfToken,lastName,ID){
  var emailFlag = "1";

  numEmails = validEmailArr.length; //get number of emails

  var emailSubject = "<%=pageTitle%>";
  var emailSubject = "<%=pageTitle%>".replace("&#39;", "'");
  var emailSubject = encodeURIComponent(emailSubject);
  var emailBody = $( "#emailBody" ).val();
  var emailBody = encodeURIComponent(emailBody);
 // var attachment = '<%=lastNameSan%>_<%=ID%>_<%=token%>_assessmentResults.pdf';

  for (i = 0; i < numEmails ; i++) {
    var emailTo = ( validEmailArr[i] );
    createPdfOutput(emailFlag,lastName,ID,'1',emailTo,emailSubject,emailBody,pdfToken);
  }

  $('#emailModal').modal('hide');

  $.notify({
    //title: 'The report has been emailed successfully!',
    message: 'The report has been emailed successfully!'
  },{
    type: 'success'
  }); 
}

function validate() {
  var emailTokens = $('#emailTo').tokenfield('getTokensList');
  var ID = $( "#emailTo" ).data( "ID" );
  var pdfToken = $( "#emailTo" ).data( "pdfToken" );
  var lastnameEscaped = $( "#emailTo" ).data( "lastnameEscaped" );

    if ( $( "#emailTo-tokenfield" ).val() == "" ) {
        $("#emailToParentDiv").removeClass('has-error')   
    }

  if (emailTokens && $( "#emailTo-tokenfield" ).val() == "") {
    var validateOK = 1;
  } else {
      $("#emailToParentDiv").addClass('has-error');
      $("#emailTo-tokenfield").focus();
    validateOK = 0;
  }

  if  (validateOK != 0) {
    var emailToPdfArray = emailTokens.split(",");
    emailToPDF(emailToPdfArray,pdfToken,lastnameEscaped,ID);
  }
}

$('#emailModal').on('shown.bs.modal', function (e) {
  $("#emailTo-tokenfield").focus();
})

$('#emailModal').on('hidden.bs.modal', function (e) {
$("#emailToParentDiv").removeClass('has-error');
$("textarea#emailBody").val('');
})



</script>


<!-- Large modal -->
<div class="modal fade" id="userInstructionModal" tabindex="-1" role="dialog" aria-labelledby="userInstructionModalLabel" data-keyboard='false' data-backdrop='static'>
  <div class="modal-dialog" role="document" id="size-Changer">
    <div class="modal-content">
      <div class="modal-header">
        <button type="button" class="close" data-dismiss="modal" aria-label="Close"><span aria-hidden="true">&times;</span></button>
        <h2 class="modal-title" id="userInstructionModalLabel">Invite Participants via Email</h2>
        <p id="instructionsHeader">Invite participants to take the Assessment(s) by emailing them the login codes and instructions.</p>
      </div>
      <div class="modal-body" id="inviteModalPane1">
            <form action="group_tools7.asp?task=autoEmails&gc=<%=groupCode%>" method="POST"  class="form-horizontal" data-toggle="validator" id="inviteUsersForm" id="inviteUsersForm" role="form" target="iframeAutoEmails">

            <input type="hidden" name="processForm" value="true">
            <input type="hidden" name="groupCode" value="<%=groupCode%>">
            <input type="hidden" name="emailUserInfo" id="emailUserInfo" value="">
            <input type="hidden" name="emailUserSample" id="emailUserSample" value="">
            <input type="hidden" name="emailTo2Input" id="emailTo2Input" value="">
            <input type="hidden" name="groupTypeID" id="groupTypeID" value="<%=groupTypeID%>">

              <div class=" form-group has-feedback " style="margin-bottom:2px;">
                <label for="emailTo2" class="col-sm-4 control-label">Email(s)</label>
                <div class="col-sm-8" id="emailTo2ParentDiv">
                  <input type="email" class="form-control" id="emailTo2" name="emailTo2">
                  <small>Type in or paste emails, each separated by a comma.</small>
                </div>
              </div>

              <div class="form-group" style="margin-top:20px;">
                <label for="emailBody" class="col-sm-4 control-label">Type a message to preface the instructions and login code(s) (optional)</label>
                <div class="col-sm-8">
                  <textarea class="form-control" rows="4" class="inviteUsersEmailPreface" name="emailPreface" id="emailPreface" maxlength="500" placeholder="Max characters: 500"></textarea>
                </div>
              </div>
              <div class="row">
                <label for="emailBody" class="col-sm-4 control-label">Choose the Assessment(s) for which you would like to include the instructions and login codes.</label>
                <div class="col-sm-8">

                  <div class="alert alert-danger collapse" id="checkboxError">
                    Please select at least one Assessment type.
                  </div>

<%
  For c = 0 To i-1
%>
<div class="form-control checkbox inviteModalCheckboxesDiv" style="border:1px solid #fff;">
  <label>
  <% if grouptypeid = 1 then %>
    <input type='checkbox' class="inviteModalCheckboxes" value="1" name="<%=arrLblShort(c)%>">
  <% else %>
    <input type='radio' class="inviteModalCheckboxes" value="<%=arrLblShort(c)%>" name="lbl360Type">
    <% end if %>
     <span style="font-size: 1.2em;"><%=arrLblType(c)%></span>
     <span href="#" data-toggle="tooltip" title="<%=arrLblLong(c)%>" data-trigger="hover" data-html="true" data-placement="auto"><span class='glyphicon glyphicon-info-sign'></span></span>
  </label>
</div>
<%
  Next
%>

                </div>
              </div>

            </form>
      </div>

      <div class="modal-body" id="inviteModalPane2" style="display: none;">
        <div class="row">
          <div class="col-sm-12 text-center hidden" id="spinnerDivInviteModal">
            <img src="/images/preloaders/default.gif" style="margin-top:100px;">
          </div>
          <div class="col-sm-12" id="inviteModalPaneContent" style="display: none;">

            <div class="alert alert-success collapse" id="inviteModalPaneContentEmailSent" style="display: none;">
              <strong>Email Status</strong> Sent!
            </div>
          
          <h3 style="margin-top: 0px;" id="inviteModalPaneContentEmailPreview" style="display: none;">Email Preview</h3>
          <h4>Subject: <small><%=leaderName%> has invited you to take Assessment(s) (Group <%=groupCode%>)</small></h4>
          <h4>Recipients: <small id="emailTo2RecipientsDisplay"></small></h4>
            <iframe src="" name="iframeAutoEmails" id="iframeAutoEmails" style="width:100%; height:380px;overflow: scroll; border:0px; border-top:1px solid #e5e5e5; border-bottom:1px solid #e5e5e5;"></iframe>


        
          </div>
        </div>
      </div>
      <div class="modal-footer">

              <div class="form-group">
                <div class="col-sm-12 text-center" id="buttonRow">
                  <button type="button" class="btn btn-default" id="btnInstructionsPreview1" >Preview</button>
                  <button type="button" class="btn btn-primary" id="btnInstructionsSend1">Send</button>

                  <button type="button" class="btn btn-default" id="btnInstructionsPreview2" style="display: none;"><span class="glyphicon glyphicon-edit"></span> Make changes</button>
                  <button type="button" class="btn btn-primary" id="btnInstructionsSend2" style="display: none;"><span class="glyphicon glyphicon-envelope"></span> Send</button>

                  <button type="button" class="btn btn-default btn-danger pull-right" id="btnClose2" data-dismiss="modal" style="display: none;">Close</button>

              </div>

      </div>
    </div>
  </div>
</div>
</div>

<script>
$(document).ready(function(){
  $( "#btnInstructionsPreview1" ).click(function() {
    previewButton("preview")
  });

  $( "#btnInstructionsSend1" ).click(function() {
    previewButton("send");
  });

  // press Send button on modal pane 2
  $( "#btnInstructionsSend2" ).click(function() {

    $('#buttonRow').hide();
    $("#inviteModalPane2").animate({"height": "550px"},400,'linear');

    $('#inviteModalPaneContent').hide();
    $("#spinnerDivInviteModal").removeClass('hidden');
    $('#iframeAutoEmails').attr('src','');
    $('#iframeAutoEmails').attr('src','group_tools7.asp?task=autoEmails&gc=<%=groupCode%>');     

    $("#emailUserSample").val("");
    $("#emailUserInfo").val("true");
    
    $("#inviteUsersForm").submit();

    $("#inviteModalPaneContentEmailPreview").hide();
    $("#inviteModalPaneContentEmailSent").show();
    $( "#btnInstructionsPreview2" ).hide();
    $( "#btnInstructionsSend2" ).hide();        
    $( "#btnClose2" ).show();
  });

function previewButton(action){
    var validateCheck = validate2();
    if (validateCheck != 0) {

      $('#buttonRow').hide();
      $( "#inviteModalPane1" ).hide();
      $( "#btnInstructionsPreview1" ).hide();
      $( "#btnInstructionsSend1" ).hide();
      $( "#instructionsHeader" ).hide();

      $("#size-Changer").animate({"width":"800px"},400,'linear');
      var emailTokens = $('#emailTo2').tokenfield('getTokensList');
      $("#emailTo2RecipientsDisplay").html(emailTokens);
      $( "#inviteModalPane2" ).show();

      if (action == "preview") {var modalHeight = "500px"} else {var modalHeight = "550px"}

      $("#inviteModalPane2").animate({"height": modalHeight},400,'linear');
      $("#spinnerDivInviteModal").removeClass('hidden');
        setTimeout(function(){
          if (action == "preview") {
            $("#emailUserSample").val("true");
            $("#emailUserInfo").val("");
            $("#inviteModalPaneContentEmailPreview").show();
            $("#inviteModalPaneContentEmailSent").hide();
            $( "#btnInstructionsPreview2" ).fadeIn();
            $( "#btnInstructionsSend2" ).fadeIn();        
            $( "#btnClose2" ).hide();        
            
          } else {
            $("#emailUserSample").val("");
            $("#emailUserInfo").val("true");   
            $("#inviteModalPaneContentEmailPreview").hide();
            $("#inviteModalPaneContentEmailSent").show();
            $( "#btnInstructionsPreview2" ).hide();
            $( "#btnInstructionsSend2" ).hide();        
            $( "#btnClose2" ).show();        
          }

          $('#iframeAutoEmails').attr('src','group_tools7.asp?task=autoEmails&gc=<%=groupCode%>');     
          $("#emailLeaderInfo").val('false');
          $("#emailTo2Input").val(emailTokens);

          $("#inviteUsersForm").submit();

        }, 1000);
    }
}

  $( "#btnInstructionsPreview2" ).click(function() {
    $('#buttonRow').show();

    $( "#inviteModalPane2" ).hide();
    $( "#btnInstructionsPreview2" ).hide();
    $( "#btnInstructionsSend2" ).hide();

    $('#iframeAutoEmails').attr('src','');
    $("#inviteModalPaneContent").fadeOut();
    $("#size-Changer").animate({"width":"600px"},300,'linear');

    $("#spinnerDivInviteModal").addClass('hidden');
    $( "#inviteModalPane1" ).fadeIn(); 
    $( "#btnInstructionsPreview1" ).fadeIn();
    $( "#btnInstructionsSend1" ).fadeIn();
    $( "#instructionsHeader" ).show();

  });


// code to run when modal is opened
$('#userInstructionModal').on('shown.bs.modal', function (e) {
  $("#emailTo2ParentDiv").removeClass('has-error')   
  $("#emailTo2-tokenfield").focus();
})

$('#userInstructionModal').on('shown.bs.modal', function(e){
    $('.btn').one('focus', function(e){$(this).blur();});
});

// code to run when modal is closed
$('#userInstructionModal').on('hidden.bs.modal', function () {
    $("#size-Changer").animate({"width":"600px"},300,'linear');
    $( "#inviteModalPane2" ).hide();

    $( "#btnInstructionsPreview2" ).hide();
    $( "#btnInstructionsSend2" ).hide();
    $( "#btnClose2" ).hide();


    $( "#inviteModalPane1" ).fadeIn();
    $( "#btnInstructionsPreview1" ).show();
    $( "#btnInstructionsSend1" ).show();
    $('#iframeAutoEmails').attr('src','');
    $("#spinnerDivInviteModal").addClass('hidden');
    $("#inviteModalPaneContent").fadeOut();
    
    $('#emailTo2').tokenfield('setTokens', []);
    $('#emailTo2').val('');
    $("textarea#emailPreface").val('');
    $('input:checkbox.inviteModalCheckboxes').prop('checked', false);    

  })



  //tokenfield begin
  $('#emailTo2')

    .on('tokenfield:createtoken', function (e) {
      var data = e.attrs.value.split('|')
      e.attrs.value = data[1] || data[0]
      e.attrs.label = data[1] ? data[0] + ' (' + data[1] + ')' : data[0]

      // e-mail validation
      var re = /^(([^<>()\[\]\\.,;:\s@"]+(\.[^<>()\[\]\\.,;:\s@"]+)*)|(".+"))@((\[[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}])|(([a-zA-Z\-0-9]+\.)+[a-zA-Z]{2,}))$/;
      var valid = re.test(e.attrs.value)
      if (!valid) {
        $("#emailTo2ParentDiv").addClass('has-error')  
        return false
      }

    })

    .on('tokenfield:createdtoken', function (e) {
      // e-mail validation
        var re = /^(([^<>()\[\]\\.,;:\s@"]+(\.[^<>()\[\]\\.,;:\s@"]+)*)|(".+"))@((\[[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}])|(([a-zA-Z\-0-9]+\.)+[a-zA-Z]{2,}))$/;

      var valid = re.test(e.attrs.value)
      if (!valid) {
        $(e.relatedTarget).addClass('invalid')
      } else {
        $("#emailTo2ParentDiv").removeClass('has-error')
      }
    })

    .on('tokenfield:edittoken', function (e) {
      if (e.attrs.label !== e.attrs.value) {
        var label = e.attrs.label.split(' (')
        e.attrs.value = label[0] + '|' + e.attrs.value
      }
    })

    .on('tokenfield:removedtoken', function (e) {
      //alert('Token removed! Token value was: ' + e.attrs.value)
    })

    $('#emailTo2').tokenfield({
      createTokensOnBlur: true,
      inputType: 'email',
      tokens: "<%=fullName%>|<%=email%>"
    })

  $( "#emailTo2-tokenfield" ).keyup(function() {
    if ( $( "#emailTo2-tokenfield" ).val() == "" ) {
        $("#emailTo2ParentDiv").removeClass('has-error')   
    }
  });
  //tokenfield end

$('#userInstructionModal').on('show.bs.modal', function (event) {
  $('#emailTo2').tokenfield()
})

});

function validate2() {
  var validateOK = 1;

    if ( $( "#emailTo2-tokenfield" ).val() == "" ) {
        $("#emailTo2ParentDiv").removeClass('has-error');
    }

  var emailTokens = $('#emailTo2').tokenfield('getTokensList');
  if (emailTokens && $( "#emailTo2-tokenfield" ).val() == "") {
  } else {
      $("#emailTo2ParentDiv").addClass('has-error');
      $("#emailTo2-tokenfield").focus();
    validateOK = 0;
  }

  var checkboxError = 0;

  $('.inviteModalCheckboxes').each(function(i, obj) {

  if ( $('input.inviteModalCheckboxes').is(':checked') ) {

      $(".inviteModalCheckboxesDiv").removeClass('has-error');
      console.log("no-error");
     
      } else {
        
        $(".inviteModalCheckboxesDiv").addClass('has-error');
        checkboxError = checkboxError + 1;
        console.log("error");
        $('#checkboxError').removeClass("collapse");
    }
  });

  
    console.log("checkboxError: " + checkboxError);
  
  var numCheckboxes = $('.inviteModalCheckboxes').length

  if (checkboxError == numCheckboxes) {
    validateOK = 0
  } else {
    $('#checkboxError').addClass( "collapse");
    $(".inviteModalCheckboxesDiv").removeClass('has-error');    
  }
  return validateOK;
}
</script>




<!-- Group Leader Introduction Email modal -->
<div class="modal fade" id="groupLeaderEmailModal" tabindex="-1" role="dialog" data-keyboard='false' data-backdrop='static'>
  <div class="modal-dialog modal-lg" role="document">
    <div class="modal-content">
      <div class="modal-header">
        <button type="button" class="close" data-dismiss="modal" aria-label="Close"><span aria-hidden="true">&times;</span></button>
        <h2 class="modal-title" id="groupLeaderInstructionModalLabel">Group Leader Introduction Email</h2>
      </div>
      <div class="modal-body">
      <p>This email welcomes the group leader to the CLI and notifies them that the group is set up and ready to use. Access codes the group leader needs to log into the CLI Certified Associates' Resource Center are contained in this email as well as links to other helpful documents and instructions. This email is intended for Certified Associates only and not individual participants.
      <hr>
            <form  action="group_tools3.asp?task=autoEmails&gc=<%=groupCode%>" method="POST"  class="form-horizontal" data-toggle="validator" id="groupLeaderIntroEmailForm" role="form" target="iframeGroupLeaderEmail" name="formLeaderIntroEmail">

            <input type="hidden" name="processForm" value="true">
            <input type="hidden" name="groupCode" value="<%=groupCode%>">
            <input type="hidden" name="emailUserInfo" id="emailUserInfo" value="false">
            <input type="hidden" name="emailUserSample" id="emailUserSample" value="">

            <input type="hidden" name="emailLeaderInfo" id="emailLeaderInfo" value="">
            <input type="hidden" name="emailLeaderSample" id="emailLeaderSample" value="">

            <input type="hidden" name="emailTo2Input" id="emailTo2Input" value="">
            </form>


        <div class="row">
          <div class="col-sm-12" id="groupLeaderEmailContent" style="height:410px;">

            <div style="margin:160px auto 0px auto; width: 60px;" id="spinnerDivEmailLeaderInfo"><img src="/images/preloaders/default.gif"></div>

            <div class="alert alert-success" id="groupLeaderEmailSent" style="display: none;">
              <p>Email Sent to <%=leaderEmail%></p>
            </div>
            
              <h3 class="groupLeaderEmailPreview" style="margin-top:0px; padding-top:0px; display: none;">Email Preview</h3>

            <p class="groupLeaderEmailPreview" style="display: none;">Email Subject: Group Leader Instructions (Group <%=groupCode%>)</p>

          
            <iframe scrolling="yes" src="" name="iframeGroupLeaderEmail" id="iframeGroupLeaderEmail" style="width:100%; height:340px !important; overflow: scroll !important; border:0px; display: none;" ></iframe>       
          </div>
        </div>


      </div>

      <div class="modal-footer" style="height:65px;">

              <div class="form-group">
                <div class="col-sm-12 text-center" id="buttonRow">
                  <button type="button" class="btn btn-primary" id="btnEmailGroupLeaderSend" style="display: none;"><span class="glyphicon glyphicon-envelope"></span> Send to <%=leaderEmail%></button>

                  <button type="button" class="btn btn-default btn-danger pull-right" id="btnClose3" data-dismiss="modal" style="display: none;">Close</button>

              </div>
      </div>
    </div>
  </div>
</div>
</div>


<script>
$(document).ready(function(){

  // press Send button
  $( "#btnEmailGroupLeaderSend" ).click(function() {

    $('#iframeGroupLeaderEmail').hide();
    $('.groupLeaderEmailPreview').hide();
    $("#spinnerDivEmailLeaderInfo").fadeIn();
    $("#btnEmailGroupLeaderSend").hide();

    $("#emailLeaderSample").val("False");
    $("#emailLeaderInfo").val("True");

    console.log("emailLeaderSample= " + $("#emailLeaderSample").val())
    console.log("emailLeaderInfo= " + $("#emailLeaderInfo").val())

    $("#groupLeaderIntroEmailForm").submit();

  });


  // code to run when modal is opened
  $('#groupLeaderEmailModal').on('shown.bs.modal', function (e) {
      $('.btn').one('focus', function(e){$(this).blur();});
        $('#iframeGroupLeaderEmail').attr('src','group_tools3.asp?task=autoEmails&gc=<%=groupCode%>');
        $("#emailLeaderSample").val("True");
        $("#emailLeaderInfo").val("");
        $("#groupLeaderIntroEmailForm").submit();
  })

  // code to run when modal is closed
  $('#groupLeaderEmailModal').on('hidden.bs.modal', function () {
      $('#iframeGroupLeaderEmail').hide();
      $('.groupLeaderEmailPreview').hide();
      $("#spinnerDivEmailLeaderInfo").fadeIn();
      $("#btnEmailGroupLeaderSend").hide();
      $('#iframeGroupLeaderEmail').attr('src','');
      $("#groupLeaderEmailSent").hide();
      $( "#btnClose3").hide();
     })



});




</script>