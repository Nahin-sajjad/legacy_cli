
<!-- Close Group Modal -->
<div class="modal fade" id="cgModal" tabindex="-1" role="dialog" aria-labelledby="cgModalLabel" data-keyboard='false' data-backdrop='static'>
  <div class="modal-dialog" role="document">
    <div class="modal-content">
      <div class="modal-header">
        <button type="button" class="close" data-dismiss="modal" aria-label="Close"><span aria-hidden="true">&times;</span></button>
          <div class="closeGroupText">
            <h3 class="modal-title" id="emailModalLabel">Close Group</h3>
          </div>        
          <div class="reopenGroupText">
            <h3 class="modal-title" id="emailModalLabel">Reopen Group</h3>
          </div>        

      </div>
      <div class="modal-body">
        <div class="closeGroupText">
          <p>Closing this group will prevent users from taking any Assessments. Users, however, will still be able to view their feedback results if the <strong>Results Viewing</strong> option is enabled.</p>
          
          <h4>Billing</h4>
          <p><strong>Once your group is closed, your account will automatically be invoiced</strong> for any unbilled, received Assessments in your group. Please note that as groups are invoiced every 30 days, it is possible that the invoice generated right now may include fewer Assessments than the total number of received Assessments in this group.</p>
        </div>
        <div class="reopenGroupText">
          <p>Reopening this group will allow users to take Assessments. You will need to manually re-enable access to each Assessment type by toggling the switch in the table on the Group Summary tab.</p>
          <h4>Billing</h4>
          <p>Any unbilled Assessments are invoiced every 30 days from the group start date, regardless of whether the group is currently Open or Closed.</p>
        </div>
      </div>
      <div class="modal-footer">
        <button type="button" class="btn btn-default" id="btnCgCancel" data-dismiss="modal">Cancel</button>
        <button type="button" class="btn btn-primary" id="btnCgConfirm" data-loading-text="<i class='fa fa-circle-o-notch fa-spin'></i> Processing"></button>
      </div>
    </div>
  </div>
</div>

<script type="text/javascript">

$("#groupCloseDropdown").click(function(){
  var devMode = 0;
  if (devMode == 1) {

    $.notify({
      title: '<strong>This feature is coming soon.</strong>',
      message: 'Your group will close on the <strong>END DATE</strong>. If you need to close or reopen it earlier, please contact CLI.'
    },{
      type: 'info'
    });

    } else {

    $('#cgModal').modal('show');
  }
});



$(document).ready(function(){

  $("#btnGroupCloseOpen").data('groupstatus','<%=groupClosed%>');
  var groupClosed = $("#btnGroupCloseOpen").data('groupstatus');

  if (groupClosed == "1") {
    $("#btnCgConfirm").html('Reopen group');
    
    $(".displayEndDate").css("display", "none");
    $(".displayEndDate").hide('');
    
    $(".displayDateClosed").css("display", "inline");
    $(".displayDateClosed").show('');

    $(".reopenGroupText").show('');
    $(".closeGroupText").hide('');

  } else {
    $("#btnCgConfirm").html('Close group');

    $(".displayEndDate").css("display", "inline");
    $(".displayEndDate").show('');

    $(".displayDateClosed").css("display", "none");
    $(".displayDateClosed").hide('');

    $(".reopenGroupText").hide('');
    $(".closeGroupText").show('');

  }

  $("#btnCgConfirm").click(function(){

    $("#btnCgConfirm").button('loading');
    $('#btnCgCancel').hide('');
    var groupstatus = $("#btnGroupCloseOpen").data('groupstatus');

    return $.ajax({
        url : '../tools/groupCloseReopen.asp?gc=<%=groupCode%>&groupstatus=' + groupstatus,
        type : 'GET',

        dataType:'json',
        success : function(data) {
          console.log(data);
          var groupData = data.openClosed;
          var groupDropdown = data.newgrouplist;
          //console.log("groupData=" + groupData);
          //console.log("groupDropdown=" + groupDropdown);
          $( "#groupDropDown" ).html( groupDropdown );


          if (groupData == "closed") {
            
            //console.log("data for closed: " + data)

            // get uninvoiced Assessments
              $.ajax({
                type: 'GET',
                url: "getJsonUnbilledAssessments.asp?gc=<%=groupCode%>",
                //data: assessments,
                //async: false,
                dataType: 'json',
                success: function (data1) {
                  //Do stuff with the JSON data
                  //console.log(assessments);
                  //console.log(data.assessments[0].ID);

                  var numInv = data1.assessments.length;
                  //console.log(numInv);
                  var numItems = data1.totals.length;

                  var invItemID = [];
                  var invType = [];
                  var invQt = [];
                  var invPrice = [];
                  var invName = [];

                  for(var j = 0; j < data1.totals.length; j++) {
                    var obj1 = data1.totals[j];

                    //console.log("itemID: " + obj1.itemID + ", " + "invType: " + obj1.invType + ", invCount: " +  obj1.invCount + ", invPrice: " + obj1.invPrice + ", " + "invTotal: " + obj1.invTotal);
                     
                    //console.log("numItems:" + numItems);


                    //console.log("obj1.invCount: " + obj1.invCount);

                    if (obj1.invCount != 0) {
                      //invTotals[j] = ("" + obj1.invName + "","" + obj1.invCount + "")
                      //invTotals[j] = (obj1.itemID, obj1.invName, obj1.invCount, obj1.invPrice)


                      invItemID.push(obj1.itemID);
                      invType.push(obj1.invType);
                      invQt.push(obj1.invCount);
                      invPrice.push(obj1.invPrice);
                      invName.push(obj1.invName);
                      var newInvoiceYes = 1;
/*
                      invQt[j]      = obj1.invCount;
                      invPrice[j]   = obj1.invPrice;
                      invName[j]    = data1.invName;
*/
                      //console.log( "invName[j]: " + invName[j] );
                    }

                    
                  }

                  //console.log( "invTotals invName: " + invName[1] );

            // end get uninvoiced Assessments data

            //create new invoice

                if(newInvoiceYes == 1){
                  $.post("createNewInvoice.asp?task=saveOrder&orderID=0&ID=<%=session("accountID")%>",
                  {
                    adjAmount:"",
                    adjText:"",
                    appCode:"",
                    charCount1: 250,
                    checkNum:"",
                    comments:"",
                    dateCancelled:"",
                    dateClosed:"",
                    datePaid:"",
                    discountDollars:"",
                    discountName:"",
                    discountPercent: 0,
                    groupCode: "<%=groupCode%>",

                    // item ID as found in products.items
                    itemID1: invItemID[0],
                    itemID2: invItemID[1],
                    itemID3: invItemID[2],
                    itemID4: invItemID[3],
                    itemID5: invItemID[4],
                    itemID6: invItemID[5],
                    
                    // long name of item
                    itemName1: invName[0],
                    itemName2: invName[1],
                    itemName3: invName[2],
                    itemName4: invName[3],
                    itemName5: invName[4],
                    itemName6: invName[5],

                    // short name of item (e.g., ASI, OASI)
                    itemNum1: invType[0],
                    itemNum2: invType[1],
                    itemNum3: invType[2],
                    itemNum4: invType[3],
                    itemNum5: invType[4],
                    itemNum6: invType[5],

                    // price of each Assessment
                    itemPrice1: invPrice[0],
                    itemPrice2: invPrice[1],
                    itemPrice3: invPrice[2],
                    itemPrice4: invPrice[3],
                    itemPrice5: invPrice[4],
                    itemPrice6: invPrice[5],

                    // quantity of each Assessment type
                    itemQty1: invQt[0],
                    itemQty2: invQt[1],
                    itemQty3: invQt[2],
                    itemQty4: invQt[3],
                    itemQty5: invQt[4],
                    itemQty6: invQt[5],

                    orderMethodID: 10,
                    orderTypeID: "<%=orderTypeID%>",
                    originalDateCancelled:"",
                    payMethodID: 1,
                    poNum:"",
                    shipDate:"",
                    shipMethodID: "12",
                    shipNum:"",
                    termsID: 3,
                    transactionID:"",
                    leaderEmail: "<%=leaderEmail%>"

                  },

                  function(data2, status){
                      console.log("new invoice created");
                      //alert("Data: " + data2 + "\nStatus: " + status);


                    for(var i = 0; i < data1.assessments.length; i++) {
                      var obj = data1.assessments[i];

                      $.post("groupCloseReopen.asp?gc=<%=groupCode%>&task=addAsmt",
                        {
                          task: "addAsmt",
                          invID: obj.ID,
                          orderID: data2,
                          invCost: obj.price,
                          lblversion: obj.lblversion,
                          itemID: obj.itemID
                        },
                        {
                          success : function(data3) {

                        }

                       });
                        console.log("ID: " + obj.ID + ", lblversion: " +  obj.lblversion + ", price: " + obj.price);

                      }

                        $.post("/admin/orders_display.asp?orderID=" + data2 + "&task=emailOrder&emailLeader=no",
                          {
                            task: "emailOrder",
                            gc: "<%=groupCode%>",
                            leaderEmail: "<%=leaderEmail%>",
                            orderID: data2
                          },
                          {
                            success : function(data5) {

                          }

                           });
                        
                  });

                }
              //end create new invoice

              $.post("groupCloseReopen.asp?gc=<%=groupCode%>",
                {
                  task: "sendClosedEmail",
                  gc: "<%=groupCode%>",
                  leaderEmail: "<%=leaderEmail%>",
                  leaderName: "<%=leaderName%>"
                },
                {
                  success : function(data4) {
                    console.log("send close group email");
                }

               });


              }
            });


            // we set this to "1" because the event listener is going to switch it to the opposite of whatever it is
            $("#btnGroupCloseOpen").data('groupstatus','1');

            var groupReturnText = "closed";
            //$("#btnGroupCloseOpen").removeClass('btn-success');
            //$("#btnGroupCloseOpen").addClass('btn-danger');
            $("#btnGroupCloseOpen").html('<span class="text-danger">GROUP IS CLOSED</span> <span class="caret text-danger"></span>');

            var today = new Date();
            var dd = today.getDate();
            var mm = today.getMonth()+1; //January is 0!
            var yyyy = today.getFullYear();
/*
            if(dd<10) {
                dd = '0'+dd
            } 

            if(mm<10) {
                mm = '0'+mm
            } */

            today = mm + '/' + dd + '/' + yyyy;

            $("#dateClosedText").html('DATE CLOSED: ' + today);



            $("#btnCgConfirm").html('Reopen group');
            $("#groupCloseDropdown").html('Reopen Group');

            $(".assessmentAccess").attr("data-status", "1");
            $('.assessmentAccess').bootstrapToggle('off');
            $('.assessmentAccess').bootstrapToggle('disable');
            $('.assessmentAccess').prop('disabled', true);
            $(".displayEndDate").hide('');
            $(".displayDateClosed").show('');
            $(".reopenGroupText").show('');
            $(".closeGroupText").hide('');

            } else {
              console.log("data for reopened: " + data)        
              $("#btnGroupCloseOpen").data('groupstatus','0');
              var groupReturnText = "reopened";
              //$("#btnGroupCloseOpen").removeClass('btn-danger');
              //$("#btnGroupCloseOpen").addClass('btn-success');
              $("#btnGroupCloseOpen").html('<span class="text-success">GROUP IS OPEN</span> <span class="caret text-success"></span>');
              $("#btnCgConfirm").html('Close group');
              $("#groupCloseDropdown").html('Close Group');
              $("#btnCgConfirm").removeClass('disabled');
              $('.assessmentAccess').bootstrapToggle('enable')
              $(".displayEndDate").show('');
              $(".displayDateClosed").hide('');
              $(".reopenGroupText").hide('');
              $(".closeGroupText").show('');

            }

          $('#cgModal').modal('hide');
          $('#btnCgCancel').show('');
          $("#btnCgConfirm").removeClass('disabled');
          $("#btnCgConfirm").prop('disabled', false);

          $.notify({
            message: 'Group <%=groupCode%> has been <strong>' + groupReturnText + '</strong><br>'
          },{
            type: 'success'
          });          

          //console.log("groupDropdown=" + groupDropdown)

          }


      });
  });
});
 


</script>