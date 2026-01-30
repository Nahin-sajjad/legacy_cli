<style>

.navbar-brand {
  padding: 0px; /* firefox bug fix */
  margin-top: 0px;
}
.navbar-brand>img {
  margin-top: 5px;
  height: 40px;
  padding: 0 ; /* firefox bug fix */
  width: auto;
}

.glyphCustom{
  color: #666;
}
</style>

<nav class="navbar navbar-default navbar-custom">
  <div class="container">
    <!-- Brand and toggle get grouped for better mobile display -->
    <div class="navbar-header">
      <button type="button" class="navbar-toggle collapsed" data-toggle="collapse" data-target="#bs-example-navbar-collapse-1" aria-expanded="false">
        <span class="sr-only">Toggle navigation</span>
        <span class="icon-bar"></span>
        <span class="icon-bar"></span>
        <span class="icon-bar"></span>
      </button>
      <a class="navbar-brand" href="/tools/account.asp">
        <img alt="Brand" src="/images/logo-for-rc-white-40h.png" style="display: inline-block; float:left;"><span class="navbar-text">Certified Associates' Resource Center</span></a>
    </div>


    <!-- Collect the nav links, forms, and other content for toggling -->
    <div class="collapse navbar-collapse" id="bs-example-navbar-collapse-1">
      <ul class="nav navbar-nav navbar-right" >
        <li class="dropdown navPages"  id="navGRPS">
          <a href="#" class="dropdown-toggle" data-toggle="dropdown" role="button" aria-haspopup="true" aria-expanded="false">Groups <span class="caret"></span></a>
          <ul class="dropdown-menu" id="groupDropDown">
            <% response.write(session("getRCGroupList")) %>
          </ul>

        </li>
        <li id="navCNG" class="navPages"><a href="/tools/group_request.asp">Create New Group</a></li> 
        <li id="navINFO" class="navPages"><a href="/tools/resources.asp">Info / Docs</a></li> 
        <li id="navORDS" class="navPages"><a href="/tools/account_orders.asp">Orders</a></li> 
        <li class="dropdown navPages" id="navPRFL">
          <a href="#" class="dropdown-toggle" data-toggle="dropdown" role="button" aria-haspopup="true" aria-expanded="false">
          <span class="glyphicon glyphicon-user"></span> 
           <span class="caret"></span></a>
          <ul class="dropdown-menu certAssoc">
            <li style="text-align: center; margin-right:15px;"><h4 style="padding-top:10px;"><span href="/tools/groups.asp" class="disabledCA_Name"><%=session("memberName")%><br><em><span style="font-weight: normal;">Certified Associate</span></em></span></h4></li>
            <li role="separator" class="divider"></li>
            <li><a href="/tools/account_edit.asp"><span class="glyphicon glyphicon-user glyphCustom"></span> User Profile</a></li>
            <li><a href="/tools/passwordChange.asp"><span class="glyphicon glyphicon-lock glyphCustom"></span> Change Password</a></li>
            <li role="separator" class="divider"></li>
            <li><a href="/documents/Price Schedule_11.20.17.pdf" target="_blank"><span class="glyphicon glyphicon-usd glyphCustom"></span> Pricing Schedule</a></li>
            <li role="separator" class="divider"></li>
            <li><a href="/tools/account_login.asp?task=logout"><span class="glyphicon glyphicon-log-out glyphCustom"></span> Logout</a></li>
          </ul>
        </li>
      </ul>
    </div><!-- /.navbar-collapse -->
  </div><!-- /.container-fluid -->
</nav>