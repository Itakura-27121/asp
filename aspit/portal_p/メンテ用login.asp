<% option explicit%><%   Response.Buffer = True%>
<%
'************************************************************************
'*  ファイル名　  :メンテ用login.asp
'*  機能概要　　　: メンテ用ログイン画面
'*  備考　　　　　: PocketFoods様専用ログイン画面
'*  更新履歴　　　: Rev 13.2.18 新規作成  by 田坂
'*          　　　: Rev 16.4.7  メンテナンスメッセージ変更  by tamura
'************************************************************************
%>

<html>
<head>
<title>ポータルログイン画面</title>
<style type="text/css">
<!-- td,th {font-size:9pt;} 
	 body { 
	 background-image: url("img/pfwall.gif");
	 background-repeat: no-repeat;
	 background-position-x: center 
	 }
-->
</style>
<meta http-equiv="Content-Type" content="text/html; charset=x-sjis">
<script language="JavaScript">
function csSetCookie(key,val){
         tmp = key+"="+escape(val)+ ";";
         tmp+= "expires=Fri, 31-Dec-2030 23:59:59;" ;
         document.cookie=tmp;
}
</script>
<script language="JavaScript">
function csGetCookie(key){
         tmp=document.cookie+";";
         tmp1=tmp.indexOf(key,0);
         if(tmp1 != -1){
            tmp = tmp.substring(tmp1,tmp.length);
            start=tmp.indexOf("=",0) + 1;
            end  =tmp.indexOf(";",start);
            return(unescape(tmp.substring(start,end)));
          }
          return("");
}
</script>

<%
    Dim strErr

    'default.asp>asBrowseChkからの引数
    strErr = Request("chk")
    ' Cookie確認結果
    If strErr = "err" Then
        Response.Write "</head>" & vbCrLf
        Response.Write "<body>" & vbCrLf
        Response.Write "<br><br><br><br>" & vbCrLf
        Response.Write "<center>" & vbCrLf
        Response.Write "<h3>当ページは、Cookieを有効に設定しないと正常に動作しません。<br><br>Cookieを有効に設定して、ログインし直して下さい。</h3>" & vbCrLf
        Response.Write "<br><br>" & vbCrLf
        Response.Write "<a href=""" & Application("TopPage") & """>Aspitホームへ移動する</a>" & vbCrLf
        Response.Write "</center>" & vbCrLf
        Response.Write "</body>" & vbCrlf
        Response.Write "</html>" & vbCrLf
        Response.End
    End If
%>
<script language="javascript">
<!--
function fnSubmit()
{
    if( window.document.frmLogin.UserID.value == '' ){
        alert("会員様コードを入力してください。") ;
        return ;
    }
    if( window.document.frmLogin.Password.value == '' ){
        alert("パスワードを入力してください。") ;
        return ;
    }
    window.document.frmLogin.submit() ;
}

//-->
</script>
</head>
<body nowrap>
<center>
<form method="post" action="logincheck.asp" name="frmLogin">

<table width="600" align="center">
	<tr>
		<td width="40%" align="left" valign="bottom">
			<b><font style="font-size:12pt">ＡＳＰシステム</font></b>
		</td>
		<td width="60%" align="left">		
		<p class="left">
			<img src="img/pflogo.jpg" WIDTH="214" HEIGHT="232">
		</p>
		</td>
	</tr>
</table>
<table align="center">
	<tr><td align="center" height="20px">
	</td></tr>
	<tr><td align="center">
	<% If Session("ErrMsg") <> "" Then %>
		<font color="#FF0000"><b><%= Session("ErrMsg") %></b></font>
	<% Else %>
<font style="font-size:11pt"><b>
先日よりご案内させて頂いておりましたが<br>
現在、定期メンテナンスを実施中につき、<br>
<b></font>

<font style="font-size:13pt" color="red"><b>
午前５時から７時まで<br>
ＡＳＰＩＴシステムをご利用頂けません。<br>
<b></font>
<br>
<font style="font-size:11pt"><b>
ご迷惑をお掛けし誠に申し訳ありませんが、<br>
メンテナンス完了予定の７時以降に再度アクセス頂けます様、<br>
よろしくお願い致します。<br>
<b></font>

	<% End If %>
	</td></tr>
</table>


</form>


<%
	Session("hidType") = ""
    Session("ComCD") = ""
    Session("LogonID") = ""
    Session("ErrMsg") = ""
%>
</body>
</html>
