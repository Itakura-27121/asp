<%
    option explicit
    Response.Buffer = True
'************************************************************************
'*  ファイル名    :メンテ用login.asp
'*  機能概要      : メンテ用ログイン画面
'*  備考          : メンテ用ログイン画面
'*  更新履歴      : Rev 13.2.18 新規作成  by 田坂
'*                : Rev 15.3.4  画像、メッセージ変更  by 田坂
'************************************************************************
%>
<html>
<head>
<title>ポータルログイン画面</title>
<style type="text/css"><!-- td,th {font-size:9pt} --></style>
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

    ' BrowseChk.aspからの引数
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
    if( window.document.frmLogin.KigyoCD.value == '' )
    {
        alert("企業コードを入力してください。") ;
        return ;
    }
    if( window.document.frmLogin.UserID.value == '' )
    {
        alert("会員様コードを入力してください。") ;
        return ;
    }
    if( window.document.frmLogin.Password.value == '' )
    {
        alert("パスワードを入力してください。") ;
        return ;
    }

	
	csSetCookie('comcd',window.document.frmLogin.KigyoCD.value);
	csSetCookie('userid',window.document.frmLogin.UserID.value);
	csSetCookie('psw',window.document.frmLogin.Password.value);
	
    window.document.frmLogin.job.value = '1';
    window.document.frmLogin.submit() ;
}
function fnBack()
{
    window.document.frmLogin.job.value = '2'
    window.document.frmLogin.submit() ;
}
//-->
</script>
</head>
<body onload="">
<center>
<img src="img/logon-title-maintenance.gif">
<br>
<br>

<font style="font-size:11pt"><b>
先日よりご案内させて頂いておりましたが<br>
現在、定期メンテナンスを実施中につき、<br>
<b></font>

<font style="font-size:13pt" color="red"><b>
午前３時から８時まで<br>
ＡＳＰＩＴシステムをご利用頂けません。<br>
<b></font>
<br>
<font style="font-size:11pt"><b>
ご迷惑をお掛けし誠に申し訳ありませんが、<br>
メンテナンス完了予定の８時以降に再度アクセス頂けます様、<br>
よろしくお願い致します。<br>
<b></font>

<br>
<form method="post" action="logincheck.asp" name="frmLogin">
<table>
<tr>
</tr>
<tr>
</tr>
<tr>
</tr>
<tr>
<td align="center">
</td>
<td align="center">
<span style="cursor:hand">
<br>
<img id="img02" src="img/back-a.gif" alt="クリックするとASPITホームページに移動します。" onclick="fnBack();" onmouseover="img02.src='img/back-b.gif';" onmouseout="img02.src='img/back-a.gif';" WIDTH="61" HEIGHT="60">
</span>
</td>
</tr>
</table>
<input type="hidden" name="job" value="0">
</form>
</center>
<%
'-----------------------------------------------追加分 Cosmic -sta
	Session("hidType") = ""
'--------------------------------------------------------------end
    Session("ComCD") = ""
    Session("LogonID") = ""
    Session("ErrMsg") = ""
%>
</body>
</html>
