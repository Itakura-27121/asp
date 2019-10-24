<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : login.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ログイン画面を表示
'*  備考　　　　　: PDA専用ﾛｸﾞｲﾝ画面
'*  更新履歴　	  : 2008/05/07 Rev 8.5.7 新規作成  by tamura
'*  更新履歴　	  : 2008/06/13 Rev 8.6.13 解像度判定の方法変更  by ohba
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp" -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ログオン画面</title>
<link rel="StyleSheet" type="text/css" href="<%=PDA_PORTAL_S_STYLESHEET%>">

<% 
    Dim strErr

    strErr = Request("chk")
    ' Cookie確認結果
    If strErr = "err" Then
    %>
        </head>
			<body>
				<br><br><br><br>
					<center>
						<h3>当ページは、Cookieを有効に設定しないと正常に動作しません。
						<br><br>Cookieを有効に設定して、ログインし直して下さい。</h3>
						<br><br>
						<a href " & Application("TopPage") & """>Aspitホームへ移動する</a>
					</center>
			</body>
        </html>
<%		Response.End
	End If

  %>  
<script Language="javascript">

<%'スタイルシート切替%>
<%if InStr(request.ServerVariables("HTTP_USER_AGENT"),"WS003SH")=0 then%>
	if(screen.height==320){
		asjChangeCSS('<%=PDA_PORTAL_S_STYLESHEET%>')
	}else{
		asjChangeCSS('<%=PDA_PORTAL_B_STYLESHEET%>')
	}

	function asjChangeCSS(vURL){
		var xObj = document.getElementsByTagName("link");
		for (var xIdx=0; xIdx<xObj.length; xIdx++){
			if (xObj[xIdx].type == "text/css"){xObj[xIdx].href = vURL;}
		}
	}
<%end if%>

<%'解像度判定（変数セット）%>
function afOnLoad(){
	<%if InStr(request.ServerVariables("HTTP_USER_AGENT"),"WS003SH")>0 then%>
		frmLogin.hidKaizoudoFlg.value=0
	<%else%>
		if(screen.height==320){
			frmLogin.hidKaizoudoFlg.value=0
		}else{
			frmLogin.hidKaizoudoFlg.value=1
		}
	<%end if%>
}

<%'ブランクチェック%>
function txtchk(){
	if (csFuncIsBlank(frmLogin.KigyoCD,'企業コード')==false){return false;}	
	if (csFuncIsCode(frmLogin.KigyoCD)==false){return false;}
	if (csFuncIsBlank(frmLogin.UserID,'会員様コード')==false){return false;}
	if (csNum_HankakuMojiChk(frmLogin.UserID)==false){return false;}
	if (csFuncIsBlank(frmLogin.Password,'パスワード')==false){return false;}
	
	
	return true;
}
<%'ｸｯｷｰﾁｪｯｸ⇒ｻﾌﾞﾐｯﾄ%>
function asRedirect(){
    if(navigator.cookieEnabled == false)
    {
        location.replace ('login.asp?chk=err') ;
    }else{
		csSetCookie('xval','aaa');
		if(csGetCookie('xval')==""){
		   location.replace ('login.asp?chk=err') ;
		}else{
			frmLogin.submit();
		}
    }
}
<%'クッキー保存%>
function csSetCookie(key,val){
         tmp = key+"="+escape(val)+ ";";
         document.cookie=tmp;
}
<%'クッキー取得%>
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
<%'半角英数文字ﾁｪｯｸ%>
function csNum_HankakuMojiChk(txtBox)
{
	var xValue=txtBox.value;
	var i=0;
	var xChkMoji

	<%'半角全角スペースを削除%>
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	<%'NULLはOK%>
	if (xValue == ""){
		txtBox.value = xValue;
	}else{
		if (xValue=="" && txtBox.value!=""){
			xValue = "0";
		}
		xChkMoji = "0123456789"
		xChkMoji += "abcdefghijklmnopqrstuvwxyz"
		xChkMoji += "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
		
		for (i=0; i<xValue.length; i++)
		{
			if (xChkMoji.indexOf(xValue.charAt(i),0) < 0){
				alert("半角英数文字で入力してください");
				if(txtBox.disabled == false){
					txtBox.focus();
				}
				return false;
			}
		}
	}
	return true;
}
<% call csFuncIsBlank%>
<% call csFuncIsCode%>
</script>
</head>
<%

	call asEditHtml

sub asEditHtml
%>
<body onload="afOnLoad();frmLogin.KigyoCD.focus();">
	<form action="logincheck.asp" method="post" name="frmLogin" target="_self">
		<table width="100%" height="100%" align="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<input type="hidden" name="hidKaizoudoFlg" value="<%=request("hidKaizoudoFlg")%>">
			<tr height="20%">
				<td class="txtTitle" align="center" colspan="2">
					ASPIT  ログオン
				</td>
			</tr>
			<tr height="20%">
				<td Class="txtMongon" align="center" colspan="2">
				<% if Trim(Session("ErrMsg"))="" then	%>
						企業コード・会員様コード・パスワードを<br>
						入力してログオンしてください
				<% else	%>
					<font color="red">
						<%=Trim(Session("ErrMsg"))	%>
					</font>
				<% end if	%>
				</td>
			</tr>
			<tr height="30%">
				<td width="100%" align="center" colspan="3">
					<table width="100%" height="100%" align="center" valign="middle" BORDER="0" CELLSPACING="2" CELLPADDING="0">
						<tr height="30%">
							<td class="Kara">
							</td>
							<td Class="txtbgcolor" nowrap>
								&nbsp;企業コード&nbsp;
							</td>
							<td width="5%">
							
							</td>
							<td Class="Txt_TD">
								<input type="text" name="KigyoCD" maxlength="8" Class="Txt">
							</td>
							<td width="5%">
							
							</td>
						</tr>
						<tr height="30%">
							<td class="Kara">
							</td>
							<td Class="txtbgcolor" nowrap>
								&nbsp;会員様コード&nbsp;
							</td>
							<td width="5%">
							
							</td>
							<td Class="Txt_TD">
								<input type="text" name="UserID" maxlength="8" Class="Txt">
							</td>
							<td width="5%">
							
							</td>
						</tr>
						<tr height="30%">
							<td class="Kara">
							</td>
							<td Class="txtbgcolor" nowrap>
								&nbsp;パスワード&nbsp;
							</td>
							<td width="5%">
							
							</td>
							<td Class="Txt_TD">
								<input type="password" name="Password" maxlength="8" Class="Txt">
							</td>
							<td width="5%">
							
							</td>
						</tr>
					</table>
				</td>
			</tr>
			<tr width="100%" height="25%">
				<td width="50%" align="center">
					<input type="button" name="btnLogon" value="ログオン" onclick="if(txtchk()){asRedirect();}" Class="Btn">
				</td>
				<td width="50%" align="center">
					<input type="button" name="btnEnd" value="閉じる" onclick="top.window.close();" Class="Btn">
				</td>
			</tr>
			<tr height="5%">			
			</tr>
		</table>
	</form>
<%
    Session("ComCD") = ""
    Session("LogonID") = ""
    Session("ErrMsg") = ""
    Session("IPErrMsg") = ""
    Session("ErrMsg2") = ""
%>
</body>
</html>

<%
end sub

%>



