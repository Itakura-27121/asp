<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : fileupload.asp
'*  機能概要    : 明細画面を表示
'*  備考        : FDB商品情報登録画面
'*  更新履歴    : 2008/12/18 Rev 8.12.18 新規作成  by 土井
'*              : Rev 22.1.13  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xUserAgent
Dim xTarget
    xUserAgent = LCase(Request.ServerVariables("HTTP_USER_AGENT"))
    If InStr(xUserAgent, "msie") > 0 Or InStr(xUserAgent, "trident") > 0 Then
        xTarget = "fraMeisai"
    Else
        xTarget = "_self"
    End If
%>
<html>
<head>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<base target="_top">
</head>
<script language="JavaScript">
<!--
//画像戻るボタン押下
function asBack(intKubun)
{

	if (intKubun=='') {
	} else {
		parent.frmMeisai.hidKubun.value = intKubun
		//Rev 9.11.4 hashimoto---s
		//if (intKubun==9 || intKubun==10 || parent.frmMeisai.hidModoru.value=='modoru') {
		if (intKubun==9 || intKubun==10 || intKubun==99 || parent.frmMeisai.hidModoru.value=='modoru') {
			parent.frmMeisai.hidPhase.value = 2
		} else {
			parent.frmMeisai.hidPhase.value = 1
		}
		parent.frmMeisai.hidBtnClick.value = ""
		parent.frmMeisai.submit();
	}
}

//-->
</script>
<script language="JavaScript1.2" fptype="dynamicanimation" src="../../../food/common/animate.js">
</script>


<body onunload="asBack(<%=Request("hidKubun")%>);">
<form action ="fileup_execute.asp" method="post" enctype="multipart/form-data" name="frmFileUp" target="<%=xTarget%>">
<table width="95%" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
	<tr>
		<%
		SESSION("Wk_WkTime") = Request("hidWkTime")
		if len(Request("hidKubun")) = 1 then
			SESSION("Wk_Kubun") = "0" & Request("hidKubun")
		else
			SESSION("Wk_Kubun") = Request("hidKubun")
		end if
		%>
		<td class="tdHeadNormal" width="30%">&nbsp;&nbsp;<font class="fontNormal">ファイルアップロード</font></td>
		<td class="tdData" width="70%">
		<% if SESSION("HyojiFlg")<>2 then %>
		<input type="file" name="uploadfile" value="" size="80%">
		<% end if %>
		</td>
	</tr>
</table>
</form>
</body>
</html>
