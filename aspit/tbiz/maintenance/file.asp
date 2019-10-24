<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/const.asp"-->
<%
'************************************************************************
'*  ファイル名　  : maintenance/file.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ファイルアップロードインラインフレーム
'*  備考　　　　　:
'*  更新履歴	  : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache"> 
<meta http-equiv="Cache-Control" content="no-cache"> 
<meta http-equiv="Expires" content="0"> 
<link rel="StyleSheet" type="text/css" href="../common/ss_tbiz.css">
<title>ファイルアップロード</title>
<script Language="JavaScript">
<!--
history.forward();
-->
</script>
</head>
<%
	Dim apstrChuBunrui()
	Dim apintChuBunruiCnt
	Dim apstrSyoBunrui()
	Dim apintSyoBunruiCnt
	
	Dim apintDaiBunrui
	Dim apintChuBunrui
	Dim apstrChuBunruiFile
	Dim apstrDaiBunruiFile
	Dim apintPhase
	Dim apintUpdateFlg
		
	Dim apintErrorFlg 
	Dim apstrSysDate
	Dim apintHyojiFlg

	
	call Main

sub Main()

	'HTML作成
	call asEditHtml

end sub
%>
<%
sub asEditHtml()
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xIdx
Dim xDisabled
Dim xChuBunruiCd
Dim xSyoBunruiCd
Dim xKomokuNm
Dim xNissu
Dim xRyokin
Dim xRyokinHosoku
Dim xBiko
Dim xFileNmSyo
Dim xCssClass
Dim xServiceNm


%>
<html>
<body class="subWin">
<form action ="fileUpload.asp" method="post" enctype="multipart/form-data" name="frmFileUpload">
<input type="file" name="inputFile" style="width:100%">
<input type="hidden" name="hidChuFlg" value="<%=request("hidChuFlg")%>">
</form>
<script Language="JavaScript">
<!--
//-->
</script>

</body>
</html>
<%
end sub
%>