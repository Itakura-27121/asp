<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : iframe_Choiki.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 町域リストボックス（iframe_Choiki）を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2007/09/19 Ver 7.9.19 新規追加　 by 大庭
'*                : Rev 22.1.27 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by 横尾
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</HEAD>
<%
	Dim apintShiCD			'市町村CD（着店CD）
	Dim apstrChoikiTbl()	'対象町域名 格納テーブル
	Dim apintChoikiResult
	Dim apintChoikiCnt
	
Call asMain

sub asMain()
'************************************************************************
'*  関数名　    　: sub asMain() 
'*  版数　　　　　: 001
'*  機能概要　　　: メイン
'*  備考　　　　　:
'*  更新履歴　　　: 2007/09/19 Ver 7.9.19 新規追加　 by 大庭
'************************************************************************

	apintShiCD = Request("hidShiCd")
	
	On Error Resume Next
	
	'DB接続
	if not(cfConnectDatabase()) then
		asError(SQL_NG)
		exit sub
	end if
	
	'対象町域名抽出
	if not (afGetChoiki()) then
		call cfCloseDatabase
		exit sub
	end If

	call asCreateHTML()
	call cfCloseDatabase
	
end sub
%>
<%
function afGetChoiki()
'************************************************************************
'*  関数名　　: function afGetChoiki() 
'*  版数　　　: 001
'*  機能概要　: M_住所より検索条件の町域名を取得
'*  引数　　　: 無し
'*  戻り値　　: True: 正常 False: 異常
'*  備考　　　:
'*  更新履歴　: 2007/09/19 Ver 7.9.19 規追加　 by 大庭
'************************************************************************
	Dim xSql
	
	afGetChoiki = false
	
	xSql = "select 新郵便番号,町域名,ｶﾅ町域名 from M_住所 "
	xSql = xSql & "where 着店CD = " & apintShiCD
 
	apintChoikiResult = cfMkArraySearchData(xSql, apintChoikiCnt, apstrChoikiTbl, false)
	Select Case apintChoikiResult
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			call asError(0)
			exit function
		Case Else
			Call csOutputLogtxt(apintChoikiResult, "afGetChoiki(iframe_Choiki.asp):"& Err.Description & "：" & xSql, "Error", "gmf830")
			call asError(SQL_NG)
			exit function
	end select

	afGetChoiki = True
	
end function
%>
<%
sub asCreateHTML()
'************************************************************************
'*  関数名　　: sub asCreateHTML() 
'*  版数　　　: 001
'*  機能概要　: 町域名リストボックスHTML作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2007/09/19 Ver 7.9.19 規追加　 by 大庭
'************************************************************************
Dim xIdx
dim xSelIdx

if request("hidChoIdx") ="" then
	xSelIdx = 0
else 
	xSelIdx = request("hidChoIdx")
end if

%>

<script language="JavaScript">
<!--//
//データ入力部にデータセット
function asjDataSet(){
	var xChoiki = frmChoiki.selChoiki.value;
	parent.frmKoushin.selChoiki.value = frmChoiki.selChoiki.value;
	parent.frmKoushin.txtZip.value=xChoiki.substr(0,8);
	parent.frmKoushin.txtKen.value=parent.frmKoushin.selKenmei[parent.frmKoushin.selKenmei.selectedIndex].text;
	parent.frmKoushin.txtShi.value=parent.ifra_Shi.frmShi.selShi[parent.ifra_Shi.frmShi.selShi.selectedIndex].text;
	parent.frmKoushin.txtChoiki.value=frmChoiki.selChoiki[frmChoiki.selChoiki.selectedIndex].text;
	parent.frmKoushin.txtChiikiNm.value=frmChoiki.selChoiki[frmChoiki.selChoiki.selectedIndex].text;
	parent.frmKoushin.txtChiikiKana.value=xChoiki.substr(8,xChoiki.length);
    //parent.frmKoushin.hidDispFlg.value = "1"
}
//-->
</script>
<html>
	<body bgcolor="<%=MASTER_TABLE_FIELD%>" onload="parent.asjEnable();asjDataSet();">
		<table border="0" cellspacing="0" cellpadding="0" align="left" style="width:100%" height="20px" valign="middle">
			<form name="frmChoiki">
			<td>
			<select name="selChoiki"style="width:100%" height="20px" onchange="parent.asjClrTxt();asjDataSet();">
		<% for xIdx = 0 To UBound(apstrChoikiTbl, 2) %>
			<%if apstrChoikiTbl(0, xIdx) & apstrChoikiTbl(2, xIdx) = xSelIdx then%>
				<option value="<%=apstrChoikiTbl(0, xIdx)%><%=apstrChoikiTbl(2, xIdx)%>" selected ><%=apstrChoikiTbl(1, xIdx)%></option>	
			<%else%>
				<option value="<%=apstrChoikiTbl(0, xIdx)%><%=apstrChoikiTbl(2, xIdx)%>" ><%=apstrChoikiTbl(1, xIdx)%></option>	
			<%end if%>
		<% next %>
			</select>
			</td>
			</form>
		</table>
	</body>
	
<script language="JavaScript">
<!--//
	 //parent.frmKoushin.hidDispFlg.value = "1"
	//-->
</script>
</html>
<%
end sub
%>
<%
sub asError(xErrCd)
'************************************************************************
'*  関数名      : Sub asError() 
'*  版数        : 001
'*  機能概要    : ｴﾗｰ時処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/09/07 Ver 7.9.7 新規作成 By 大庭
'************************************************************************
%>
	<body OnLoad="frmErr.submit();">
	<form action="meisai.asp" method="post" name="frmErr" target="fraMeisai">
		<input type="hidden" name=hidErr value="<%=xErrCd%>">
	</form>
	</body>
<%
end sub
%>