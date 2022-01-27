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
'*  ファイル名　  : iframe_ShiKuChoSon.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 市区町村リストボックス（iframe_ShiKuChoSon）を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2007/07/30 Ver 7.7.30 新規追加　 by 大庭
'*  更新履歴　　　: 2007/09/19 Ver 7.9.19  ｢ｴﾘｱ｣｢地域｣｢配達予測時間｣機能追加 by 大庭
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
	Dim apintKenCd      '県CD
	Dim apstrShiTbl()   '対象市区町村 格納テーブル
	Dim apintShiResult
	Dim apintShiCnt
	
	Call asMain

sub asMain()
'************************************************************************
'*  関数名　    　: sub asMain() 
'*  版数　　　　　: 001
'*  機能概要　　　: メイン
'*  備考　　　　　:
'*  更新履歴　　　: 2007/07/30 Ver 7.7.30 新規追加　 by 大庭
'************************************************************************

	apintKenCd = Request("hidKenCd")
	
	On Error Resume Next
	
	'DB接続
	if not(cfConnectDatabase()) then
		asError(SQL_NG)
		exit sub
	end if
	
	'対象市区町村抽出
	if not (afGetShiku()) then
		call cfCloseDatabase
		exit sub
	end If

	call asCreateHTML()
	call cfCloseDatabase
	
end sub
%>
<%
function afGetShiku()
'************************************************************************
'*  関数名　　: function afGetShiku() 
'*  版数　　　: 001
'*  機能概要　: M_住所より検索条件の市区町村名を取得
'*  引数　　　: 無し
'*  戻り値　　: True: 正常 False: 異常
'*  備考　　　:
'*  更新履歴　: 2007/07/30 Ver 7.7.30 新規作成　 by 大庭
'*  更新履歴　: 2007/09/19 Ver 7.9.19  ｢ｴﾘｱ｣｢地域｣｢配達予測時間｣機能追加 by 大庭
'************************************************************************
	Dim xSql
	
	afGetShiku = false
	
	xSql = "select 着店CD,"
	xSql = xSql & " case when right(left(上位住所,4),1)='県'"
	xSql = xSql & "   then right(上位住所,len(上位住所) - 4)"
	xSql = xSql & "   else right(上位住所,len(上位住所) - 3) end as 市区町村"
	xSql = xSql & " from M_住所 where left(着店CD,2) = " & apintKenCd
	xSql = xSql & " group by 着店CD, 上位住所"
 
	apintShiResult = cfMkArraySearchData(xSql, apintShiCnt, apstrShiTbl, false)
	Select Case apintShiResult
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			call asError(0)
			exit function
		Case Else
			call asError(SQL_NG)
			Call csOutputLogtxt(apintShiResult, "afGetShiku(iframe_ShiKuChoSon.asp):"& Err.Description & "：" & xSql, "Error", "gmf830")
			exit function
	end select

	afGetShiku = True
	
end function
%>
<%
sub asCreateHTML()
'************************************************************************
'*  関数名　　: sub asCreateHTML() 
'*  版数　　　: 001
'*  機能概要　: 市区町村名リストボックスHTML作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2007/07/30 Ver 7.7.30 新規作成　 by 大庭
'************************************************************************
Dim xIdx
Dim xSelIdx

if request("hidShiIdx") ="" then
	xSelIdx = 0
else 
	xSelIdx = request("hidShiIdx")
end if

%>

<script language="JavaScript">
<!--//
function asjOnchg(){
	//parent.frmKoushin.hidDispFlg.value='0'
	parent.frmKoushin.selShi.value = frmShi.selShi.value;
	parent.frmMeisai.hidChoIdx.value = frmShi.hidChoIdx.value;
	parent.asReloadifraChoiki();
}
//-->
</script>
<html>
	<body height="20px" bgcolor="<%=MASTER_TABLE_FIELD%>" onload="asjOnchg();" >
		<table border="0" cellspacing="0" cellpadding="0" align="left"  width="100%" height="20px" valign="middle">
			<form name="frmShi">
			<td>
			<select name="selShi" style="width:100%" height="20px" onchange=";asjOnchg();parent.asjDisable();parent.asjClrTxt();">
		<%	for xIdx = 0 To UBound(apstrShiTbl, 2) %>
			<% if apstrShiTbl(0, xIdx) = xSelIdx then %>
				<option value="<%=apstrShiTbl(0, xIdx)%>" selected><%=apstrShiTbl(1, xIdx)%></option>	
			<% else%>
				<option value="<%=apstrShiTbl(0, xIdx)%>" ><%=apstrShiTbl(1, xIdx)%></option>
			<% end if %>	
		<%	next %>
			</select>
			<input type="hidden" name="hidChoIdx" value="<%=request("hidChoIdx")%>">
			</td>
			
		</form>
		</table>
	</body>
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