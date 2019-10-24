<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索条件を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/08/23 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">

<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
<script Language="JavaScript">
<!--
// クッキーに値を保存
function asSetCookie(){
var jNo;
	if (frmSearch.radDiplay[0].checked==true){
		jNo=0;
	}else{
		jNo=1;
	}
	csSetCookie("DefaultCheck", jNo);
}

// クッキー値を取得
function asGetCookie()
{
var jNo;
	jNo = csGetCookie("DefaultCheck");
	if (jNo==""){jNo=0;}
	frmSearch.radDiplay[jNo].checked = true;
}
//-->
</script>
</head>
<%
Dim aplngKigyoCd				'ﾛｸﾞｲﾝ企業コード
Dim apstrFcKigyo()				'FCジー企業格納用
Dim apintFcKigyoCnt				'FCジー企業件数
Dim apstrShimeData()			'締データ
Dim apintShimeCnt				'締データ件数
	
	'ﾒｲﾝ
	Call csSetCookie
	Call csGetCookie
	call Main
	'DB接続解除
	call cfCloseDatabase

Sub Main()


	'セッションチェック
	if not cfSessionChk then exit sub
	'ｾｯｼｮﾝ情報を変数に格納
	aplngKigyoCd = Session("wk_ComCD")

	'データベース接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(90)
	end if

	call asEditHTML
	
end sub
%>

<%
sub asEditHTML()
'************************************************************************
'*  関数名　　: sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の締日パターンデータセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xDefMonth		'デフォルト値
Dim xSysDay			'システム日
Dim xIdx			'ループカウンタ

	
	xDefMonth=now()
	xSysDay = DatePart("d",xDefMonth)
	
	'企業仕入先マスタを検索し、データを配列に格納
	if Not(afGetMst) then exit sub
	
	for xIdx=0 to apintShimeCnt-1
		if cint(xSysDay)<cint(apstrShimeData(0,xIdx)) then
			xDefMonth=DateAdd("m",-1,xDefMonth)
			exit for
		end if
	next
	
%>
<body onload="asGetCookie();">

	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table WIDTH="350px" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td NOWRAP WIDTH="20%" HEIGHT="20px" bgcolor="<% = BUYING_TABLE_TITLE %>">
		<font color="white">締年月</font>
		</td>
		<td noWrap width="50%" HEIGHT="20px" bgcolor="<% = BUYING_TABLE_FIELD %>">
			<select id="Shime_Year" name="Shime_Year" style="HEIGHT: 20px; WIDTH: 55px">
<%
	for xIdx = DatePart("yyyy",xDefMonth)-2 to  DatePart("yyyy",xDefMonth)
		if xIdx = cint(DatePart("yyyy",xDefMonth)) then	'システム年か？%>
			<option value="<%=xIdx%>" selected><%=xIdx%></option>
		<%else%>
			<option value="<%=xIdx%>"><%=xIdx%></option><%
		end if			
	next 
%>
			</select>年
			
	<%'月Fromセット%>
			<select id="Shime_Month" name="Shime_Month" style="HEIGHT: 20px; WIDTH: 40px">
			<%
			for xIdx = 1 to  12
				if xIdx = cint(DatePart("m",xDefMonth)) then	'システム月か？%>
					<option value="<%=cfZeroFmt(xIdx,2)%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option><%
				end if			
			next 
			%>
			</select>月
		</td>
		<td width="30%" rowspan="3" bgcolor="<% = BUYING_TABLE_FIELD %>" align="center">
			<input type="button" onclick="reset();asGetCookie();" value="入力リセット" id=button1 name="btnReset"></td>
	</tr>
	<tr>
		<td NOWRAP bgcolor="<% = BUYING_TABLE_TITLE %>">
		<font color="white">締日</font>
		</td>
		<td NOWRAP bgcolor="<% = BUYING_TABLE_FIELD %>">
			<select id="selShimebiList" name="selShimebiList" style="WIDTH: 100%" multiple size="3">
<%	call csMakeList(apstrShimeData,0,1,"NOSELECT",true,apintShimeCnt)	%>
			</select></td></tr>
	<tr height="23px">
		<td NOWRAP bgcolor="<% = BUYING_TABLE_TITLE %>"><font color="white">表示</font></td>
		<td noWrap bgcolor="<% = BUYING_TABLE_FIELD %>">
			<input type="radio" name="radDiplay" value="0" checked>企業-仕入先
			<input type="radio" name="radDiplay" value="1">企業</td></tr>
	<tr height="23px">
		<td NOWRAP bgcolor="<% = BUYING_TABLE_TITLE %>"><font color="white">企業名(E)</font></td>
		<td noWrap bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="2">
			<select name="selFcKigyo" size="1" style="width:100%">
<%	call csMakeList(apstrFcKigyo,0,1,null,true,apintFcKigyoCnt)	%>
			</select></td></tr>
			
			
	</table>

	</form>
		
</body>
</html>
<%
end sub
%>

<%
function afGetMst()
'************************************************************************
'*  関数名　　: afGetMst() 
'*  版数　　　: 001
'*  機能概要　: マスタ情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/24 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 

	afGetMst=false
	
	'対象企業取得
	xSql = "SELECT M_企業.企業CD,M_企業.企業名称"
	xSql = xSql & " FROM M_企業"
	xSql = xSql & " INNER JOIN M_FC管理"
	xSql = xSql &    " ON M_企業.企業CD=M_FC管理.FCｵｰﾅｰ企業CD"
	xSql = xSql & " WHERE M_企業.企業CD IN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aplngKigyoCd & ")"
	xSql = xSql &   " AND M_FC管理.企業CD=" & aplngKigyoCd
	xSql = xSql &   " AND M_FC管理.仕入請求率<>0"
	xSql = xSql & " GROUP BY M_企業.企業CD,M_企業.企業名称"
	xSql = xSql & " ORDER BY M_企業.企業CD"
	select case cfMkArraySearchData(xSql,apintFcKigyoCnt,apstrFcKigyo,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function
	end select

	'対象仕入先取得(締日)		
	xSql = "SELECT M_企業仕入先.締日,CASE WHEN M_企業仕入先.締日=99 THEN '月末' ELSE CONVERT(varchar,M_企業仕入先.締日) END 締日名"
	xSql = xSql & " FROM M_企業仕入先"
	xSql = xSql & " INNER JOIN (SELECT M_店舗仕入先選択.企業CD,M_店舗仕入先選択.仕入先CD FROM M_店舗仕入先選択"
	xSql = xSql &             " INNER JOIN (SELECT 企業CD,店舗CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aplngKigyoCd & ") WK_FC店舗"
	xSql = xSql &             " ON M_店舗仕入先選択.企業CD=WK_FC店舗.企業CD"
	xSql = xSql &             " AND M_店舗仕入先選択.店舗CD=WK_FC店舗.店舗CD) WK_FC企業"
	xSql = xSql &    " ON M_企業仕入先.企業CD=WK_FC企業.企業CD"
	xSql = xSql &   " AND M_企業仕入先.仕入先CD=WK_FC企業.仕入先CD"
	xSql = xSql & " INNER JOIN M_FC管理"
	xSql = xSql &    " ON M_企業仕入先.企業CD=M_FC管理.FCｵｰﾅｰ企業CD"
	xSql = xSql & " WHERE M_FC管理.企業CD=" & aplngKigyoCd
	xSql = xSql &   " AND M_FC管理.仕入請求率<>0"
	xSql = xSql & " GROUP BY M_企業仕入先.締日 "
	xSql = xSql & " ORDER BY M_企業仕入先.締日"		
	select case cfMkArraySearchData(xSql,apintShimeCnt,apstrShimeData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function
	end select

	afGetMst = true

end function
%>




<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: pErr:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/24 Ver 001 版数を001とする  by 山村
'************************************************************************

	'HTML作成
%>
<script language="JavaScript">
<!--
	parent.location.href="error.asp?hidErr=<%=pErr%>";
//-->
</script>

<body>
</body>
</html>
<%	
end sub
%>

