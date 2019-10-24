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
'*  機能概要　　　: FC買掛締処理の検索画面表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/03/29 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
</head>

<%

Dim aplngKigyoCd		'企業CD
Dim apstrShime()		'締日
Dim apShimeCnt			'締日件数
Dim	apShimeResult		'締日取得結果
Dim apstrKigyoMData()	'親企業
Dim aplngKigyoCnt		'親企業件数

	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call asMain()
			'DB切断
			call cfCloseDatabase
		end if
	end if

Sub asMain()
	
	aplngKigyoCd=Session("WK_ComCd")
	if Not(afGetKigyo()) then exit sub
	if Not(afGetShimeDay()) then exit sub
	call asEditHTML()
	
end sub
%>

<%
function afGetShimeDay()
'************************************************************************
'*  関数名　　: afGetShimeDay() 
'*  版数　　　: 001
'*  機能概要　: 締日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/25 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql

	afGetShimeDay = false

	'SQL作成		
	xSql = "SELECT 0,締日,CASE WHEN 締日=99 THEN '末日' ELSE convert(varchar,締日) END FROM (SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & aplngKigyoCd & ") WK_FCマスタ"
	xSql = xSql & " INNER JOIN M_店舗仕入先選択 "
	xSql = xSql & "  ON WK_FCマスタ.企業CD=M_店舗仕入先選択.企業CD"
	xSql = xSql & "  AND WK_FCマスタ.店舗CD=M_店舗仕入先選択.店舗CD"
	xSql = xSql & " INNER JOIN M_企業仕入先 "
	xSql = xSql & "  ON M_店舗仕入先選択.企業CD=M_企業仕入先.企業CD"
	xSql = xSql & "  AND M_店舗仕入先選択.仕入先CD=M_企業仕入先.仕入先CD"
	xSql = xSql & " GROUP BY 締日"
	xSql = xSql & " UNION SELECT M_企業仕入先.企業CD,締日,CASE WHEN 締日=99 THEN '末日' ELSE convert(varchar,締日) END FROM (SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & aplngKigyoCd & ") WK_FCマスタ"
	xSql = xSql & " INNER JOIN M_店舗仕入先選択 "
	xSql = xSql & "  ON WK_FCマスタ.企業CD=M_店舗仕入先選択.企業CD"
	xSql = xSql & "  AND WK_FCマスタ.店舗CD=M_店舗仕入先選択.店舗CD"
	xSql = xSql & " INNER JOIN M_企業仕入先 "
	xSql = xSql & "  ON M_店舗仕入先選択.企業CD=M_企業仕入先.企業CD"
	xSql = xSql & "  AND M_店舗仕入先選択.仕入先CD=M_企業仕入先.仕入先CD"
	xSql = xSql & " GROUP BY 締日,M_企業仕入先.企業CD"
	xSql = xSql & " ORDER BY 1,2"

	'検索データの取得
	apShimeResult=cfMkArraySearchData(xSql,apShimeCnt,apstrShime,false)
	select case apShimeResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function
	end select

	afGetShimeDay = true

end function
%>

<%
function afGetKigyo()
'************************************************************************
'*  関数名　　: afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: FC登録先企業取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/25 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql

	afGetKigyo = false
	
	'FC登録先企業の取得
	xSql = " SELECT M_店舗.企業CD,M_企業.企業略称 FROM M_店舗,M_企業" 
	xSql = xSql & "  WHERE M_店舗.企業CD = M_企業.企業CD" 
	xSql = xSql & "    AND M_店舗.FCｵｰﾅｰ企業CD = " & aplngKigyoCd
	xSql = xSql & " GROUP BY M_店舗.企業CD,M_企業.企業略称,M_企業.締日"
	xSql = xSql & " UNION SELECT 0,'選択なし' FROM M_企業"
	xSql = xSql & "        WHERE M_企業.企業CD=" & aplngKigyoCd 
	xSql = xSql & " ORDER BY 1" 

	'検索データの取得
	select case cfMkArraySearchData(xSql,aplngKigyoCnt,apstrKigyoMData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit function
	end select

	afGetKigyo = true
	
end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2004/03/25 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xYearFst	'選択年開始
Dim xYearLst	'選択年終了
Dim xIdx		'ｲﾝﾃﾞｯｸｽ

	'選択年開始、選択年終了セット
	xYearFst = DatePart("yyyy",dateadd("yyyy",-1,now))
	xYearLst = DatePart("yyyy",dateadd("yyyy",1,now))

	call csChgSecondListValue

	cgstrSecondValueNm	= "valShime"								'締日リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtShime"									'締日リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntShime"								'締日リスト企業毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoMData,cgintFirst)					'配列セット(企業)
	call csMoveArray(apstrShime,cgintSecond)						'配列セット(締日)
	call csMakeSecondArray(apShimeResult,aplngKigyoCnt,0,0,1,2)		'Java配列セット
	
%>	
<BODY onload="csChgSecondListValue(frmList.selShime,frmList.selKigyo.selectedIndex,null,false,true,valShime,txtShime,cntShime);">
	<form action="meisai.asp" method="post" name="frmList" target="fraMeisai" onsubmit="return false">
	<table BORDER="1" CELLSPACING="1" CELLPADDING="2">
		<tr height="23px">
		<td NOWRAP WIDTH="65px" bgcolor="<% = BUYING_TABLE_TITLE %>">
			<font color="white">締年月</font></td>
		<td noWrap width="150px" bgcolor="<% = BUYING_TABLE_FIELD %>">
			<select id="idYear" name="selYear" style="HEIGHT:100%; WIDTH: 55px">
<%
		for xIdx = xYearFst to xYearLst
			if xIdx = cint(DatePart("yyyy",now)) then	'システム年か？%>
				<option value="<%=xIdx%>" selected><%=xIdx%></option>
<%			else	%>
				<option value="<%=xIdx%>"><%=xIdx%></option><%
			end if			
		next 
%>
			</select>年
			<select id="idMonth" name="selMonth" style="HEIGHT:100%; WIDTH: 40px">
<%
			for xIdx = 1 to  12
				if xIdx = cint(DatePart("m",now)) then	'システム月か？%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
<%				else	%>
					<option value="<%=xIdx%>"><%=xIdx%></option><%
				end if			
			next 
%>
			</select>月</td>
			<td bgcolor="<% = BUYING_TABLE_FIELD %>" width="80px"> 
				<input type="button" name="btnReset" value="入力リセット" style="width:100%" onclick="reset();frmList.selShime.selectedIndex=0;"></td></tr>
		<tr HEIGHT="20px">
			<td NOWRAP bgcolor="<% = BUYING_TABLE_TITLE %>">
				<font color="white">企業名</font></td>
			<td NOWRAP bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="2">
				<select size="1" id="idselKigyo" name="selKigyo" style="WIDTH:100%" 
				 onchange="csChgSecondListValue(frmList.selShime,frmList.selKigyo.selectedIndex,null,false,true,valShime,txtShime,cntShime);">
<%
					call csMakeList(apstrKigyoMData,0,1,null,false,aplngKigyoCnt)
%>
		</select></td></tr>
		<tr height="54px">
		<td NOWRAP bgcolor="<% = BUYING_TABLE_TITLE %>">
			<font color="white">締日</font></td>
		<td noWrap bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="2">
			<select id="idShime" name="selShime" style="HEIGHT:100%; WIDTH: 100%" size="3" multiple>
			</select></td></tr>
		<tr HEIGHT="20px">
			<td NOWRAP bgcolor="<% = BUYING_TABLE_TITLE %>">
				<font color="white">表示順</font></td>
			<td NOWRAP bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="2">
				<input type="radio" name="rdoSort" value="1" checked>企業優先
				<input type="radio" name="rdoSort" value="2">仕入先優先</td></tr>
		</table></td>
		</form>
	</td></tr></table>
<%
end sub
%>


<%
Sub asErrorHTML(pErrCd)
'************************************************************************
'*  関数名　　: asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/25 Ver 001 版数を001とする  by 山村
'************************************************************************

	'HTML作成
%>
<body onload="parent.location.href='data_none.asp?pErr='+<%=pErrCd%>;"></body>

</html>

<%	
end sub
%>

