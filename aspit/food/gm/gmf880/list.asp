<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 仕入先カレンダー（締時間）マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2002/06/12 Ver 001 版数を001とする  by 中本
'*                : 2005.07/14 Rev5.7.15 配送パターン追加対応 by 安倍
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//対象日チェック(検索ボタン押下時)
function afTaishobiChk()
{
	//妥当チェック
	<% csChkDate "document.frmSearch.TaishoFrom_Year","document.frmSearch.TaishoFrom_Month","document.frmSearch.TaishoFrom_Day" %>
	<% csChkDate "document.frmSearch.TaishoTo_Year","document.frmSearch.TaishoTo_Month","document.frmSearch.TaishoTo_Day" %>
	//大小比較チェック
	<% csDatecompare "document.frmSearch.TaishoFrom_Year","document.frmSearch.TaishoFrom_Month","document.frmSearch.TaishoFrom_Day","document.frmSearch.TaishoTo_Year","document.frmSearch.TaishoTo_Month","document.frmSearch.TaishoTo_Day" %>
	return true;
}

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmSearch.TaishoFrom_Year","document.frmSearch.TaishoFrom_Month","document.frmSearch.TaishoFrom_Day","YoubiFrom" %>
	return true;
}
function afGetYoubiTo()
{
	<% csGetDayname "document.frmSearch.TaishoTo_Year","document.frmSearch.TaishoTo_Month","document.frmSearch.TaishoTo_Day","YoubiTo" %>
	return true;
}
-->
</script>
</head>

<%
	Dim agstrShiiresakiMData()	'仕入先Mデータ
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agblnResultFlg			'検索結果フラグ
	
	Dim aglngSiiresakiCd		'引継仕入先コード
	dim agstrUserId				'引継ﾕｰｻﾞID
	Dim aglngHyojiKensu			'検索結果表示件数
	Dim agstrFrom				'検索FROM
	Dim agstrTo					'検索To
	Dim aglngShiiresakiCd		'仕入先コード	
	
	Dim agstrKigyoMTbl()		' 企業情報検索結果格納配列
	Dim aglngKigyoCnt			' 企業情報検索結果件数
	Dim agintKigyoResult		' 企業情報検索結果
	Dim agstrHaisoMTbl()		' 配送パターン検索結果格納配列
	Dim aglngHaisoCnt			' 配送パターン検索結果件数
	Dim agintHaisoResult		' 配送パターン検索結果

	'メイン
	call Main
	
Sub Main()
	Dim apintIdx	' カウンタ変数

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	aglngSiiresakiCd = Session("wk_ComCD")
	agstrUserId = Session("LogonID")

	' 検索条件の企業を取得
	If afGetKigyo = false Then
		Exit Sub
	End If
	' 検索条件の配送パターンを取得
	If afGetHaiso = false Then
		Exit sub
	End If
%>
	<center>
	<body onload="document.frmSearch.selHyoujiKensuList.focus();afGetYoubiFrom();afGetYoubiTo();
	csChgSecondListValue(frmSearch.selHaiso_L,frmSearch.selKigyoList_L.selectedIndex,-1,false,true,valPattern,txtPattern,cntPattern);">
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidShiiresakiCd" value="<%=aglngSiiresakiCd%>">
	<input type="hidden" name="hidUserId" value="<%=agstrUserId%>">
	
	<p>
	<table>
	<tr>
	<td>
	<table WIDTH="335px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<%	'検索結果表示件数%>
		<tr>
			<td NOWRAP WIDTH="95px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">表示件数</font>
			</td>
			<td NOWRAP WIDTH="270px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<select id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value=5>5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
				</select>
				<font　color="black">件</font>
			</td>
		</tr>
<%	
	'対象期間From、対象期間To	
		call asSet_Taishokikan 
%>
		<!-- 企業セレクトボックス作成 -->
		<tr height="26px">
			<td nowrap width="95px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">企業名</font>
			</td>
			<td nowrap width="270px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" name="selKigyoList_L" id="selKigyoList_L" style="width:250px"
					onchange="csChgSecondListValue(frmSearch.selHaiso_L,frmSearch.selKigyoList_L.selectedIndex,-1,false,true,valPattern,txtPattern,cntPattern);">
					<% call csMakeList(agstrKigyoMTbl,0,1,0,false,aglngKigyoCnt) %>
				</select>
			</td>
		</tr>
		<!-- 配送パターンセレクトボックス作成 -->
		<tr height="26px">
			<td NOWRAP WIDTH="95px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">配送パターン名</font>
			</td>
			<td NOWRAP WIDTH="270px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" name="selHaiso_L" id="selHaiso_L" style="WIDTH:250px">
					<% call csMakeList(agstrHaisoMTbl,0,1,0,true,aglngHaisoCnt) %>
				</select>
			</td>
		</tr>
		<tr height="26px">
			<td NOWRAP WIDTH="95px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">検索条件</font>
			</td>
			<td NOWRAP WIDTH="270px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="radio" value="0" name="rdoJoken" checked>配送
				<input type="radio" value="1" name="rdoJoken">締時間
			</td>
		</tr>
	</table>
	</td>
	<td>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%">
			<tr>
				<input type="button" value="入力リセット" style="WIDTH: 80px" id="reset1" name="resClear" onclick="reset();afGetYoubiFrom();afGetYoubiTo();">
			</tr>
		</table>
	</td>
	</tr>
	</table>	
	</form>
	</center>
	</body>
	</html>
<%
end sub
%>

<%
Sub asSet_Taishokikan()
'************************************************************************
'*  関数名　　: Sub asSet_Taishokikan() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の対象期間データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: デフォルト値：システム日付～システム日付の1ヶ月後
'*  更新履歴　: 2000/01/24 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))
%>	
	<tr>
		<td NOWRAP WIDTH=90px HEIGHT="40px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="2" >
		<font color="white">対象期間</font>
		</td>
		<td noWrap width="270px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
	<%'年Fromセット%>
			<select id="TaishoFrom_Year" name="TaishoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange=afGetYoubiFrom();>
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",now) then	'システム年か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
	<%'月Fromセット%>
			<select id="TaishoFrom_Month" name="TaishoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubiFrom();>
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",now) then	'システム月か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
			
	<%'日Fromセット%>
			<select id="TaishoFrom_Day" name="TaishoFrom_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubiFrom();>
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",now) then	'システム日か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<FONT id="YoubiFrom"></FONT>&nbsp;～　
		</td>
	</tr>
	<tr>
		<td noWrap width="270px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
	<%'年Toセット%>
			<select id="TaishoTo_Year" name="TaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange=afGetYoubiTo();>
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",dateadd("d",-1,dateadd("m",1,now))) then	'システム日付＋1ヶ月か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
	<%'月Toセット%>
			<select id="TaishoTo_Month" name="TaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubiTo();>
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",dateadd("d",-1,dateadd("m",1,now))) then	'システム日付＋1ヶ月か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
			
	<%'日Toセット%>
			<select id="TaishoTo_Day" name="TaishoTo_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubiTo();>
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",dateadd("d",-1,dateadd("m",1,now))) then	'システム日付＋1ヶ月か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<FONT id="YoubiTo"></FONT>
		</td>
	</tr>
<%
end sub
%>

<%
Function afGetKigyo()
'************************************************************************
'*  関数名　　: Function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業の情報を取得
'*  引数　　　: 無し
'*  戻り値　　: 成功: true, 失敗: false
'*  備考　　　: 無し
'*  更新履歴　: 2005/07/19 Rev5.7.15 版数を001とする by 安倍
'************************************************************************
	Dim xSql

	afGetKigyo = false

	' 仕入先CDから該当する企業CD,企業名称を検索するクエリを作成
	xSql = " SELECT M_企業.企業CD, M_企業.企業略称 "
	xSql = xSql & " FROM M_企業 "
	xSql = xSql & " INNER JOIN M_企業選択 ON "
	xSql = xSql & " M_企業選択.企業CD = M_企業.企業CD "
	xSql = xSql & " AND M_企業選択.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & " UNION ( "
	xSql = xSql & " SELECT 0, '選択なし' FROM M_企業 "
	xSql = xSql & " ) "
	xSql = xSql & " ORDER BY M_企業.企業CD ASC "

	' クエリを実行して検索結果を配列に取得
	agintKigyoResult = cfMkArraySearchData(xSql, aglngKigyoCnt, agstrKigyoMTbl, true)

	Select Case agintKigyoResult
		Case SQL_NG		' SQLエラー発生
			agblnResultFlg = "99"
			Exit Function
		Case SQL_DATA_NONE	' 検索該当データ無し
			agblnResultFlg = "1"
			Exit Function
	End Select

	afGetKigyo = true
End Function
%>

<%
Function afGetHaiso()
'************************************************************************
'*  関数名　　: Function afGetHaiso() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の配送パターンを取得
'*  引数　　　: 無し
'*  戻り値　　: 成功: true, 失敗: false
'*  備考　　　: 無し
'*  更新履歴　: 2005/07/14 Rev5.7.15 版数を001とする by 安倍
'************************************************************************
	Dim xSql

	afGetHaiso = false

	' 仕入先CDから該当する配送パターンCD,配送パターン名称を検索するクエリを作成
	xSql = " SELECT M_企業.企業CD, "
	xSql = xSql & " M_仕入先配送パターン.配送パターンCD, "
	xSql = xSql & " M_仕入先配送パターン.配送パターン名称 "
	xSql = xSql & " FROM M_仕入先配送パターン "
	xSql = xSql & " INNER JOIN M_企業 ON "
	xSql = xSql & " M_企業.企業CD = M_仕入先配送パターン.企業CD "
	xSql = xSql & " WHERE M_仕入先配送パターン.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & " UNION ( "
	xSql = xSql & " SELECT 企業CD, 0, '基本配送' "
	xSql = xSql & " FROM M_企業選択 "
	xSql = xSql & " WHERE M_企業選択.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & " ) UNION ( "
	xSql = xSql & " SELECT 企業CD, 99999, '全配送' "
	xSql = xSql & " FROM M_企業選択 "
	xSql = xSql & " WHERE M_企業選択.仕入先CD = " & aglngSiiresakiCd
	xSql = xSql & " ) UNION ( "
	xSql = xSql & " SELECT 0, 0, '基本配送' "
	xSql = xSql & " FROM M_企業選択 "
	xSql = xSql & " ) UNION ( "
	xSql = xSql & " SELECT 0, 99999, '全配送' "
	xSql = xSql & " FROM M_企業選択 "
	xSql = xSql & " ) ORDER BY  M_企業.企業CD ASC, "
	xSql = xSql & " M_仕入先配送パターン.配送パターンCD ASC "

	' クエリを実行して検索結果を配列に取得
	agintHaisoResult = cfMkArraySearchData(xSql, aglngHaisoCnt, agstrHaisoMTbl, true)

	Select Case agintHaisoResult
		Case SQL_NG		' SQLエラー発生
			agblnResultFlg = "99"
			Exit Function
		Case SQL_DATA_NONE	' 検索該当データ無し
			agblnResultFlg = "1"
			Exit Function
	End Select

	' リストボックスVALUE JavaScript格納配列名を設定
	cgstrSecondValueNm = "valPattern"
	' リストボックスTEXT JavaScript格納配列名を設定
	cgstrSecondTextNm = "txtPattern"
	' リストボックス仕入先配送パターン毎カウント JavaScript格納配列名を設定
	cgstrSecondCountNm = "cntPattern"

	' 取得している企業データをJavaScript配列に設定
	Call csMoveArray(agstrKigyoMTbl, cgintFirst)
	' 取得している仕入先配送パターンデータをJavaScript配列に設定
	Call csMoveArray(agstrHaisoMTbl, cgintSecond)

	' 親コンボボックスに対応して子コンボボックスが変化する動的コンボボックスを作成する
	Call csMakeSecondArray(agintHaisoResult, aglngKigyoCnt, 0, 0, 1, 2)
	' コンボボックスを初期状態に設定
	Call csResetSel

	' 動的コンボボックスを親子ともに初期状態に設定
	Call csChgSecondListValue

	afGetHaiso = true
End Function
%>
