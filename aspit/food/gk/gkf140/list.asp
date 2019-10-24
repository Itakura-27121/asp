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
'*  機能概要　　　: 買掛照会(FC)の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2002/11/27 Ver 001 版数を001とする  by 山村
'                 : 2005/11/10 Rev 5.11.11 検索条件に店舗選択を追加 by 安倍
'*                : 2019/05/21 Rev 19.05.21 No.18_015 軽減税率対応(s-57) by 石川
'************************************************************************
%>
<html>

<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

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

//対象期間From,To変更
function afSet_FromTo()
{

	//対象日From：前回締日
	var apstrShimeDay;
	var apKRow = frmSearch.selKigyo.selectedIndex;
	var apSRow = frmSearch.selShiiresaki.selectedIndex;
	
	if (apKRow==0){
		apstrShimeDay = document.frmSearch.hidShimebi0.value;}
	else{
		if (apSRow==0){
			apstrShimeDay = document.frmSearch.elements["hidShimebi" + apKRow].value;}
		else{
			apstrShimeDay = document.frmSearch.elements["hidKGShimebi" + apKRow + "_" + apSRow].value;}
	}
		
	//選択企業の締日を取得
	var apFrom_Year = Number(apstrShimeDay.substr(0,4));
	var apFrom_Month = Number(apstrShimeDay.substr(5,2));
	var apFrom_Day = Number(apstrShimeDay.substr(8,2));
	if(apstrShimeDay.substr(8,2)=="99"){
		apFrom_Month=++apFrom_Month;
		if (apFrom_Month=="13"){
			apFrom_Month=1;
			apFrom_Year=++apFrom_Year;}
		apFrom_Day=1;}
	else{
		apFrom_Day=++apFrom_Day;}

	for (apIdx=0; apIdx<=(document.frmSearch.TaishoFrom_Year.length-1) ; apIdx++)
	{
		if (document.frmSearch.TaishoFrom_Year.options[apIdx].value == apFrom_Year){
			document.frmSearch.TaishoFrom_Year.options[apIdx].selected = true;
			break;
		}	 
	}
	for (apIdx=0; apIdx<=(document.frmSearch.TaishoFrom_Month.length-1) ; apIdx++)
	{
		if (document.frmSearch.TaishoFrom_Month.options[apIdx].value == apFrom_Month){
			document.frmSearch.TaishoFrom_Month.options[apIdx].selected = true;
			break;
		}	 
	}
	for (apIdx=0; apIdx<=(document.frmSearch.TaishoFrom_Day.length-1) ; apIdx++)
	{
		if (document.frmSearch.TaishoFrom_Day.options[apIdx].value == apFrom_Day){
			document.frmSearch.TaishoFrom_Day.options[apIdx].selected = true;
			break;
		}	 
	}

	//対象日To：システム日付
	var apstrSys = new Date()
	var apstrTo = new Date();
		apstrTo.setYear(Number(apFrom_Year));
		apstrTo.setMonth(Number(apFrom_Month));
		apstrTo.setDate(Number(apFrom_Day-1));
	if (apstrTo<apstrSys && document.frmSearch.selShiiresaki.selectedIndex!=0){
		var apstrTo_Year = apstrTo.getYear();
		var apstrTo_Month = apstrTo.getMonth()+1;
		var apstrTo_Day = apstrTo.getDate();}
	else{
		var apstrTo_Year = apstrSys.getYear();
		var apstrTo_Month = apstrSys.getMonth()+1;
		var apstrTo_Day = apstrSys.getDate();}

	for (apIdx=0; apIdx<=(document.frmSearch.TaishoTo_Year.length-1) ; apIdx++)
	{
		if (document.frmSearch.TaishoTo_Year.options[apIdx].value == apstrTo_Year){
			document.frmSearch.TaishoTo_Year.options[apIdx].selected = true;
			break;
		}	 
	}
	for (apIdx=0; apIdx<=(document.frmSearch.TaishoTo_Month.length-1) ; apIdx++)
	{
		if (document.frmSearch.TaishoTo_Month.options[apIdx].value == apstrTo_Month){
			document.frmSearch.TaishoTo_Month.options[apIdx].selected = true;
			break;
		}	 
	}
	for (apIdx=0; apIdx<=(document.frmSearch.TaishoTo_Day.length-1) ; apIdx++)
	{
		if (document.frmSearch.TaishoTo_Day.options[apIdx].value == apstrTo_Day){
			document.frmSearch.TaishoTo_Day.options[apIdx].selected = true;
			break;
		}	 
	}

	afGetYoubiFrom();
	afGetYoubiTo();
	return true;
}

//-->
</script>

<%
	
Dim agstrSiiesakiMData()	'仕入先Mデータ
Dim aglngSiiesakiCnt		'仕入先Mデータ件数
Dim agShiiresakiResult		'検索結果
Dim agstrKigyoMData()		'企業Mデータ
Dim aglngKigyoCnt			'企業Mデータ件数
Dim agKigyoResult			'検索結果
Dim agstrKigyoShime			'締日(企業)
Dim aglngKigyoCd			'ログイン企業コード
Dim agstrTenpoMData()		'店舗Mデータ
Dim aglngTenpoCnt			'店舗Mデータ検索結果件数
Dim aglngTenpoResult		'店舗検索結果
	
	'仕入先検索ウィンドウ
	call csOpenSiireSubWin
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	'企業コードセット
	aglngKigyoCd = Session("wk_ComCD")

	'マスタ情報の取得(FC登録先＆仕入先)
	if Not afSelKigyoM() then exit sub
	'自企業締日取得
	if Not afGetKigyoShime() then exit sub

	cgstrSecondValueNm	= "valShiiresaki"								'仕入先リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtShiiresaki"									'仕入先リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntShiiresaki"								'仕入先リスト企業毎カウント JAVA格納配列名
	call csMoveArray(agstrKigyoMData,cgintFirst)						'配列セット(企業)
	call csMoveArray(agstrSiiesakiMData,cgintSecond)					'配列セット(仕入先)
	call csMakeSecondArray(agShiiresakiResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット
	call csChgSecondListValue

	cgstrThirdValueNm = "valTenpo"
	cgstrThirdTextNm  = "txtTenpo"
	cgstrThirdCountNm = "cntTenpo"
	Call csMoveArray(agstrTenpoMData, cgintThird)
	Call csMakeThirdArray(aglngTenpoResult, aglngKigyoCnt, 0, 0, 1, 0, 1, 2, 3)
	Call csChgThirdListValue

%>
<body onload="afGetYoubiFrom();afGetYoubiTo();
	csChgSecondListValue(frmSearch.selShiiresaki
						,frmSearch.selKigyo.selectedIndex
						,null,true,true
						,valShiiresaki,txtShiiresaki,cntShiiresaki);
	csChgThirdListValue(frmSearch.selTenpo
						,frmSearch.selKigyo.selectedIndex
						,frmSearch.selShiiresaki.selectedIndex
						,null,true,true,true
						,valTenpo,txtTenpo,cntTenpo);">
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table>
	<tr><td>
		<table WIDTH="360px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
		<%'検索結果表示件数%>
		<tr>
			<td NOWRAP WIDTH="80px" bgcolor="<% = BUYING_TABLE_TITLE %>" >
				<font color="white">表示件数</font></td>										
			<td NOWRAP WIDTH="130px" bgcolor="<% = BUYING_TABLE_FIELD %>" >
				<select size="1" id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value=5>5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
				</select>件</td>
			<td nowrap bgcolor="<% = BUYING_TABLE_FIELD %>">
				<input type="hidden" name="hidDateFrom" value="">
				<input type="hidden" name="hidDateTo" value="">
				<input type="button" value="入力リセット" style="HEIGHT:20px; WIDTH:80px" id="reset1" 
					name="btnReset" onclick="reset();afGetYoubiFrom();afGetYoubiTo();"></td></tr>
	<%	'仕入先名 
			call asEditHTML
		'対象期間From、対象期間To	
			call asSet_Taishokikan 
		'伝票選択区分
	%>
		<tr>
			<td NOWRAP bgcolor="<% = BUYING_TABLE_TITLE %>" >
				<font color="white">表示</font></td>
			<td NOWRAP bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="2">
				<select size="1" name="selDenpKbn" style="WIDTH:100px">
					<option value=0 >全伝票</option>
					<option value=1 selected>差額有りのみ</option>
					<option value=2>新規伝票のみ</option>
				</select></td></tr>
		</table></td></tr>
	</table>
	</form>

</body>	
</html>
<%	
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/11/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx			'ループカウンタ	
Dim xIdx2			'ループカウンタ
Dim xRow			'添え字	
Dim xTmpShime		'企業締日	
Dim xTmpKGShime		'企業仕入先締日	
%>
	<tr HEIGHT="20px">
		<td NOWRAP bgcolor="<% = BUYING_TABLE_TITLE %>" >
			<font color="white">企業名</font></td>
		<td NOWRAP HEIGHT="20px" bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="2">
			<select size="1" id="selKigyoId" name="selKigyo" style="WIDTH:100%" 
			 onchange="csChgSecondListValue(frmSearch.selShiiresaki
							 		,frmSearch.selKigyo.selectedIndex
									,null,true,true
									,valShiiresaki,txtShiiresaki,cntShiiresaki);
						csChgThirdListValue(frmSearch.selTenpo
									,frmSearch.selKigyo.selectedIndex
									,frmSearch.selShiiresaki.selectedIndex
									,null,true,true,true
									,valTenpo,txtTenpo,cntTenpo);
						afSet_FromTo();">
			<%
			call csMakeList(agstrKigyoMData,0,1,null,true,aglngKigyoCnt)
			%>
			</select></td></tr>
	<tr HEIGHT="20px">
		<td NOWRAP bgcolor="<% = BUYING_TABLE_TITLE %>" >
			<font color="white">仕入先名</font></td>
		<td NOWRAP bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="2">
			<select size="1" id="selShiiresakiId" name="selShiiresaki" style="WIDTH:100%"
				onchange="csChgThirdListValue(frmSearch.selTenpo
										,frmSearch.selKigyo.selectedIndex
										,frmSearch.selShiiresaki.selectedIndex
										,null,true,true,true
										,valTenpo,txtTenpo,cntTenpo);
						afSet_FromTo();">
			</select></td></tr>
	<tr HEIGHT="20px">
		<td NOWRAP bgcolor="<% = BUYING_TABLE_TITLE %>" >
			<font color="white">店舗名</font></td>
		<td NOWRAP bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="2">
			<select size="1" id="selTenpoId" name="selTenpo" style="WIDTH:100%" ></select></td></tr>
<%
	'企業単位の締日を設定
	for xIdx = 0 to ubound(agstrKigyoMData,2) + 1
		if xIdx = 0 then
			if cint(agstrKigyoShime)>day(date) then
				xTmpShime = year(dateadd("m",-2,date)) & "/" & right ("0" & month(dateadd("m",-2,date)),2) & "/" & right("0" & agstrKigyoShime,2)
			else
				xTmpShime = year(dateadd("m",-1,date)) & "/" & right ("0" & month(dateadd("m",-1,date)),2) & "/" & right("0" & agstrKigyoShime,2)
			end if
			agstrKigyoShime = xTmpShime
		else
			if cint(agstrKigyoMData(2,xIdx-1))>day(date) then
				xTmpShime = year(dateadd("m",-2,date)) & "/" & right ("0" & month(dateadd("m",-2,date)),2) & "/" & right("0" & agstrKigyoMData(2,xIdx-1),2)
			else
				xTmpShime = year(dateadd("m",-1,date)) & "/" & right ("0" & month(dateadd("m",-1,date)),2) & "/" & right("0" & agstrKigyoMData(2,xIdx-1),2)
			end if
			'企業-仕入先単位の締日を設定
			xRow = 1
			for xIdx2 = 0 to ubound(agstrSiiesakiMData,2)
				if clng(agstrSiiesakiMData(0,xIdx2))=clng(agstrKigyoMData(0,xIdx-1)) then
					if len(agstrSiiesakiMData(3,xIdx2))=2 then
						if cint(agstrSiiesakiMData(3,xIdx2))>day(date) then
							xTmpKGShime = year(dateadd("m",-2,date)) & "/" & right ("0" & month(dateadd("m",-2,date)),2) & "/" & right("0" & agstrSiiesakiMData(3,xIdx2),2)
						else
							xTmpKGShime = year(dateadd("m",-1,date)) & "/" & right ("0" & month(dateadd("m",-1,date)),2) & "/" & right("0" & agstrSiiesakiMData(3,xIdx2),2)
						end if	
					else
						xTmpKGShime = agstrSiiesakiMData(3,xIdx2)
					end if
%>
				<INPUT type="hidden" name="hidKGShimebi<%=xIdx%>_<%=xRow%>" value="<% = xTmpKGShime %>">
<%					xRow = xRow + 1
				end if
			next
		end if			
%>
		<INPUT type="hidden" name="hidShimebi<%=xIdx%>" value="<% = xTmpShime %>">
<%
	next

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
'*  備考　　　: デフォルト値：システム日付～システム日付
'*  更新履歴　: 2002/11/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx		'ループカウンタ
Dim apstrYearTo
Dim apstrMonthTo
Dim apstrDayTo

	if right(agstrKigyoShime,2)="99" then
		agstrKigyoShime = DateAdd("m",1,left(agstrKigyoShime,8) & "01")
	else
		agstrKigyoShime = DateAdd("d",1,agstrKigyoShime)
	end if
		
	apstrYearTo  = Year(Date())
	apstrMonthTo = Month(Date())
	apstrDayTo   = Day(Date())

	'HTML作成
	%>
	<tr HEIGHT="20px">
		<td NOWRAP bgcolor="<% = BUYING_TABLE_TITLE %>" ROWSPAN="2">
			<font color="white">精算仕入日</font></td>
		<td noWrap bgcolor=<% = BUYING_TABLE_FIELD %> colspan="2">
			<!--年-->
			<select size="1" name="TaishoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiFrom();">
<%			for xIdx = clng(Year(Date())) - 2 to clng(Year(Date())) + 2
				if clng(xIdx) = clng(Year(agstrKigyoShime)) then %>
					<option value="<%=xIdx%>" selected ><%=xIdx%></option>
<%				else	%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
<%				end if
			Next	%>
			</select>年

			<!--月-->
			<select size="1" name="TaishoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
<%			for xIdx = 1 to 12	
				if clng(xIdx) = clng(Month(agstrKigyoShime)) Then %> 
					<option value="<%=right("0" & xIdx,2)%>" selected ><%=xIdx%></option>
<%				else	%>
					<option value="<%=right("0" & xIdx,2)%>"><%=xIdx%></option>
<%				end if
			Next	%>
			</select>月

			<!--日-->
			<select size="1" name="TaishoFrom_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
<%			for xIdx = 1 to 31
				if Clng(xIdx) = Clng(Day(agstrKigyoShime)) Then %> 
					<option value="<%=right("0" & xIdx,2)%>" selected ><%=xIdx%></option>
<%				else	%>
					<option value="<%=right("0" & xIdx,2)%>"><%=xIdx%></option>
<%				end if
			Next	%>
			</select>日
			<FONT id="YoubiFrom"></FONT>&nbsp;～</td></tr>
	<tr HEIGHT="20px">
		<td noWrap bgcolor=<% = BUYING_TABLE_FIELD %> colspan="2">
			<!--年-->
			<select size="1" name="TaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiTo();">
<%			for xIdx = clng(Year(Date())) - 2 to clng(Year(Date())) + 2
				if clng(xIdx) = clng(apstrYearTo) then %>
					<option value="<%=xIdx%>" selected ><%=xIdx%></option>
<%				else	%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
<%				end if
			Next	%>
			</select>年

			<!--月-->
			<select size="1" name="TaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
<%			for xIdx = 1 to 12	
				if clng(xIdx) = clng(apstrMonthTo) Then %>
					<option value="<%=right("0" & xIdx,2)%>" selected ><%=xIdx%></option>
<%				else	%>
					<option value="<%=right("0" & xIdx,2)%>"><%=xIdx%></option>
<%				end if
			Next	%>
			</select>月

			<!--日-->
			<select size="1" name="TaishoTo_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
<%			for xIdx = 1 to 31
				if Clng(xIdx) = Clng(apstrDayTo) Then %> 
					<option value="<%=right("0" & xIdx,2)%>" selected ><%=xIdx%></option>
<%				else	%>
					<option value="<%=right("0" & xIdx,2)%>"><%=xIdx%></option>
<%				end if
			Next	%>
			</select>日
			<FONT id="YoubiTo"></FONT></td></tr>
<%
end sub
%>

<%
function afSelKigyoM()
'************************************************************************
'*  関数名　　: afSelKigyoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の仕入先名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/11/27 Ver 001 版数を001とする  by 山村
'*            : 2019/05/21 Rev 19.05.21 No.18_015 軽減税率対応(s-57) by 石川
'************************************************************************
Dim xSql		'SQL文字列
Dim xResult		'検索結果

	afSelKigyoM = False

	'FC登録先企業の取得
	xSql = " SELECT M_店舗.企業CD,M_企業.企業略称,M_企業.締日 FROM M_店舗,M_企業" & _
	       "  WHERE M_店舗.企業CD = M_企業.企業CD" & _
	       "    AND M_店舗.FCｵｰﾅｰ企業CD = " & aglngKigyoCd & _
	       " GROUP BY M_店舗.企業CD,M_企業.企業略称,M_企業.締日" & _
	       " ORDER BY M_店舗.企業CD" 

	'検索データの取得
	agKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,agstrKigyoMData,True)
	select case agKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit function
	end select

	'仕入先情報の取得	
	xSql = " SELECT M_企業.企業CD,M_仕入先.仕入先CD,M_仕入先.仕入先略称," & _
		   "        CASE WHEN MAX買掛.締年月日 IS NULL " & _
		   "        THEN convert(varchar,M_企業仕入先.締日) ELSE MAX買掛.締年月日 END" & _
		   " FROM M_店舗 LEFT JOIN M_企業" & _
		   "    ON M_店舗.企業CD = M_企業.企業CD" & _
		   " LEFT JOIN M_店舗仕入先選択" & _
		   "    ON M_店舗.企業CD = M_店舗仕入先選択.企業CD AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD" & _
		   " LEFT JOIN M_企業仕入先" & _
		   "    ON M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD" & _
		   "   AND M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD" & _
		   " LEFT JOIN M_仕入先" & _
		   "    ON M_店舗仕入先選択.仕入先CD = M_仕入先.仕入先CD" & _
		   " LEFT JOIN (SELECT 企業CD,仕入先CD,MAX(買掛締年月日) AS 締年月日 FROM S_買掛締F GROUP BY 企業CD,仕入先CD) MAX買掛 " & _
		   "    ON M_店舗仕入先選択.企業CD = MAX買掛.企業CD AND M_店舗仕入先選択.仕入先CD = MAX買掛.仕入先CD" & _
		   " WHERE M_仕入先.発注区分 <> 3" & _
		   "   AND M_仕入先.発注区分 <> 4" & _
		   "   AND M_店舗.FCｵｰﾅｰ企業CD = " & aglngKigyoCd & _
           "   AND EXISTS( " & _
           "        SELECT 'X' FROM M_企業仕入先 " & _
           "        WHERE M_企業仕入先.仕入先CD=M_仕入先.仕入先CD " & _
           "        AND M_企業仕入先.企業CD = M_店舗.企業CD " & _
           "       ) " & _
		   " GROUP BY M_企業.企業CD,M_仕入先.仕入先CD,M_仕入先.仕入先略称,MAX買掛.締年月日,M_企業仕入先.締日" & _	   
		   " ORDER BY M_企業.企業CD,M_仕入先.仕入先CD"		   

	'検索データの取得
	agShiiresakiResult = cfMkArraySearchData(xSql,aglngSiiesakiCnt,agstrSiiesakiMData,True)
    
	select case agShiiresakiResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit function
	end select
	
	' 対象店舗検索クエリを作成
	xSql = " SELECT M_店舗.企業CD, ISNULL(M_店舗仕入先選択.仕入先CD,0) AS 仕入先CD, M_店舗.店舗CD, M_店舗.店舗名称 "
	xSql = xSql & " FROM M_店舗 "
	xSql = xSql & " LEFT JOIN M_店舗仕入先選択 ON "
	xSql = xSql & " M_店舗.企業CD = M_店舗仕入先選択.企業CD "
	xSql = xSql & " AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD "
    xSql = xSql & " LEFT JOIN M_店舗詳細 ON "
    xSql = xSql & " M_店舗.企業CD = M_店舗詳細.企業CD "
    xSql = xSql & " AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
    xSql = xSql & " LEFT JOIN M_企業修正 ON "
    xSql = xSql & " M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD = " & CLng(aglngKigyoCd)
    xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
    xSql = xSql & " THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111)  "
    xSql = xSql & " ELSE '9999/99/99' END) >= '" & left(cfSetDatetime(),10) & "'"
	xSql = xSql & " ORDER BY M_店舗.企業CD, 仕入先CD, M_店舗.店舗CD "

	' 検索データの取得
	aglngTenpoResult = cfMkArraySearchData(xSql, aglngTenpoCnt, agstrTenpoMData, True)
	Select Case aglngTenpoResult
		Case SQL_DATA_NONE, SQL_DATA_DEL
			Call asErrorHTML(4)
			Exit Function
		Case SQL_NG
			Call asErrorHTML(99)
			Exit Function
	End Select
	
	afSelKigyoM = True 
	
end function
%>

<%
function afGetKigyoShime()
'************************************************************************
'*  関数名　　: afGetKigyoShime() 
'*  版数　　　: 001
'*  機能概要　: 企業の締日(初期値)を検索
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/11/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql		'SQL文字列
Dim xResult		'検索結果

	afGetKigyoShime = False

	'HTML作成		
	xSql = " SELECT 締日 FROM M_企業 WHERE 企業CD=" & Clng(Session("wk_ComCD")) 

	'検索データの取得
	xResult = cfGetSearchData(xSql,agstrKigyoShime,True)

	select case xResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(3)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(99)
		exit function
	end select

	afGetKigyoShime = True
	
end function
%>

<%
Sub asErrorHTML(pMsgCd)
'************************************************************************
'*  関数名　　: asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー、マスタデータ無しの時のHTML文作成
'*  引数　　　: pMsgCd:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/11/27 Ver 001 版数を001とする  by 山村
'*            : 2005/11/10 Rev 5.11.11 検索条件に店舗選択を追加 by 安倍
'************************************************************************
Dim xMsg

	select case cint(pMsgCd)
	case 1
		xMsg = "ＦＣ登録している企業がありません"	
	case 2
		xMsg = "店舗仕入先設定が行われていません"
	case 3
		xMsg = "他のユーザにより企業マスタが削除されています"
	Case 4
		xMsg = "店舗マスタに登録がありません"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	'HTML作成
	
%>
<script language="JavaScript">
<!--
function asErrorHTML()
{
	parent.location.href="data_none.asp?xMsg=" + "<%=xMsg%>";
}
//-->
</script>
<body onload="asErrorHTML();">
</body>
</html>
<%	
end sub
%>

