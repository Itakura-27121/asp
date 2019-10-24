<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 請求差額一覧表の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2002/12/04 Ver 001 版数を001とする  by 不老
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Selling_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//対象日チェック(プレビューボタン押下時)
function afTaishobiChk()
{
	//日付の妥当性チェック
	<% csChkDate "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day" %>
	<% csChkDate "document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day" %>

	//大小比較チェック
	<% csDatecompare "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day","document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day" %>
	return true;
}

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.TaishoFrom_Year","document.frmKensaku.TaishoFrom_Month","document.frmKensaku.TaishoFrom_Day","YoubiFrom" %>
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.TaishoTo_Year","document.frmKensaku.TaishoTo_Month","document.frmKensaku.TaishoTo_Day","YoubiTo" %>
	return true;
}

//対象期間From,To変更
function afSet_FromTo()
{

	//対象日From：前回締日
	var apstrShimeDay;
	//選択企業の締日を取得
	for (apIdx=0; apIdx<=(document.frmKensaku.selKigyo.length-1) ; apIdx++)
	{
		if (document.frmKensaku.selKigyo.options[apIdx].selected == true){
			apstrShimeDay = document.frmKensaku.elements["hidShimebi" + apIdx].value;
			break;
		}	 
	}
	var apFrom_Year = Number(apstrShimeDay.substr(0,4));
	var apFrom_Month = Number(apstrShimeDay.substr(5,2));
	var apFrom_Day = Number(apstrShimeDay.substr(8,2));
	if(apstrShimeDay.substr(8,2)=="99"){
		apFrom_Month=++apFrom_Month;
		apFrom_Day=1;}
	else{
		apFrom_Day=++apFrom_Day;}
		
	for (apIdx=0; apIdx<=(document.frmKensaku.TaishoFrom_Year.length-1) ; apIdx++)
	{
		if (document.frmKensaku.TaishoFrom_Year.options[apIdx].value == apFrom_Year){
			document.frmKensaku.TaishoFrom_Year.options[apIdx].selected = true;
			break;
		}	 
	}
	for (apIdx=0; apIdx<=(document.frmKensaku.TaishoFrom_Month.length-1) ; apIdx++)
	{
		if (document.frmKensaku.TaishoFrom_Month.options[apIdx].value == apFrom_Month){
			document.frmKensaku.TaishoFrom_Month.options[apIdx].selected = true;
			break;
		}	 
	}
	for (apIdx=0; apIdx<=(document.frmKensaku.TaishoFrom_Day.length-1) ; apIdx++)
	{
		if (document.frmKensaku.TaishoFrom_Day.options[apIdx].value == apFrom_Day){
			document.frmKensaku.TaishoFrom_Day.options[apIdx].selected = true;
			break;
		}	 
	}

	//対象日To：システム日付
	var apstrSys = new Date()
	var apstrTo = new Date();
		apstrTo.setYear(Number(apFrom_Year));
		apstrTo.setMonth(Number(apFrom_Month));
		apstrTo.setDate(Number(apFrom_Day-1));
	if (apstrTo<apstrSys && document.frmKensaku.selKigyo.selectedIndex!=0){
		var apstrTo_Year = apstrTo.getYear();
		var apstrTo_Month = apstrTo.getMonth()+1;
		var apstrTo_Day = apstrTo.getDate();}
	else{
		var apstrTo_Year = apstrSys.getYear();
		var apstrTo_Month = apstrSys.getMonth()+1;
		var apstrTo_Day = apstrSys.getDate();}

	for (apIdx=0; apIdx<=(document.frmKensaku.TaishoTo_Year.length-1) ; apIdx++)
	{
		if (document.frmKensaku.TaishoTo_Year.options[apIdx].value == apstrTo_Year){
			document.frmKensaku.TaishoTo_Year.options[apIdx].selected = true;
			break;
		}	 
	}
	for (apIdx=0; apIdx<=(document.frmKensaku.TaishoTo_Month.length-1) ; apIdx++)
	{
		if (document.frmKensaku.TaishoTo_Month.options[apIdx].value == apstrTo_Month){
			document.frmKensaku.TaishoTo_Month.options[apIdx].selected = true;
			break;
		}	 
	}
	for (apIdx=0; apIdx<=(document.frmKensaku.TaishoTo_Day.length-1) ; apIdx++)
	{
		if (document.frmKensaku.TaishoTo_Day.options[apIdx].value == apstrTo_Day){
			document.frmKensaku.TaishoTo_Day.options[apIdx].selected = true;
			break;
		}	 
	}

	afGetYoubiFrom();
	afGetYoubiTo();
	return true;
}

var subWin;
function asCloseSubwin()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

-->
</script>


</head>

<%
'変数宣言
Dim aglngKigyoCd				'企業コード
Dim agstrSessionID				'セッションID

Dim agstrKigyoDataTbl()			'企業保存配列
Dim agintKigyoDataCnt			'企業保存配列・件数
Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim i							'カウンタ

	call asMain()
	call csOpenKigyoSubWin()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/12/04 Ver 001 版数を001とする  by 不老
'************************************************************************

	'セッション情報取得	
	aglngKigyoCd   = Session("wk_ComCD")
	agstrSessionID = session.SessionID

	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

	'検索条件の企業データ取得
	if (afGetKigyo=false) then
		call asErrorHTML
		exit sub
	end if
	
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/12/04 Ver 001 版数を001とする  by 不老
'************************************************************************
dim apstrSql	'SQL文
dim agblnResultFlg	'結果フラグ
dim aplngIdx	'ループカウンタ

	afGetKigyo = false
			   
	apStrSql = " SELECT" & _
			   " M_企業仕入先.企業CD," & _
			   " M_企業.企業略称," & _
			   " CASE WHEN MAX買掛.締年月日 IS NULL THEN convert(varchar,M_企業仕入先.締日) ELSE MAX買掛.締年月日 END " & _
			   " FROM M_企業選択 INNER JOIN M_企業仕入先 ON" & _
			   " (M_企業選択.仕入先CD = M_企業仕入先.仕入先CD) AND" & _
			   " (M_企業選択.企業CD = M_企業仕入先.企業CD)" & _
			   " INNER JOIN M_企業 ON " & _
			   " (M_企業仕入先.企業CD = M_企業.企業CD) " & _
			   " LEFT JOIN (SELECT 企業CD,仕入先CD,MAX(買掛締年月日) AS 締年月日 FROM S_買掛締F GROUP BY 企業CD,仕入先CD) MAX買掛 ON" & _
			   " M_企業選択.仕入先CD = MAX買掛.仕入先CD AND" & _
			   " M_企業選択.企業CD = MAX買掛.企業CD" & _
			   " WHERE M_企業仕入先.仕入先CD=" & aglngKigyoCd & _
			   " AND M_企業仕入先.企業CD IN (SELECT M_店舗.企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD <> 0)" & _
			   " ORDER BY M_企業仕入先.企業CD"
	agblnResultFlg = cfMkArraySearchData(apstrSql, agintKigyoDataCnt, agstrKigyoDataTbl, True)
	select case agblnResultFlg
		case SQL_NG
			agintError = 99
			exit function
		case SQL_DATA_NONE
			agintError = 1
			exit function
		case SQL_SUCCESS
	end select

	afGetKigyo = true
	
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/12/04 Ver 001 版数を001とする  by 不老
'************************************************************************
Dim aplngYear_First		'年始め
Dim aplngYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apintLastDate
Dim apintYear_From
Dim apintMonth_From
Dim apintDay_From
Dim apstrSql
Dim apintYear_To
Dim apintMonth_To
Dim apintDay_to
Dim apintTemp
Dim apstrTemp

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))
	
	apintYear_From  = Year(Format(dateadd("m",-1,now),"yyyy/mm/dd"))
	apintMonth_From = Month(Format(dateadd("m",-1,now),"yyyy/mm/dd"))
	apintDay_From   = 1
	apintYear_To  = Year(Date())
	apintMonth_To = Month(Date())
	apintDay_To   = Day(Date())
%>

	<script language="JavaScript">
		KigyoTbl = new Array();
		KigyoTbl[0] = 0
<%
		for i=1 to agintKigyoDataCnt
%>
			KigyoTbl[<%= i %>] = "<%=right("00000000" & agstrKigyoDataTbl(0,i-1),8)%>"
<%
		next		
%>		
	
	function afSetselKigyo(){

		var apintCnt
		
		apintCnt = 0
		if (frmKensaku.selKigyo[0].selected){
			for(var i = 1;i<= frmKensaku.selKigyo.length-1;i++){
				frmKensaku.selKigyo[i].value = KigyoTbl[i]
				apintCnt = apintCnt + 1
			}		
		}else{
			for(var i = 1;i<= frmKensaku.selKigyo.length-1;i++){
				if (frmKensaku.selKigyo[i].selected){
					frmKensaku.selKigyo[i].value = KigyoTbl[i]
					apintCnt = apintCnt + 1
				}
			}		
		}
		if (apintCnt>500){
			alert("企業は500件以内で選択してください")
			return false;
		}else if (apintCnt==0) {
			alert("企業を選択してください")
			return false;
		}else{
			frmKensaku.hidKigyoCnt.value = apintCnt
			return true;
		}

	}	
		
	</script>
	
	<!--HTML本文開始-->
	<body onload="frmKensaku.selKigyo.focus();afGetYoubiFrom();afGetYoubiTo();" onUnload="asCloseSubwin();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	

	<!--ボタン部-->
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="370px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SELLING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELLING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELLING_TABLE_BORDERCOLORLIGHT %>">

	<tr>
		<td WIDTH="60px" bgcolor="<% = SELLING_TABLE_TITLE %>" nowrap>
			<font color="white">企業名</font>
		</td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>" colspan="2">
		
			<table BORDER="0" CELLSPACING="0" CELLPADDING="1">
				<tr>
					<td>
						<select name="selKigyo" style="WIDTH: 200px" multiple size="3" onChange="afSet_FromTo();">
							<option selected value="00000000">選択無し</option>
						<%
							for i=0 to agintKigyoDataCnt-1
						%>
								<option value="<% = agstrKigyoDataTbl(0,i)%>"><% = agstrKigyoDataTbl(1,i) %></option>
						<%
							next
						%>
						</select>
						<INPUT type="hidden" name="hidShimebi0" value="<%=left(Format(dateadd("d",-1,left(Format(dateadd("m",-1,now),"yyyy/mm/dd"),8) & "01"),"yyyy/mm/dd"),8) & "99"%>">
						<%
						aplngIdx = 0
						Do until aplngIdx > ubound(agstrKigyoDataTbl,2)  
							if len(agstrKigyoDataTbl(2,aplngIdx))=2 then
								if cint(agstrKigyoDataTbl(2,aplngIdx))>day(date) then
									agstrKigyoDataTbl(2,aplngIdx) = year(dateadd("m",-2,date)) & "/" & right ("0" & month(dateadd("m",-2,date)),2) & "/" & right("0" & agstrKigyoDataTbl(2,aplngIdx),2)
								else
									agstrKigyoDataTbl(2,aplngIdx) = year(dateadd("m",-1,date)) & "/" & right ("0" & month(dateadd("m",-1,date)),2) & "/" & right("0" & agstrKigyoDataTbl(2,aplngIdx),2)
								end if	
							end if
						%>
							<INPUT type="hidden" name="hidShimebi<%=aplngIdx+1%>" value="<% = agstrKigyoDataTbl(2,aplngIdx) %>">
						<%		
							aplngIdx = aplngIdx + 1
						Loop
						%>
					</td>
				</tr>
			</table>
		</td>
    </tr>
    
    <tr>
		<td WIDTH="60px" bgcolor="<% = SELLING_TABLE_TITLE %>" nowrap>
			<font color="white">対象日</font>
		</td>
		<td noWrap HEIGHT="20px" bgcolor="<% = SELLING_TABLE_FIELD %>" colspan="2">
			<!--年From-->
			<select size="1" name="TaishoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiFrom();">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = apintYear_From then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			<!--月From-->
			<select size="1" name="TaishoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = apintMonth_From then	'システム月か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月
			<!--日From-->
			<select size="1" name="TaishoFrom_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = apintDay_From then	%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<font id="YoubiFrom"></font>&nbsp;～　<br>
			<!--年To-->
			<select size="1" name="TaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiTo();">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = apintYear_To then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			<!--月To-->
			<select size="1" name="TaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = apintMonth_To then	'システム月か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
			<!--日To-->
			<select size="1" name="TaishoTo_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
			<%
			for aplngIdx = 1 to  31
				if (aplngIdx = apintDay_to) then	%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<font id="YoubiTo"></font>
		</td>
	</tr>
	
	


	<tr>
		<td WIDTH="60px" bgcolor="<% = SELLING_TABLE_TITLE %>" nowrap>
			<font color="white">明細</font>
		</td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>" width="220px">
			<select name="selMeisai" style="WIDTH: 55px">
			<option selected value="0">無し</option>
			<option value="1">有り</option>
			</select>
		</td>
		<td bgcolor="<% = SELLING_TABLE_FIELD %>" width="100px"><input type="button" style="WIDTH: 100px" name="btnReset" value="入力リセット" onclick="reset();afGetYoubiFrom();afGetYoubiTo();">
		</td>
	</tr>
	
	
	
	

	</table>
	
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	<input type="hidden" name="hidSessionId" value="<% = agstrSessionID %>">
	<input type="hidden" name="hidKigyoCnt">	

	</form>
	</body>

	</html>
<%


End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/12/04 Ver 001 版数を001とする  by 不老
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>