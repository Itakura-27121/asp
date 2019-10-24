<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : kensaku.asp
'*  ?A???@?@?@?@?@: 003
'*  ?@?\?T?v?@?@?@: ???o?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2001/01/17 Ver 001 ?A???d001?A?・?e  by ?a?J
'*				 : 2001/03/28 Ver 002 ?a?E???C?A?E?g?I?I?X by ?R?o
'*				 : 2001/04/17 Ver 003 METAA，T?I?E?u?I?X?@by ?N?c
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
<link rel="StyleSheet" type="text/css" href="<% = GC_StyleSheet %>">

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
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード
Dim agstrSessionID				'セッションID
Dim agstrTokuiDataTbl()			'得意先保存配列
Dim agintTokuiDataCnt			'得意先保存配列・件数
Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim i							'カウンタ
Dim aglngYear_First				'年始め
Dim aglngYear_Last				'年終わり
Dim agintYear_From              '売上日・年From
Dim agintMonth_From             '売上日・月From
Dim agintDay_From				'売上日・日From
Dim agintYear_To				'売上日・年To
Dim agintMonth_To				'売上日・月To
Dim agintDay_To					'売上日・日To
Dim agstrTokuiData              '得意先全データ

	call asMain()
	call csOpenSiireSubWin()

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
'*  更新履歴　: 2001/11/08 Ver 001 版数を001とする  by 高松
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrSessionID = session.SessionID
	
	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

	'検索条件の得意先データ取得
	if (afGetTokui=false) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の締日データ取得
	if (afGetShimebi=false) then
		call asErrorHTML
		exit sub
	end if
	
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetTokui()
'************************************************************************
'*  関数名　　: function afGetTokui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の得意先データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/08 Ver 001 版数を001とする  by 高松
'************************************************************************
Dim apstrSql			'SQL文
Dim aplngIdx			'ループカウンタ

	afGetTokui = false
	
	'企業選択マスタ・仕入先マスタからデータ取得
	apstrSql = "SELECT 得意先CD, 得意先名称 " _
			 & "FROM M_得意先 " _
			 & "WHERE 企業CD=" & aglngKigyoCd & " " _
			 & "ORDER BY 得意先CD" 
	
	select case cfMkArraySearchData(apstrSql,agintTokuiDataCnt,agstrTokuiDataTbl,True)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS

	end select
	
	'選択無し対応のため、全得意先分の得意先ｺｰﾄﾞも変数にもっておく
	agstrTokuiData = ""
	for aplngIdx = 0 to ubound(agstrTokuiDataTbl,2)
		agstrTokuiData = agstrTokuiData & right("00000000" & agstrTokuiDataTbl(0,aplngIdx),8)
	next
	
	afGetTokui = true
End function
%>

<%
function afGetShimebi()
'************************************************************************
'*  関数名　　: function afGetShimebi() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の締日データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/08 Ver 001 版数を001とする  by 高松
'************************************************************************
dim apstrSql			'SQL文
Dim aplngIdx			'ループカウンタ
Dim apintTemp
Dim apstrTemp
	
	afGetShimebi = false
	
	apstrSql = "SELECT 締日 " _
			 & "FROM M_企業 " _
			 & "WHERE 企業CD=" & aglngKigyoCd 
	
	xStr ="select 締日 from M_企業 where 企業CD = " & aglngKigyoCd
	
	if cfGetSearchData(xStr,apintTemp,true) <> SQL_SUCCESS then
		agintError=2
		exit function
	end if
	
	'年始め、終わりセット
	aglngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))
	aglngYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))

	if cint(apintTemp) < cint(DatePart("d",now)) then
		agintYear_To = DatePart("yyyy",dateadd("m",1,now))
		agintMonth_To = DatePart("m",dateadd("m",1,now))
		agintDay_To = cint(apintTemp)
	else
		agintYear_To=DatePart("yyyy",now)								'当年
		agintMonth_To=DatePart("m",now)									'当月
		if cint(apintTemp) = 99 then
			agintDay_To = cint(right(cfGetLastDate(left(now,10)),2))	'月末日
		else
			agintDay_To = cint(apintTemp)
		end if
	end if

	apstrTemp = cstr(agintYear_To) & "/" & cstr(cfZeroFmt(agintMonth_To,2)) & "/" & cstr(cfZeroFmt(agintDay_To,2))
	
	if cint(apintTemp) = 99 then
		agintYear_From = agintYear_To
		agintMonth_From = agintMonth_To
		agintDay_From = 1
	else
		agintYear_From = DatePart("yyyy",dateadd("d",1,dateadd("m",-1,cdate(apstrTemp))))
		agintMonth_From = DatePart("m",dateadd("d",1,dateadd("m",-1,cdate(apstrTemp))))
		agintDay_From = DatePart("d",dateadd("d",1,dateadd("m",-1,cdate(apstrTemp))))
	end if
	
	afGetShimebi = true
	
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
'*  更新履歴　: 2001/11/08 Ver 001 版数を001とする  by 高松
'************************************************************************
Dim aplngIdx			'ループカウンタ

%>
	<script language="JavaScript">	
	function afSetselTokui(){
		var apintCnt
		
		apintCnt = 0
		if (frmKensaku.selTokui[0].selected){
			for(var i = 1;i<= frmKensaku.selTokui.length-1;i++){
				apintCnt = apintCnt + 1
			}		
		}else{
			for(var i = 1;i<= frmKensaku.selTokui.length-1;i++){
				if (frmKensaku.selTokui[i].selected){
					apintCnt = apintCnt + 1
				}
			}		
		}
		
		if (apintCnt>500){
			alert("得意先は500件以内で選択してください")
			return false;
		}else if (apintCnt==0) {
			alert("得意先を選択してください")
			return false;
		}else{
			frmKensaku.hidMeisaiCnt.value = apintCnt
			return true;
		}
	}
	</script>
	
	<!--HTML本文開始-->
	<body onload="frmKensaku.selTokui.focus();afGetYoubiFrom();afGetYoubiTo();" onUnload="asCloseSubwin();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">
	
	<!--ボタン部-->
	<!--検索条件ヘッダ-->
	<table ALIGN="center" WIDTH="370px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GC_TABLE_BORDERCOLOR %>" bordercolordark="<% = GC_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GC_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="60px" bgcolor="<%=GC_TABLE_TITLE%>" nowrap>
			<font color="white">得意先名</font>
		</td>
		<td WIDTH="*" bgcolor="<%=GC_TABLE_FIELD%>" colspan="2">
		<select name="selTokui" style="WIDTH: 300px" multiple size="3">
			<option selected value="0">選択無し</option>
			<%for i=0 to agintTokuiDataCnt-1%>
				<option value="<%=agstrTokuiDataTbl(0,i)%>"><%=agstrTokuiDataTbl(1,i)%></option>
			<%next%>
		</select>
		</td>
		<!--<td WIDTH="100px" bgcolor="<%=GC_TABLE_FIELD%>">			
			<input type="button" style="WIDTH: 100px" name="btnShiiresaki" value="得意先検索" onclick="csOpenSiireSubWin('frmKensaku.selTokui',null)">
		</td>-->
    </tr>
    
    <tr>
		<td WIDTH="60px" bgcolor="<% = GC_TABLE_TITLE %>" nowrap>
			<font color="white">売上日</font>
		</td>
		<td noWrap HEIGHT="20px" bgcolor="<% = GC_TABLE_FIELD %>">
			<!--年From-->
			<select size="1" name="TaishoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiFrom();">
			<%for aplngIdx = aglngYear_First to  aglngYear_Last
				if aplngIdx = agintYear_From then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next%>
			</select>年
			
			<!--月From-->
			<select size="1" name="TaishoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
			<%for aplngIdx = 1 to  12
				if aplngIdx = agintMonth_From then	'システム月か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if
			next%>
			</select>月
			
			<!--日From-->
			<select size="1" name="TaishoFrom_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
			<%for aplngIdx = 1 to  31
				if aplngIdx = agintDay_From then%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if
			next%>
			</select>日
			<font id="YoubiFrom"></font>&nbsp;～　<br>
			
			<!--年To-->
			<select size="1" name="TaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiTo();">
			<%for aplngIdx = aglngYear_First to  aglngYear_Last
				if aplngIdx = agintYear_To then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next%>
			</select>年
			
			<!--月To-->
			<select size="1" name="TaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
			<%for aplngIdx = 1 to  12
				if aplngIdx = agintMonth_To then	'システム月か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next%>
			</select>月
			
			<!--日To-->
			<select size="1" name="TaishoTo_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
			<%for aplngIdx = 1 to  31
				if (aplngIdx = agintDay_To) then%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next%>
			</select>日
			<font id="YoubiTo"></font>
		</td>
		<td bgcolor="<%=GC_TABLE_FIELD%>" width="100px"><input type="button" style="WIDTH: 100px" name="btnReset" value="入力リセット" onclick="reset();afGetYoubiFrom();afGetYoubiTo();">
		</td>
	</tr>

	</table>
	
		<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="hidTenpoCd" value="<%=aglngTenpoCd%>">
		<input type="hidden" name="hidSessionId" value="<%=agstrSessionID%>">
		<input type="hidden" name="hidTokuiData" value="<%=agstrTokuiData%>">
		<input type="hidden" name="hidMeisaiCnt">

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
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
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