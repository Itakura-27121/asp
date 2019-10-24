<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/04/22 Ver 001 版数を001とする  by Tanaka
'*  更新履歴　　　: 2011/04/26 Rev 11.4.26 金額赤字表示機能追加 by 神田
'*  　　　　　　　: Rev 17.6.20   No.17_033  在庫履歴ファイルのデータ削除対応 検索条件部対象月範囲変更  by tamura
'************************************************************************
%>

<%
'変数宣言
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード

Dim agvalTblData()				'検索結果データ
Dim agvalTblCnt					'検索結果データ

Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim i							'カウンタ
Dim agintTenpoKbn				'店舗区分（0：店舗 1:本部）
Dim agstrSql					'SQL文
Dim	agstrMonth					'今月度
Dim agstrTenpoData              '店舗データ

Dim agstrKigyoDataTbl()
Dim agintKigyoDataCnt
Dim apstrTenpoResult
Dim apstrKigyoResult
Dim apBaseDate

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

	//年月チェック(プレビューボタン押下時)
	function afNengetuChk()
	{
		var xDate;
		//システム月以後はエラー
		xDate = document.frmKensaku.Taisho_Year.value + '/' + document.frmKensaku.Taisho_Month.value;
		if (frmKensaku.hidMonth.value<xDate){
			alert("未来日付は指定できません");
			return false;
		}
		
		return true;
	}

	//店舗検索ウィンドウclose
	function afjWinClose(){
		if(window.subWin){
			window.subWin.close();
		}
	}
//-->
</script>


</head>

<%

	call asMain()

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
'*  更新履歴　: 2010/4/22 Ver 001 版数を001とする  by Tanaka
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")

	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

	'基点日取得
	if (afGetHiduke=false) then
		call asErrorHTML
		exit sub
	end if
	'検索条件の企業データ取得
	if Not (afGetKigyo()) then
		call asErrorHTML
		exit sub
	end if

	'検索条件の店舗データ取得
	if Not (afGetTenpo()) then
		call asErrorHTML
		exit sub
	end if

	'在庫ｺﾝﾄﾛｰﾙﾏｽﾀ取得
	if Not (afGetZaikoM()) then
		call asErrorHTML
		exit sub
	end if
	
	'HTML作成
	call asMakeHTML
	
End Sub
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
'*  更新履歴　: 2010/4/22 Ver 001 版数を001とする  by Tanaka
'*  　　　　　: Rev 17.6.20   No.17_033  在庫履歴ファイルのデータ削除対応 検索条件部対象月範囲変更  by tamura
'************************************************************************
Dim apintYear_First		'年始め
Dim apintYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apintYear
Dim apintMonth
Dim apstrSQL 
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay
	
	call csMoveArray(agstrKigyoDataTbl,cgintFirst)					'配列セット(企業)	
	call csChgSecondListValue	
	
	' 企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'店舗リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(agvalTblData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,agintKigyoDataCnt,2,3,1,2)	'Java配列セット

	'年始め、終わりセット
	apintYear_First = DatePart("yyyy",dateadd("yyyy",-2,agstrSysDate))
	apintYear_Last = left(agstrSysDate,4)
	
	apstrSQL = "SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		agintError = 99
		call asErrorHTML
		exit sub
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		call asErrorHTML
		exit sub
	end select

	apstrTempDay=left(cfSetDatetime,10)
	
	call csGetGetudo(apstrTempDay,apstrTemp(0,0),apstrTemp(1,0),agstrMonth)	'月度取得
	
	apintYear = year(agstrmonth)
	apintMonth = month(agstrmonth)

%>

	<!--HTML本文開始-->
	<body onload="csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);frmKensaku.Taisho_Year.focus();"
		  onunload="afjWinClose();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">

	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr><td>

	<!--検索条件-->
	<table ALIGN="center" WIDTH="490px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">

	<tr>
		<td WIDTH="80px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
			<font color="white">対象月</font>
		</td>

		<td noWrap HEIGHT="20px" bgcolor="<% = GF_TABLE_FIELD %>">
			<!--年-->
			<select size="1" name="Taisho_Year" style="HEIGHT: 20px; WIDTH: 55px">
			<%
			for aplngIdx = apintYear_First to  apintYear_Last
				if (aplngIdx = apintYear) then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
			<!--月-->
			<select size="1" name="Taisho_Month" style="HEIGHT: 20px; WIDTH: 40px">
			<%
			for aplngIdx = 1 to  12
		
				if (aplngIdx = apintMonth) then	'システム月度か？%>
					<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月度より過去一年
			
		</td>
	</tr>
		<tr> 
			<td width="80px" nowrap bgcolor=<% = GF_TABLE_TITLE %>>
				<font color=white>企業名(E)</font>
			</td> 
			<td nowrap bgcolor=<% = GF_TABLE_FIELD %>>
				<select name="selKigyo" style="WIDTH:100%" size="1"
				 onchange="csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
						   afjWinClose();">
					<% call csMakeList(agstrKigyoDataTbl,0,1,null,false,agintKigyoDataCnt) %>
				</select>
			</td>
		</tr>            
		<tr> 
			<td width="80px" nowrap bgcolor=<% = GF_TABLE_TITLE_SEARCH %>>
				<table width="100%" border="0" cellpadding="0" cellspacing="0" style="padding:0; margin:0; cursor:pointer;"
				 onclick="asOpenTenpoSubWinS_multiChk();">
				<tr>
					<td align="left">
						<font color="white">店舗名</font>
					</td align="right">
					<td align="right">
						<img src="../images/megane.png" width="23px" height="23px">
					</td>
					<td width="5px"></td>
				</tr>
				</table>
			</td> 
			<td nowrap bgcolor=<% = GF_TABLE_FIELD %> width="410px">
				<select name="selTenpo" style="WIDTH:100%" multiple size="4">
				</select>
			</td>
		</tr>
	</table>
	</td>
	</tr>
	
	</table>
		<input type="hidden" name="hidKigyoCd"		value="<% =aglngKigyoCd %>">
		<input type="hidden" name="hidTenpoData"	value="<% =agstrTenpoData%>">
		<input type="hidden" name="hidTenpoKBN"		value="<% =agintTenpoKbn%>">
		<input type="hidden" name="hidMonth"		value="<% =agstrMonth%>"> 
		<input type="hidden" name="hidBaseDate"		value="<% =apBaseDate%>"> 
	</form>
	</body>

	</html>
<%
	call csOpenTenpoSubWinS_multiChk

End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 基点日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/4/22 Ver 001 版数を001とする  by Tanaka
'************************************************************************
	
	Select Case cfGetKijunbi(aglngKigyoCd,apBaseDate,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = 99
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description, "Error", SESSION("PROCID"))
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select

	afGetHiduke = true

End function

function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/4/22 Ver 001 版数を001とする  by Tanaka
'************************************************************************
Dim xSql		'SQL文
Dim aplngTenpoCd	'店舗ｺｰﾄﾞ
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ
Dim xTemp
Dim xCnt
Dim xTempArray()

	afGetKigyo = false
		
	'SQL文作成
	
	'検索データの取得
	apstrKigyoResult = cfGetKigyoE(aglngKigyoCd, apBaseDate, 0, agintKigyoDataCnt, agstrKigyoDataTbl, True)
	Select Case apstrKigyoResult
		case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			call asErrorHTML(0)
			exit function
		case SQL_NG
			'Dbエラー時処理
			call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			call asErrorHTML(99)
			exit function
	end select

	afGetKigyo = true

End function

function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/4/22 Ver 001 版数を001とする  by Tanaka
'************************************************************************

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(agstrSql,agintTenpoKbn,True)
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
	
	afGetTenpoKbn = true
	
End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/4/22 Ver 001 版数を001とする  by Tanaka
'************************************************************************
'dim apstrSql	'SQL文
Dim apintidx

	afGetTenpo = false
	
	'店舗マスタからデータ取得
	apstrTenpoResult = cfGetTenpoE(aglngKigyoCd, apBaseDate, 0, agvalTblCnt, agvalTblData, True)
	select case apstrTenpoResult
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
	
	'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
	agstrTenpoData = ""
	for apintidx = 0 to ubound(agvalTblData,2)
		If CLng(Trim(CStr(agvalTblData(0, apintidx)))) > 0 Then
			if agstrTenpoData = "" then
				agstrTenpoData = agvalTblData(1,apintidx)
			else 
				agstrTenpoData = agstrTenpoData & "," & agvalTblData(1,apintidx)
			end if
		end if
	next
	
	afGetTenpo = true
	
End function
%>

<%
function afGetZaikoM()
'************************************************************************
'*  関数名　　: function afGetZaikoM() 
'*  版数　　　: 001
'*  機能概要　: 在庫ｺﾝﾄﾛｰﾙﾏｽﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/4/22 Ver 001 版数を001とする  by Tanaka
'************************************************************************
Dim apstrSql	'SQL文
Dim apintCD

	afGetZaikoM = false
	
	'店舗マスタからデータ取得
	apstrSql = "SELECT M_在庫ｺﾝﾄﾛｰﾙ.企業CD " 
	apstrSql = apstrSql & "FROM M_在庫ｺﾝﾄﾛｰﾙ "
	apstrSql = apstrSql & " left join M_店舗"
	apstrSql = apstrSql & "   ON M_在庫ｺﾝﾄﾛｰﾙ.企業CD=M_店舗.企業CD"
	apstrSql = apstrSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
	apstrSql = apstrSql & "    OR M_店舗.FCｻﾞｰ企業CD=" & aglngKigyoCd

	select case cfGetSearchData(apstrSql,apintCD,True)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		exit function
	case SQL_SUCCESS

	end select
	
	afGetZaikoM = true
	
End function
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
'*  更新履歴　: 2010/4/22 Ver 001 版数を001とする  by Tanaka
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
<script language="JavaScript">
<!--
//店舗検索サブウィンドウ
function asOpenTenpoSubWinS_multiChk(){

	var jKigyoCd
	if (frmKensaku.selKigyo.value==0){
		jKigyoCd=''
	}else{
		jKigyoCd=frmKensaku.selKigyo.value
	}

	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aglngKigyoCd%>,'<%=apBaseDate%>',0,2,jKigyoCd,undefined,12)
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}	
-->
</script>