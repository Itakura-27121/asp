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
'*  版数　　　　　: 003
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2003/12/12 Ver 001 版数を001とする  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>
<%	
Dim agstrSql
Dim agintError
Dim aglngKigyoCd			'企業CD
Dim aglngTenpoCd			'店舗CD
Dim agstrTblData()			'検索結果データ
Dim agintResultFlg			'企業検索結果フラグ
Dim agintTenpoKbn			'店舗区分
Dim agstrTenpoTbl()			'検索店舗
Dim agintTenpoCnt			'店舗検索数
Dim agbooTenpoRes			'店舗検索結果
Dim agstrBumonTbl()			'検索部門
Dim agintBumonCnt			'部門検索数
Dim agbooBumonRes			'部門検索結果
	
	'DB接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
	else
		'メイン
		call asMain
	end if
	
	'DB接続解除
	call cfCloseDatabase 
	
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/12/12 Ver 001 版数を001とする  by 山村
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
	
	'店舗マスタより店舗区分取得
	if Not (afGetTenpoKbn()) then
		call asErrorHTML
		exit sub
	end if
		
	'検索条件の店舗データ取得
	if Not (afGetTenpo()) then
		call asErrorHTML
		exit sub
	end if
	
	'部門取得
	if not(afGetBumon()) then
		call asErrorHTML
		exit sub
	end if
	
	'本部時のみ親子コンボ作成
	if agintTenpoKbn = "1" then
		
		cgstrSecondValueNm	= "valBumon"									'リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtBumon"									'リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntBumon"									'リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrTenpoTbl,cgintFirst)							'配列セット(店舗)
		call csMoveArray(agstrBumonTbl,cgintSecond)						'配列セット(部門)
		call csMakeSecondArray(agbooBumonRes,agintTenpoCnt,0,0,1,2)		'Java配列セット
		call csResetSel
								
		call csChgSecondListValue()
		
	end if
	
	call asSetHTML
	
end sub


function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/12/12 Ver 001 版数を001とする  by 山村
'************************************************************************

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(agstrSql,agintTenpoKbn,false)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/12/12 Ver 001 版数を001とする  by 山村
'************************************************************************

	afGetTenpo= false
	
	if (agintTenpoKbn = "1") then '【本部】 
	
		agstrSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 " _
				 & "FROM M_店舗 " _
				 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
				 & "ORDER BY M_店舗.店舗CD"
		
		agbooTenpoRes = cfMkArraySearchData(agstrSql,agintTenpoCnt,agstrTenpoTbl,false)
		select case agbooTenpoRes
		case SQL_NG	'エラー
			agintError = 99
			exit function
		case SQL_DATA_NONE	'検索データ無し
			agintError = 1
			exit function
		end select
		
	end if
	
	afGetTenpo= true
	
End function

function afGetBumon()
'************************************************************************
'*  関数名　　: function afGetBumon() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部門データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/12/12 Ver 001 版数を001とする  by 山村
'************************************************************************

	afGetBumon = false
	
		'部門マスタからデータ取得
		agstrSql = "SELECT M_部門.店舗CD,M_部門.部門CD,M_部門.部門名称 " _
					 & "FROM M_部門 INNER JOIN M_店舗 " _
					 & "ON M_部門.企業CD = M_店舗.企業CD AND M_部門.店舗CD = M_店舗.店舗CD " _
					 & "WHERE M_部門.企業CD = " & aglngKigyoCd
		if (agintTenpoKbn <> "1") then '【店舗】 
			agstrSql = agstrSql & " AND M_部門.店舗CD = " & aglngTenpoCD
		end if
		agstrSql = agstrSql & " ORDER BY M_部門.店舗CD,M_部門.部門CD"
				 
		agbooBumonRes = cfMkArraySearchData(agstrSql,agintBumonCnt,agstrBumonTbl,false)
		select case agbooBumonRes
		case SQL_NG	'エラー
			agintError = 99
			exit function
		case SQL_DATA_NONE	'検索データ無し
			agintError = 3
			exit function
		end select
			
	afGetBumon = true
	
End function

Sub asSetHTML()
'************************************************************************
'*  関数名　　: Sub asSetHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/12/12 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
	<%if agintTenpoKbn = "1" then%>
	<body onload="document.frmKensaku.selTenpoList.onchange();">
	<%else%>
	<body>
	<%end if%>
	<form name="frmKensaku" method="post" action="meisai.asp" target="fraMeisai" onsubmit="return false">
		<!--検索条件ヘッダ-->
		<table height="100%" width="100%" align="center">
		<tr><td>
		<table WIDTH="270px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<%if agintTenpoKbn = "1" then%>
			<tr>
				<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<select name="selTenpoList" onchange="csChgSecondListValue(
					frmKensaku.selBumonList,frmKensaku.selTenpoList.selectedIndex
					,null,false,false,valBumon,txtBumon,cntBumon);" style="WIDTH:190px">
						<%call csMakeList(agstrTenpoTbl,0,1,0,false,agintTenpoCnt)%>
					</select>
				</td>
			</tr>
			<%else%>
				<input type="hidden" name="selTenpoList" value="<%=aglngTenpoCD%>">			
			<%end if%>
			<tr>
				<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部門名称</font></td>
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<select name="selBumonList" style="WIDTH:190px">
					<%if agintTenpoKbn <> "1" then
						call csMakeList(agstrBumonTbl,1,2,0,false,agintBumonCnt)
					  end if%>
					</select>
				</td>
			</tr>
		</table>
		</td></tr></table>
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn%>">
		<input type="hidden" name="hidPhase" value="0">
	</form>
	</body>
<%
end sub

Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/12/12 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>&apsql=<%=agstrSql%>";
	}
	//-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
