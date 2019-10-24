<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2002/04/02 Ver 001 版数を001とする  by 宮城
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
	Dim agstrGyosyaTbl()		'検索仕入先
	Dim agintGyosyaCnt			'仕入先検索数
	Dim agbooGyosyaRes			'仕入先検索結果
	
	'メイン
	call asMain
	
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 001 版数を001とする  by 宮城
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
	
	'仕入先取得
	if not(afGetKigyoCd()) then
		call asErrorHTML
		exit sub
	end if
	
	'本部時のみ親子コンボ作成
	if agintTenpoKbn = "1" then
		
		cgstrSecondValueNm	= "valGyosya"									'リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtGyosya"									'リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntGyosya"									'リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrTenpoTbl,cgintFirst)							'配列セット(店舗)
		call csMoveArray(agstrGyosyaTbl,cgintSecond)						'配列セット(仕入先)
		call csMakeSecondArray(agbooGyosyaRes,agintTenpoCnt,0,0,1,2)		'Java配列セット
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
'*  更新履歴　: 2002/04/02 Ver 001 版数を001とする  by 宮城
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
'*  更新履歴　: 2002/04/02 Ver 001 版数を001とする  by 宮城
'************************************************************************

	afGetTenpo= false
	
	if (agintTenpoKbn = "1") then '【本部】 
	
		agstrSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 " _
				 & "FROM M_店舗 " _
				 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
				 & "ORDER BY M_店舗.店舗CD"
		
		agbooTenpoRes = cfMkArraySearchData(agstrSql,agintTenpoCnt,agstrTenpoTbl,True)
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

function afGetKigyoCd()
'************************************************************************
'*  関数名　　: function afGetKigyoCd() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の仕入先データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 001 版数を001とする  by 宮城
'************************************************************************

	afGetKigyoCd = false
	
		'店舗仕入先マスタからデータ取得
		agstrSql = "SELECT M_店舗仕入先選択.店舗CD,M_店舗仕入先選択.仕入先CD,M_仕入先.仕入先略称 " _
					 & "FROM M_店舗仕入先選択 inner join M_仕入先 on " _
					 & "M_店舗仕入先選択.仕入先CD = M_仕入先.仕入先CD " _
					 & "WHERE M_店舗仕入先選択.企業CD = " & aglngKigyoCd 
		if (agintTenpoKbn <> "1") then '【店舗】 
			agstrSql = agstrSql & " AND M_店舗仕入先選択.店舗CD = " & aglngTenpoCD
		end if
		agstrSql = agstrSql & " ORDER BY M_店舗仕入先選択.店舗CD,M_店舗仕入先選択.仕入先CD"
				 
		agbooGyosyaRes = cfMkArraySearchData(agstrSql,agintGyosyaCnt,agstrGyosyaTbl,True)
		select case agbooGyosyaRes
		case SQL_NG	'エラー
			agintError = 99
			exit function
		case SQL_DATA_NONE	'検索データ無し
			agintError = 3
			exit function
		end select
			
	afGetKigyoCd = true
	
End function

Sub asSetHTML()
'************************************************************************
'*  関数名　　: Sub asSetHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
	<%if agintTenpoKbn = "1" then%>
	<body onload="document.frmKensaku.selTenpoList.onchange();">
	<%else%>
	<body>
	<%end if%>
	<form name="frmKensaku" method="post" action="meisai.asp" target="fraMeisai" onsubmit="return false">
		<!--検索条件ヘッダ-->
		<table  height="100%" width="100%" align=center>
		<tr><td>
		<table WIDTH="270px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<%if agintTenpoKbn = "1" then%>
			<tr>
				<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<select name="selTenpoList" onchange="csChgSecondListValue(
					frmKensaku.selGyosyaList,frmKensaku.selTenpoList.selectedIndex
					,null,false,false,valGyosya,txtGyosya,cntGyosya);" style="WIDTH:190px">
						<%call csMakeList(agstrTenpoTbl,0,1,0,false,agintTenpoCnt)%>
					</select>
				</td>
			</tr>
			<%else%>
				<input type="hidden" name="selTenpoList" value="<%=aglngTenpoCD%>">			
			<%end if%>
			<tr>
				<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">仕入先名称</font></td>
				<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<select name="selGyosyaList" style="WIDTH:190px">
					<%if agintTenpoKbn <> "1" then
						call csMakeList(agstrGyosyaTbl,1,2,0,false,agintGyosyaCnt)
					  end if%>
					</select>
				</td>
			</tr>
		</table>
		</td></tr></table>
		<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>
		<INPUT type="hidden" name="hidTenpoKbn"  value="<%=agintTenpoKbn%>">
		<INPUT type="hidden" name="hidPhase"  value="0">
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
'*  更新履歴　: 2002/04/02 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>&apsql=<%=agstrSql%>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
