<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/08 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
Dim agintError				'エラーCD
Dim agstrHKigyoCd			'引継ぎ企業CD
Dim agstrSyokuzaiCd			'引継ぎ食材CD
Dim agstrHyojiTbl(16)		'表示用配列
Dim xTemp					'Temp変数

'メイン
call asMain
%>

<%	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrHKigyoCd = Request("hidKigyoCd")				'引継ぎ企業CD
	agstrSyokuzaiCd = Request("hidSyokuzaiCd")			'引継ぎ食材CD
	agintError = 0										'エラーコード(初期化)
	
	'表示データ取得
	if afGetData = false then
		if agintError <> 0 then
			'エラー画面へ
			call asErrorHTML
		end if
		exit sub
	end if
	
	'HTML出力
	call asMakeHTML	
End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apstrTempTbl()		'Temp配列
Dim apstrShiireCd		'旧仕入先CD
Dim apstrGSyokuzaiCd	'旧業者食材CD
Dim apstrNewShiireCd	'新仕入先CD
Dim apstrNewGSyokuzaiCd	'新業者食材CD

	afGetData = false
	
	'M_企業食材からデータ取得
	xStr = "SELECT 企業食材名称,新仕入先開始日,旧食材ID,新食材ID FROM M_企業食材 "
	xStr = xStr & "WHERE 企業CD = " & agstrHKigyoCd & " AND 企業食材CD = '" & agstrSyokuzaiCd & "' "
	select case cfMkArraySearchData(xStr,xTemp,apstrTempTbl,True)
	case SQL_DATA_NONE
	'表示データ存在なし
		agintError = 96
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	agstrHyojiTbl(0)  = agstrSyokuzaiCd				'企業食材CD
	agstrHyojiTbl(1)  = apstrTempTbl(0,0)			'企業食材名
	if apstrTempTbl(1,0) = "9999/99/99" then
		agstrHyojiTbl(16)  = ""						'新仕入先開始日
	else
		agstrHyojiTbl(16) = apstrTempTbl(1,0)		'新仕入先開始日
	end if
	apstrGSyokuzaiCd  = apstrTempTbl(2,0)			'旧食材ID
	apstrNewGSyokuzaiCd  = apstrTempTbl(3,0)		'新食材ID
	
	'VM_企業仕入先&M_業者企業食材からデータ取得(旧)
	xStr = "SELECT VM_企業仕入先.仕入先略称, M_業者企業食材.規格, M_業者企業食材.本部旧売価, M_業者企業食材.店舗旧売価, "
	xStr = xStr & "M_業者企業食材.新単価開始日, M_業者企業食材.本部新売価, M_業者企業食材.店舗新売価,M_業者企業食材.業者CD "
	xStr = xStr & "FROM M_業者企業食材 INNER JOIN VM_企業仕入先 ON (M_業者企業食材.企業CD = VM_企業仕入先.企業CD) "
	xStr = xStr & "AND (M_業者企業食材.業者CD = VM_企業仕入先.仕入先CD) "
	xStr = xStr & "WHERE M_業者企業食材.企業CD = " & agstrHKigyoCd & " AND M_業者企業食材.食材ID = " & apstrGSyokuzaiCd & " "
	select case cfMkArraySearchData(xStr,xTemp,apstrTempTbl,True)
	case SQL_DATA_NONE
	'表示データ存在なし
		agintError = 96
		exit function
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
	apstrShiireCd     = apstrTempTbl(7,0)			'旧仕入先CD
	agstrHyojiTbl(2)  = apstrTempTbl(0,0)			'仕入先名称(旧)
	agstrHyojiTbl(3)  = apstrTempTbl(1,0)			'規格(旧)
	agstrHyojiTbl(4)  = apstrTempTbl(2,0)			'本部旧売価(旧)
	agstrHyojiTbl(5)  = apstrTempTbl(3,0)			'店舗旧売価(旧)
	if apstrTempTbl(4,0) = "9999/99/99" then
		agstrHyojiTbl(6)  = ""						'新単価開始日(旧)
	else
		agstrHyojiTbl(6)  = apstrTempTbl(4,0)		'新単価開始日(旧)
	end if
	agstrHyojiTbl(7)  = apstrTempTbl(5,0)			'本部新売価(旧)
	agstrHyojiTbl(8)  = apstrTempTbl(6,0)			'店舗新売価(旧)
	
	if cstr(apstrNewShiireCd) = "0" or cstr(apstrNewShiireCd) = "" then
	'新仕入先無し
		agstrHyojiTbl(9)   = ""							'仕入先名称(新)
		agstrHyojiTbl(10)  = ""							'規格(新)
		agstrHyojiTbl(11)  = ""							'本部旧売価(新)
		agstrHyojiTbl(12)  = ""							'店舗旧売価(新)
		agstrHyojiTbl(13)  = ""							'新単価開始日(新)
		agstrHyojiTbl(14)  = ""							'本部新売価(新)
		agstrHyojiTbl(15)  = ""							'店舗新売価(新)
	else
		'VM_企業仕入先&M_業者企業食材からデータ取得(新)
		xStr = "SELECT VM_企業仕入先.仕入先略称, M_業者企業食材.規格, M_業者企業食材.本部旧売価, M_業者企業食材.店舗旧売価, "
		xStr = xStr & "M_業者企業食材.新単価開始日, M_業者企業食材.本部新売価, M_業者企業食材.店舗新売価,M_業者企業食材.業者CD "
		xStr = xStr & "FROM M_業者企業食材 INNER JOIN VM_企業仕入先 ON (M_業者企業食材.企業CD = VM_企業仕入先.企業CD) "
		xStr = xStr & "AND (M_業者企業食材.業者CD = VM_企業仕入先.仕入先CD) "
		xStr = xStr & "WHERE M_業者企業食材.企業CD = " & agstrHKigyoCd & " AND M_業者企業食材.食材ID = " & apstrNewGSyokuzaiCd & " "
		select case cfMkArraySearchData(xStr,xTemp,apstrTempTbl,True)
		case SQL_DATA_NONE
		'表示データ存在なし
			agintError = 96
			exit function
		case SQL_NG
		'エラー
			agintError = 99
			exit function
		end select
		apstrNewShiireCd   = apstrTempTbl(7,0)			'新仕入先CD
		agstrHyojiTbl(9)   = apstrTempTbl(0,0)			'仕入先名称(新)
		agstrHyojiTbl(10)  = apstrTempTbl(1,0)			'規格(新)
		agstrHyojiTbl(11)  = apstrTempTbl(2,0)			'本部旧売価(新)
		agstrHyojiTbl(12)  = apstrTempTbl(3,0)			'店舗旧売価(新)
		if apstrTempTbl(4,0) = "9999/99/99" then
			agstrHyojiTbl(13)  = ""						'新単価開始日(新)
		else
			agstrHyojiTbl(13)  = apstrTempTbl(4,0)		'新単価開始日(新)
		end if
		agstrHyojiTbl(14)  = apstrTempTbl(5,0)			'本部新売価(新)
		agstrHyojiTbl(15)  = apstrTempTbl(6,0)			'店舗新売価(新)
	end if
	afGetData = true
End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head><body>
<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr><td NOWRAP align="center" valign="top">
<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"><tr>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="20px" nowrap align="left">
	<font color="white">食材ｺｰﾄﾞ</font></td>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="125px" height="20px" nowrap align="right">
	<% = cfSetSpace(agstrHyojiTbl(0)) %></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="55px" height="20px" nowrap align="left">
	<font color="white">食材名</font></td>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="335px" height="20px" nowrap align="left">
	<% = cfSetSpace(agstrHyojiTbl(1)) %></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px" height="20px" nowrap align="left">
	<font color="white">新仕入先開始日</font></td>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="90px" height="20px" nowrap align="left">
	<% = cfSetSpace(agstrHyojiTbl(16)) %></td></tr></table>

<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>"><tr>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="260px" height="20px" nowrap align="left">
	<font color="white">仕入先名</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px" height="20px" nowrap align="left">
	<font color="white">規格</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" height="20px" nowrap align="left">
	<font color="white">本部単価</font></td>	
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" height="20px" nowrap align="left">
	<font color="white">店舗単価</font></td>	
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" height="20px" nowrap align="left">
	<font color="white">新単価開始日</font></td>	
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" height="20px" nowrap align="left">
	<font color="white">本部新単価</font></td>	
<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" height="20px" nowrap align="left">
	<font color="white">店舗新単価</font></td></tr><tr>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
	<% = cfSetSpace(agstrHyojiTbl(2)) %></td>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
	<% = cfSetSpace(agstrHyojiTbl(3)) %></td>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="right">
	<% = cfSetSpace(agstrHyojiTbl(4)) %></td>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="right">
	<% = cfSetSpace(agstrHyojiTbl(5)) %></td>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
	<% = cfSetSpace(agstrHyojiTbl(6)) %></td>	
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="right">
	<% = cfSetSpace(agstrHyojiTbl(7)) %></td>	
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="right">
	<% = cfSetSpace(agstrHyojiTbl(8)) %></td></tr><tr>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" nowrap align="left">
	<font color="white">新仕入先名</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" nowrap align="left">
	<font color="white">規格</font></td>
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" nowrap align="left">
	<font color="white">本部単価</font></td>	
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" nowrap align="left">
	<font color="white">店舗単価</font></td>	
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" nowrap align="left">
	<font color="white">新単価開始日</font></td>	
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" nowrap align="left">
	<font color="white">本部新単価</font></td>	
<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" nowrap align="left">
	<font color="white">店舗新単価</font></td></tr><tr>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
	<% = cfSetSpace(agstrHyojiTbl(9)) %></td>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
	<% = cfSetSpace(agstrHyojiTbl(10)) %></td>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="right">
	<% = cfSetSpace(agstrHyojiTbl(11)) %></td>
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="right">
	<% = cfSetSpace(agstrHyojiTbl(12)) %></td>	
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
	<% = cfSetSpace(agstrHyojiTbl(13)) %></td>	
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="right">
	<% = cfSetSpace(agstrHyojiTbl(14)) %></td>	
<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="right">
	<% = cfSetSpace(agstrHyojiTbl(15)) %></td></tr></table>
</td></tr></table>
</body>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</html>
<%	
End sub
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
'*  更新履歴　: 2001/02/15 Ver 001 版数を001とする  by 志藤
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