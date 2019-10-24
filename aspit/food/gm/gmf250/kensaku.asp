<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/17 Ver 001 版数を001とする  by 大谷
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<%
'変数宣言
Dim aglngKigyoCd						'所属企業コード
Dim aglngTenpoCd						'所属店舗コード
Dim agstrGyotaiDataTbl()				'業態名保存配列
Dim agintGyotaiDataCnt					'業態名保存配列・件数
Dim agstrDaibunruiDataTbl()				'大分類名保存配列
Dim agintDaibunruiDataCnt				'大分類名保存配列・件数
Dim agintError							'エラー処理コード
Dim i									'カウンタ
	
aglngKigyoCd = Session("wk_ComCD")
aglngTenpoCd = Session("wk_BrcCD")

call asMain()
%>

<%
Sub asMain
	'検索条件の業態データ取得
	if (afGetGyotai=false) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の大分類データ取得
	if (afGetDaibunrui=false) then
		call asErrorHTML
		exit sub
	end if
	
	'HTML作成
	call asMakeHTML
End Sub
%>

<%
function afGetGyotai()
'************************************************************************
'*  関数名　　: function afGetGyotai() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の業態データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
dim apstrSql	'SQL文


	afGetGyotai = false
	
	'配送部門マスタからデータ取得
	apstrSql = "SELECT 業態CD,業態名称 FROM M_業態 WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 業態CD"
	select case cfMkArraySearchData(apstrSql,agintGyotaiDataCnt,agstrGyotaiDataTbl,True)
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
	
	afGetGyotai = true
End function
%>

<%
function afGetDaibunrui()
'************************************************************************
'*  関数名　　: function afGetDaibunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の大分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
dim apstrSql	'SQL文

	afGetDaibunrui = false
	
	apstrSql = "SELECT 大分類CD,大分類名称 FROM M_大分類 WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 大分類CD"
	select case cfMkArraySearchData(apstrSql,agintDaibunruiDataCnt,agstrDaibunruiDataTbl,True)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無しエラー
		agintError = 2
		exit function
	case SQL_SUCCESS
		
	end select

	afGetDaibunrui = true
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
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>
	<!--HTML本文開始-->
	<body onload="DataSendToCommand_Gyotai();DataSendToCommand_Dai();">
	<form action="" method="POST" name="frmChoose">
	
	<!--検索条件ヘッダ-->
	<table  height="100%" width="100%">
	<tr><td valign=middle>
	

	<table WIDTH="287px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center"><font color="white">検索条件</font></td>
		</tr>
	</table>

	<!--検索条件-->
	<table WIDTH="280px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">業態名</font>
		</td>
		<!--業態データ-->
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			<select name="selGyotai" onclick="DataSendToCommand_Gyotai();" style="WIDTH: 220px">
			<%
			for i=0 to agintGyotaiDataCnt-1
				%>
				<option value=<% = agstrGyotaiDataTbl(0,i) %>><% = agstrGyotaiDataTbl(1,i) %></option>
				<%
			next
			%>
			</select>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
			<font color="white">大分類名</font>
		</td>
		<!--大分類データ-->
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap>
			<select name="selDaibunrui" onclick="DataSendToCommand_Dai();" style="WIDTH: 220px">
			<%
			for i=0 to agintDaibunruiDataCnt-1
				%>
				<option value=<% = agstrDaibunruiDataTbl(0,i) %>><% = agstrDaibunruiDataTbl(1,i) %></option>
				<%
			next
			%>
			</select>
		</td>
	</tr>
	</table>	
	
	
	</td>
	</tr>
	
	</table>	


	</form>
	</body>
	<script Language="JavaScript">
	<!--
	//業態をcommand.aspに送る
	function DataSendToCommand_Gyotai()
	{
		//明細表示用
		parent.fraCommand.document.frmMeisai.hidGyotaiCd.value = document.frmChoose.selGyotai.value;
	}
	//大分類をcommand.aspに送る
	function DataSendToCommand_Dai()
	{
		//明細表示用
		parent.fraCommand.document.frmMeisai.hidDaibunruiCd.value = document.frmChoose.selDaibunrui.value;
	}
	-->
	</script>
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