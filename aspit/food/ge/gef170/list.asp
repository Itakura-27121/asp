<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2007/12/03 Rev 7.12.3 新規作成 by 安倍
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GE_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//入力リセット
function afReset() {
	frmKensaku.selTenpo.selectedIndex=0;
	frmKensaku.selWeek.selectedIndex=0;
	frmKensaku.selTimeKbn.selectedIndex=0;
}
//-->
</script>

</head>

<%
'変数宣言
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード
Dim agstrSessionID				'セッションID

Dim agvalTblData()				'検索結果データ
Dim agvalTblCnt					'検索結果データ

Dim agvalBusyoData()			'検索結果データ
Dim agvalBusyoCnt				'検索結果データ

Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim agintIdx					'カウンタ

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
'*  更新履歴　: 2007/12/03 Rev 7.12.3 新規作成 by 安倍
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrSessionID = session.SessionID
	
	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'検索条件の店舗データ取得
	if Not (afGetTenpo()) then
		call asErrorHTML
		exit sub
	end if

	'検索条件の部署データ取得
	if Not (afGetBusyo()) then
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
'*  更新履歴　: 2007/12/03 Rev 7.12.3 新規作成 by 安倍
'************************************************************************

%>

	<!--HTML本文開始-->
	<body>
	<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">

	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr><td>

		<!--検索条件-->
		<table ALIGN="center" WIDTH="350px" BORDER="1" CELLSPACING="1" CELLPADDING="2"
			bordercolor="<% = GE_TABLE_BORDERCOLOR %>"
			bordercolordark="<% = GE_TABLE_BORDERCOLORDARK %>"
			bordercolorlight="<% = GE_TABLE_BORDERCOLORLIGHT %>">
<%	if Session("wk_ComType")="4" then	%>
<%				' 店舗ログイン時 %>
				<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
<%	else	%>
				<tr>
					<td WIDTH="80px" bgcolor="<% = GE_TABLE_TITLE %>" nowrap>
						<font color="white">店舗</font>
					</td>
					<td nowrap HEIGHT="20px" bgcolor="<% = GE_TABLE_FIELD %>" >
						<select name="selTenpo" style="WIDTH:100%" size="1">
							<option value="0">選択なし</option>
<%		for agintIdx = 0 to agvalTblCnt - 1 %>
							<option value="<%=agvalTblData(0,agintIdx)%>"><% = agvalTblData(1,agintIdx) %></option>
<%		next %>
						</select>
					</td>
				</tr>
<%	end if	%>
	</tr>
	<tr>
		<td WIDTH="80px" bgcolor="<% = GE_TABLE_TITLE %>" nowrap>
			<font color="white">部署</font>
		</td>
		<td noWrap HEIGHT="20px" bgcolor="<% = GE_TABLE_FIELD %>">
			<select id="sel1" name="selBusyo" style="width:100%"> 
				<option value="0">選択なし</option>
<%				call csMakeList(agvalBusyoData,0,1,null,false,agvalBusyoCnt) %>
			</select>
		</td>
	</tr>
	</table>
	</td>
	</tr>
	</table>
		<input type="hidden" name="hidPhase" value="0">
	</form>
	</body>

	</html>
<%

End Sub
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
'*  更新履歴　: 2007/12/03 Rev 7.12.3 新規作成 by 安倍
'************************************************************************
dim apstrSql	'SQL文

	afGetTenpo = false
	
	'店舗マスタからデータ取得
	apstrSql = "SELECT 店舗CD, 店舗名称 "
	apstrSql = apstrSql & " FROM M_店舗 "
	apstrSql = apstrSql & " WHERE 企業CD=" & aglngKigyoCd
	apstrSql = apstrSql & " AND 店舗区分=0"
	apstrSql = apstrSql & "ORDER BY 店舗CD"
	
	select case cfMkArraySearchData(apstrSql,agvalTblCnt,agvalTblData,True)
		case SQL_SUCCESS
		case SQL_DATA_NONE
			'検索データ無し
			agintError = 1
			exit function
		case Else
			'エラー
			Call csOutputLogTxt(Err.Number, "afGetTenpo(list.asp):" & Err.Description & ":" & apstrSql, "Error", "gef170")
			agintError = 99
			exit function
	end select

	afGetTenpo = true
End function
%>

<%
function afGetBusyo()
'************************************************************************
'*  関数名　　: function afGetBusyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部署データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/03 Rev 7.12.3 新規作成 by 安倍
'************************************************************************
	dim apstrSql	'SQL文
	afGetBusyo = false

	'部署マスタからデータ取得
	apstrSql = "SELECT 部署CD, 部署名称 "
	apstrSql = apstrSql & " FROM M_部署 "
	apstrSql = apstrSql & " WHERE 企業CD=" & aglngKigyoCd
	apstrSql = apstrSql & " ORDER BY 部署CD" 

	select case cfMkArraySearchData(apstrSql,agvalBusyoCnt,agvalBusyoData,True)
		case SQL_SUCCESS
		case SQL_DATA_NONE
			'検索データ無し
			agintError = 2
			exit function
		case Else
			'エラー
			Call csOutputLogTxt(Err.Number, "afGetBusyo(list.asp):" & Err.Description & ":" & apstrSql, "Error", "gef170")
			agintError = 99
			exit function
	end select

	afGetBusyo = true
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
'*  更新履歴　: 2007/12/03 Rev 7.12.3 新規作成 by 安倍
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
