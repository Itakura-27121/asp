<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 会員情報検索画面を表示
'*  備考　　　　　: 
'*  更新履歴　　  : 2009/09/11 Rev 9.9.11 新規作成  by 清家
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
</head>
<%
Dim xSQL				'SQL分
Dim strCnt				'抽出用
Dim strResult()			'SQL実行結果
Dim Userflg				'ユーザ区分(0:ユーザ　1:管理者)
	'メイン処理
	call asMain()

    'データベース接続解除
	call cfCloseDatabase
Sub asMain()
	'データベース接続
	if not cfConnectDatabase then
		call csOutputLogTxt(err.number, "asMain(kensaku.asp):データベース接続エラー " &  err.Description, "Error","FAQ")
		call asErrorHTML(99)
		exit sub
	end if
    '権限チェック
	xSQL =			" select	ユーザID	from M_ユーザ"
	xSQL = xSQL &	" Where		企業CD = "	 & (Session("ComCD"))
	xSQL = xSQL &	" and		ユーザID = '" & Session("LogonID") & "'"
	xSQL = xSQL &	" and		利用者区分 = "	& 1
	Select Case cfMkArraySearchData(xSQL, strCnt, strResult, False)
		'☆エラー
		Case SQL_NG			
			Call csOutputLogTxt(Err.Number, "asMain(kensaku.asp):" & Err.Description & "【SQL】" & xSQL, "Error","FAQ")
			Call cfCloseDatabase
		    Exit Sub
		'☆取得成功(管理者)
		Case SQL_SUCCESS	
			Userflg = 1
		'☆取得データなし(ユーザ)	
		Case SQL_DATA_NONE	
			Userflg = 0
	End Select
	'検索部のHTML作成
	call asHTML
End Sub
%>

<%
Sub asHTML
'************************************************************************
'*  関数名　　: asHTML
'*  版数　　　: 001
'*  機能概要　: 検索画面表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/09/08 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xIdx
%>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<%if Userflg = 1 then%>
<body style="margin:0px;">
<%else%>
<body style="margin:0px;" >
<%end if%>
<table cellspacing="0" cellpadding="0" border="0" width="750">
	<tr>
		<td>
			<img Src="../Image/header/よくある質問.gif" WIDTH="776" HEIGHT="55">
		</td>
	</tr>
	<tr>
		<td>
			<table width="776" border="0" cellspacing="0" cellpadding="0"> 
				<tr>
					<form action="../portal/default.asp" method="post" name="frmDefault" target="_parent">
						<td width="15%">&nbsp;
							<input type="image" src="../Image/button/top-go.gif" alt="TOPへ戻る" WIDTH="85" id=image1 name=image1>
						</td>
					</form>
					<td width="70%">
						&nbsp;
					</td>
					<form action="kensaku_Top.asp" method="post" name="frmDefault" target="_parent">
						<td width="15%">&nbsp;
						<input type="hidden" name="hidUserflg" value="<%=Userflg%>">
							<input type="image" src="../Image/button/next.gif" alt="詳細検索を行う" WIDTH="85" id=image1 name=image1>
						</td>
					</form>
				</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td>
			<table width="750" border="0" cellspacing="0" cellpadding="0"> 
				<th height="100" valingn="middle">
					<td width="100%" align="center">
						<font style="font-size : 30" color="orange"><strong>■　よくある質問　■</strong></font>
					</td>
				</th>
			</table>
		</td>
	</tr>
</table>
</body>
</html>
<%
End Sub
%>