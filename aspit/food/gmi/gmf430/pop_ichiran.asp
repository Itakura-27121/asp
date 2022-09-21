<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : pop_ichiran.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 使用できない業態・店舗一覧を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/01/11 Rev 11.1.11 新規作成 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=MASTER_STYLESHEET%>">
<title>業態・店舗一覧</title>
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>

<%
'***引継項目***
Dim apstrKigyoCd	'企業CD
Dim apstrShokuCd	'食材CD
Dim apstrSelGyoutai	'業態CD
Dim apstrSelTenpo	'店舗CD
Dim apintShokuKbn	'使用食材設定区分(0:業態 ,1:店舗 ,9:複合)

'***一覧表示項目***
Dim apintGyoutaiCnt	'業態CD数
Dim apstrGyoutai()	'業態CDﾃﾞｰﾀ
Dim apintTenpoCnt	'店舗CD数
Dim apstrTenpo()	'店舗CDﾃﾞｰﾀ

	Call asMain()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/01/11 Rev 11.1.11 新規作成 by 神田
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk() Then Exit Sub

	'引継項目ｾｯﾄ
	apstrKigyoCd	= Cstr(Trim(Request("hidKigyoCd")))		'企業CD
	apstrShokuCd	= Cstr(Trim(Request("hidSyokuzaiCd")))	'食材CD
	apstrSelGyoutai	= Cstr(Trim(Request("hidSelGyotaiCd")))	'業態CD
	apstrSelTenpo	= Cstr(Trim(Request("hidSelTenpoCd")))	'店舗CD
	apintShokuKbn	= Cint(Trim(Request("hidShokuKbn")))	'使用食材設定区分

	'DB接続
	If Not cfConnectDatabase() Then
		Call asErrHTML(SQL_NG)
		Exit Sub	
	End If
	
	'ﾃﾞｰﾀ取得
	If Not afGetData() Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'html表示
	Call asEditHtml()
	
End Sub
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: Function afGetData()
'*  版数　　　: 001
'*  機能概要　: 実績のある業態・店舗を取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2011/01/11 Rev 11.1.11 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xIdx

	afGetData = False

	'◆業態CD一覧を取得◆◆
	If apstrSelGyoutai <> "" Then
		xSql = ""
		xSql = xSql & " SELECT M_業態.業態CD,M_業態.業態名称"
		xSql = xSql & " FROM"
		xSql = xSql & " ("
		xSql = xSql & "  SELECT G_在庫F.企業CD,G_在庫F.企業食材CD,M_店舗.業態CD"
		xSql = xSql & "  FROM G_在庫F"
		xSql = xSql & "  LEFT JOIN M_店舗"
		xSql = xSql & "  ON M_店舗.企業CD = " & apstrKigyoCd
		xSql = xSql & "  AND M_店舗.業態CD IN (" & apstrSelGyoutai & ")"
		xSql = xSql & " UNION"
		xSql = xSql & "  SELECT H_発注F.企業CD,H_発注F.企業食材CD,M_店舗.業態CD"
		xSql = xSql & "  FROM H_発注F"
		xSql = xSql & "  LEFT JOIN M_店舗"
		xSql = xSql & "  ON M_店舗.企業CD = " & apstrKigyoCd
		xSql = xSql & "  AND M_店舗.業態CD IN (" & apstrSelGyoutai & ")"
		xSql = xSql & " UNION"
		xSql = xSql & "  SELECT H_発注予定F.企業CD,H_発注予定F.企業食材CD,M_店舗.業態CD"
		xSql = xSql & "  FROM H_発注予定F"
		xSql = xSql & "  LEFT JOIN M_店舗"
		xSql = xSql & "  ON M_店舗.企業CD = " & apstrKigyoCd
		xSql = xSql & "  AND M_店舗.業態CD IN (" & apstrSelGyoutai & ")"
		xSql = xSql & " UNION"
		xSql = xSql & "  SELECT S_仕入伝票HF.企業CD,S_仕入伝票MF.企業食材CD,M_店舗.業態CD"
		xSql = xSql & "  FROM S_仕入伝票HF"
		xSql = xSql & "  INNER JOIN S_仕入伝票MF"
		xSql = xSql & "  ON S_仕入伝票HF.企業CD = S_仕入伝票MF.企業CD"
		xSql = xSql & "  AND S_仕入伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号"
		xSql = xSql & "  LEFT JOIN M_店舗"
		xSql = xSql & "  ON M_店舗.企業CD = " & apstrKigyoCd
		xSql = xSql & "  AND M_店舗.業態CD IN (" & apstrSelGyoutai & ")"
		xSql = xSql & " ) TBL_実績"
		xSql = xSql & " INNER JOIN M_業態"
		xSql = xSql & " ON M_業態.企業CD = TBL_実績.企業CD"
		xSql = xSql & " AND M_業態.業態CD = TBL_実績.業態CD"
		xSql = xSql & " WHERE TBL_実績.企業CD = " & apstrKigyoCd
		xSql = xSql & " AND TBL_実績.企業食材CD = '" & apstrShokuCd & "'"
		Select Case cfMkArraySearchData(xSql,apintGyoutaiCnt,apstrGyoutai,False)
			Case SQL_NG
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afGetData(pop_ichiran.asp)" & "【SQL】" & xSql, "Error","gmf430")
				Call asErrHTML(SQL_NG)
				Exit Function
			Case SQL_SUCCESS
			
		End Select
	End If


	'◆店舗CD一覧を取得◆◆
	If apstrSelTenpo <> "" Then
		xSql = ""
		xSql = xSql & " SELECT M_店舗.店舗CD,M_店舗.店舗名称"
		xSql = xSql & " FROM"
		xSql = xSql & " ("
		xSql = xSql & "  SELECT G_在庫F.企業CD,G_在庫F.企業食材CD,G_在庫F.店舗CD"
		xSql = xSql & "  FROM G_在庫F"
		xSql = xSql & " UNION"
		xSql = xSql & "  SELECT H_発注F.企業CD,H_発注F.企業食材CD,H_発注F.店舗CD"
		xSql = xSql & "  FROM H_発注F"
		xSql = xSql & " UNION"
		xSql = xSql & "  SELECT H_発注予定F.企業CD,H_発注予定F.企業食材CD,H_発注予定F.店舗CD"
		xSql = xSql & "  FROM H_発注予定F"
		xSql = xSql & " UNION"
		xSql = xSql & "  SELECT S_仕入伝票HF.企業CD,S_仕入伝票MF.企業食材CD,S_仕入伝票HF.店舗CD"
		xSql = xSql & "  FROM S_仕入伝票HF"
		xSql = xSql & "  INNER JOIN S_仕入伝票MF"
		xSql = xSql & "  ON S_仕入伝票HF.企業CD = S_仕入伝票MF.企業CD"
		xSql = xSql & "  AND S_仕入伝票HF.企業伝票番号 = S_仕入伝票MF.企業伝票番号"
		xSql = xSql & " ) TBL_実績"
		xSql = xSql & " INNER JOIN M_店舗"
		xSql = xSql & " ON M_店舗.企業CD = TBL_実績.企業CD"
		xSql = xSql & " AND M_店舗.店舗CD = TBL_実績.店舗CD"
		xSql = xSql & " WHERE TBL_実績.企業CD = " & apstrKigyoCd
		xSql = xSql & " AND TBL_実績.企業食材CD = '" & apstrShokuCd & "'"
		xSql = xSql & " AND TBL_実績.店舗CD IN (" & apstrSelTenpo & ")"
		Select Case cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpo,False)
			Case SQL_NG
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "afGetData(pop_ichiran.asp)" & "【SQL】" & xSql, "Error","gmf430")
				Call asErrHTML(SQL_NG)
				Exit Function
			Case SQL_SUCCESS
			
		End Select
	End If
	
	If apintGyoutaiCnt = 0 And apintTenpoCnt = 0 Then
	'業態・店舗どちらも実績が存在しない場合
		Call asErrHTML(SQL_DATA_NONE)
		Exit Function
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
	afGetData = True
	
End Function
%>

<%
Sub asEditHtml()
'************************************************************************
'*  関数名　　: Sub asEditHtml()
'*  版数　　　: 001
'*  機能概要　: html表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/01/11 Rev 11.1.11 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xMsg
	
	'**表示ﾒｯｾｰｼﾞのｾｯﾄ***
	If apintGyoutaiCnt > 0 And apintTenpoCnt > 0 Then
		'業態・店舗が存在
		xMsg = "業態・店舗一覧"
	ElseIf apintGyoutaiCnt > 0 Then
		'業態のみ存在
		xMsg = "業態一覧"
	ElseIf apintTenpoCnt > 0 Then
		'店舗のみ存在
		xMsg = "店舗一覧"
	End If
%>

<body scroll="auto">
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr><td valign="top">
	<table border="0" cellspacing="0" cellpadding="0" align="center" width="100%">
	<tr align="center">
		<td nowrap align="left">
			<font color="red"><strong>発注データ有り:<%=xMsg%></strong></font>
		</td>
		<td nowrap align="right">
			<input type="button" name="btnSousin" value="閉じる" style="width:50px"onclick="window.close();">
		</td>
	</tr>
	<tr>
		<td nowrap align="center" colspan="2">
		<table border="1" cellspacing="1" align=center width="100%" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>"
		  bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
<!--業態-->
<%If apintGyoutaiCnt > 0 Then%>
		<tr>
		    <td nowrap height="26px" align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">業態名</font>
			</td>
		</tr>
	<%For xIdx = 0 To Ubound(apstrGyoutai,2)%>
		<tr>
		    <td nowrap height="26px" align="left" bgcolor="<%=MASTER_TABLE_FIELD%>">
				<%=apstrGyoutai(1,xIdx)%>&nbsp;
			</td>
		</tr>
	<%Next%>
<%End If%>

<!--店舗-->
<%If apintTenpoCnt > 0 Then%>
		<tr>
		    <td nowrap height="26px" align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">店舗名</font>
			</td>
		</tr>
	<%For xIdx = 0 To Ubound(apstrTenpo,2)%>
		<tr>
		    <td nowrap height="26px" align="left" bgcolor="<%=MASTER_TABLE_FIELD%>">
				<%=apstrTenpo(1,xIdx)%>&nbsp;
			</td>
		</tr>
	<%Next%>
<%End If%>
		</table>
		</td>
	</tr>
	</table>
</td></tr>
</table>
</body>
</html>
<%
End Sub
%>

<%
Sub asErrHTML(ByVal vErrCd)
'************************************************************************
'*  関数名　　: asErrHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰ時html作成
'*  引数　　　: vErrCd:ｴﾗｰｺｰﾄﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/01/11 Rev 11.1.11 新規作成 by 神田
'************************************************************************
Dim xErrMsg	'ｴﾗｰﾒｯｾｰｼﾞ
			
	Select Case clng(vErrCd)
		Case SQL_DATA_NONE
			xErrMsg = "変更した業態・店舗の中に、実績データは存在しません。"
		Case SQL_NG
			xErrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
			
		Case DATA_DELETE

		Case SQL_SUCCESS

	End Select
%>
<body>
	<form action="Javascript:window.close();" method="POST" name="frmClose" target="_parent" onsubmit="return false">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%">
	<tr align="center">
		<td nowrap align="center">
			<!--ｴﾗｰﾒｯｾｰｼﾞ-->
			<center><font color="red"><strong><%=xErrMsg%></strong></font></center>
			<br>
			<!--閉じるボタン-->
			<input type="button" name="btnSousin" value="閉じる" style="width:50px"onclick="window.close();">
		</td>
	</tr>
	</table>
	</form>
</body>
</html>
<%
End sub
%>