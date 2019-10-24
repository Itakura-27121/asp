<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : imgdisplay.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 画像ファイル表示
'*  備考　　　　　:
'*  更新履歴	  : 2009/08/31 Rev 9.8.31 新規作成 by 鈴木
'*  更新履歴　　　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="vbscript.asp"-->
<%
	'■ 変数宣言
	Dim apstrSysDate	'ワーク操作用作成日時
	Dim apstrToukouCd	'投稿番号
	Dim apintSeqNo		'連番
	Dim apstrtProcid	'PGIDを設定
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<TITLE>添付画像</TITLE>
<SCRIPT Language="JavaScript">
<!--
history.forward();
-->
</SCRIPT>
</HEAD>
<BODY>
</BODY>
</HTML>
<%
	'メイン処理
	Call asMain()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする by 鈴木
'*  更新履歴　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
	Dim xSql
	Dim objRs
	
	'引継値の取得
	apstrSysDate  = Request("hidSysDate")
	apstrToukouCd = Request("hidToukouCd")
	apintSeqNo    = CInt(Request("hidSeqNo"))
	apstrtProcid  = Request("hidProcid")			'PGIDを取得
	
On Error Resume Next

	Response.Expires = 0
	Response.Buffer = True
	Response.Clear
	
	'拡張子でContentType判定
	Response.ContentType = "image/gif"
	
	'DB接続
	If Not cfConnectDatabase Then
		Call asOutputDBConnectErrLogBBS("imgdisplay.asp", "asMain", apstrtProcid)
		Exit Sub
	End If
	
	If Trim(CStr(Request("hidFlgOldData"))) <> "1" Then
		'新ﾌｧｲﾙの場合
				
		'SQL文作成
		xSql = ""
		Select Case True
			Case apstrSysDate <> ""
				xSql = xSql & "SELECT ﾌｧｲﾙ"
				xSql = xSql & "  FROM WM_ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
				xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
				xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
			Case apintSeqNo = 0
				xSql = xSql & "SELECT 添付ﾌｧｲﾙ AS ﾌｧｲﾙ"
				xSql = xSql & "  FROM MP_掲示板新規"
				xSql = xSql & " WHERE 投稿番号 = '" & apstrToukouCd & "'"
			Case Else
				xSql = xSql & "SELECT 添付ﾌｧｲﾙ AS ﾌｧｲﾙ"
				xSql = xSql & "  FROM MP_掲示板回答"
				xSql = xSql & " WHERE 投稿番号 = '" & apstrToukouCd & "'"
				xSql = xSql & "   AND 連番     =  " & apintSeqNo
		End Select
		
		'SQL実行
		Set objRs = objConn.Execute(xSql)
		
		Response.BinaryWrite objRs("ﾌｧｲﾙ")
		
		Set objRs = Nothing
		
	Else
		'旧ﾌｧｲﾙの場合
		Dim apintTempCnt
		Dim aparrTempTbl()
		Dim xobjBASP
		Dim xBuffer
		
		'SQL文作成
		xSql = ""
		xSql = xSql & "SELECT ﾌｧｲﾙ名1"
		xSql = xSql & "  FROM MP_掲示板新規"
		xSql = xSql & " WHERE 投稿番号 = '" & apstrToukouCd & "'"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, apintTempCnt, aparrTempTbl, False)
			Case SQL_NG, SQL_DATA_NONE
				'エラー
				Call csOutputLogTxt(Err.number, "asMain(imgdisplay.asp):" & Err.Description & "【SQL】" & xSql, "Error", "bbs")
				Exit Sub
		End Select
		
		'BASPｵﾌﾞｼﾞｪｸﾄ作成
		Set xobjBASP = Server.CreateObject("BASP21")
		
		'ﾌｧｲﾙのﾊﾞｲﾅﾘﾃﾞｰﾀ読み込み・書込み
		xBuffer = xobjBASP.BinaryRead(BBS_FILE_DIR & aparrTempTbl(0,0))
		Response.BinaryWrite xBuffer
		
		Set xobjBASP = Nothing
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub
%>