<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="vbscript.asp"-->
<!--#INCLUDE FILE="defaultConnection.asp"-->
<%
'************************************************************************
'*  ファイル名　  : fileUpload.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ファイルアップロード処理
'*  備考　　　　　:
'*  更新履歴	  : 2009/08/31 Rev 9.8.31 新規作成 by 鈴木
'*  更新履歴    : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'*  更新履歴　　　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'*  更新履歴　    : Rev 15.2.16 ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞｻｰﾊﾞ対応 by 樋野
'************************************************************************
%>
<%
	'■ 変数宣言
	Dim apstrSysDate	'ワーク操作用作成日時
	Dim apblnDelFlg		'削除モードフラグ
	Dim apstrFileNm		'ファイル名
	Dim apintSuccess	'処理成功フラグ
	Dim apintMode		'モード変数
						'  1:投稿入力画面
						'  2:回答入力画面
	Dim apstrtProcid	'PGIDを設定			
	Dim apstrtSessionId			'SessionIdを設定
	Dim apstrtDispFlg			'表示設定			
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<META http-equiv="Pragma" content="no-cache"> 
<META http-equiv="Cache-Control" content="no-cache"> 
<META http-equiv="Expires" content="0"> 
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<SCRIPT Language="JavaScript">
<!--
// ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
    history.forward();

    // ファイル選択時処理
    function afFileSelect() {
        document.frmFileUpload.submit();
    }
    
-->
</SCRIPT>
</HEAD>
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
	
	'引継ぎ値取得
	apstrSysDate = Request("hidSysDate")
	apblnDelFlg  = (Request("hidDelFlg") <> "")
	apstrFileNm  = Request("hidFileName")
	apintMode    = CInt(Request("hidMode"))
	apstrtProcid = Request("hidProcid")			'PGIDを取得
	apstrtSessionId	 = Request("hidSessionID")		'SessionIDを取得
	'DB接続
	If Not cfConnectDatabase Then
		Call asOutputDBConnectErrLogBBS("fileupload.asp", "asMain", apstrtProcid)
		Exit Sub
	End If
	
	'ワークファイル操作処理
	apintSuccess = 0
	If apblnDelFlg Then
		'削除モードの場合
		If afDeleteFile() = True Then
			'処理成功
			apintSuccess = 1
		End If
	Else
		'登録モードの場合
		If afInsertFile() = True Then
			'処理成功
			apintSuccess = 1
		End If
	End If
	
	'DB接続解除
	Call cfCloseDatabase

	'画面遷移
	If apblnDelFlg  Then
		'削除モードの場合
		Response.Redirect("file.asp?hidSysDate=" & apstrSysDate & "&hidMode=" & apintMode & "&hidSessionID=" & apstrtSessionId)
	Else
	    If apstrtDispFlg = "1" Then
		    Response.Redirect("file.asp?hidSysDate=" & apstrSysDate & "&hidMode=" & apintMode & "&hidSessionID=" & apstrtSessionId)
	    Else
		    '登録モードの場合
		    Call asMakeHTML()
		End If
	End If
	
End Sub
%>

<%
Function afInsertFile()
'************************************************************************
'*  関数名　　: afInsertFile() 
'*  機能概要　: ファイルをワークに登録
'*  引数　　　: なし
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xobjBASP		'BASPオブジェクト
	Dim xobjDB			'DBオブジェクト
	Dim xobjFSO			'FileSystemObject
	Dim xvarData		'クライアントからPOSTされたデータ
	Dim xvarFileData	'バイナリデータ
	Dim xstrFilePath	'ファイル名
	Dim xstrSysDate		'WKの作成日時
	Dim xSql			'SQL文

On Error Resume Next
	
	afInsertFile = False
	
	apstrtDispFlg = 0

	'クライアントから送信されたファイルのデータを取得
	xvarData = Request.BinaryRead(Request.TotalBytes)
	
	'BASPを利用してファイルのバイナリデータ、ファイルパス、WKの作成日時を取得
	Set xobjBASP = Server.CreateObject("BASP21")
	xvarFileData = xobjBASP.FormBinary(xvarData,"fileInput")
	xstrFilePath = xobjBASP.FormFileName(xvarData,"fileInput")
	xstrSysDate  = xobjBASP.Form(xvarData,"hidSysDate")
	
	'取得したファイルパスからファイル名を切り出し
	Set xobjFSO = CreateObject("Scripting.FileSystemObject")
	apstrFileNm = xobjFSO.GetFileName(xstrFilePath)
	
	'DBオブジェクト取得
	Set xobjDB = Server.CreateObject ("ADODB.command")
	xobjDB.Activeconnection = objConn

	'ワーク内のデータを削除
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM WM_ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
	xSql = xSql & " WHERE SESSIONID = ?"
	xSql = xSql & "   AND 作成日時 = ?"
	'SQL実行
	xobjDB.CommandText = xSql
	xobjDB.Parameters(0).value = apstrtSessionId 
	xobjDB.Parameters(1).value = xstrSysDate
	xobjDB.execute
	If Err <> 0 Then
		'**** ERROR ****
		Call csOutputLogTxt(Err.number, "afInsertFile(fileUpload.asp):" & Err.Description & "【SQL】" & xSql, "Error", "bbs")
		Exit Function
    End If

	'添付ファイルが存在する場合、ワークに登録処理を実行
	If Len(xvarFileData) <> 0 And xstrFilePath <> "" Then
		xSql = ""
		xSql = xSql & "INSERT INTO WM_ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ ("
		xSql = xSql & "       SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , ﾌｧｲﾙ名"
		xSql = xSql & "     , ﾌｧｲﾙ"
		xSql = xSql & ") VALUES (?,?,?,?)"
		'SQL実行
		xobjDB.CommandText = xSql
		xobjDB.Parameters(0).value = apstrtSessionId 
		xobjDB.Parameters(1).value = xstrSysDate
		xobjDB.parameters(2).value = apstrFileNm
		xobjDB.Parameters(3).value = xvarFileData
		xobjDB.execute
		If Err <> 0 Then
			'**** ERROR ****
			Call csOutputLogTxt(Err.number, "afInsertFile(fileUpload.asp):" & Err.Description & "【SQL】" & xSql, "Error", "bbs")
			Exit Function
		End If
		apstrtDispFlg = 1
	End If

	'オブジェクト解放
    Set xobjBASP = Nothing
    Set xobjFSO = Nothing
    Set xobjDB = Nothing
    
	'正常   終了
	afInsertFile = True
End Function
%>

<%
Function afDeleteFile()
'************************************************************************
'*  関数名　　: afDeleteFile() 
'*  機能概要　: ワークからファイルを削除
'*  引数　　　: なし
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	Dim xFileNm
	
	afDeleteFile = False

    xFileNm = Replace(apstrFileNm,"'","''")
	
	'SQL作成
	xSql = ""
	xSql = xSql & "DELETE"
	xSql = xSql & "  FROM WM_ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
	xSql = xSql & " WHERE SESSIONID = '" & apstrtSessionId & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "   AND ﾌｧｲﾙ名    = '" & xFileNm & "'"
	'SQL実行

	If Not cfExecSql(xSql) Then
		'処理エラー
		Call csOutputLogTxt(Err.number, "afDeleteFile(fileupload.asp):" & Err.Description & "【SQL】" & xSql, "Error", "bbs")
		Exit Function
	End If
    
	'正常終了
	afDeleteFile = True
End Function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: asMakeHTML() 
'*  機能概要　: 元画面へ処理を戻すHTML作成
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする by 鈴木
'************************************************************************
Dim xStyle

	'Androidの場合、input type="file"の文字が切れるバグ対応
	xStyle = ""
	
	If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
		xStyle = "width:300px;"
	End If	
%>
<%If apintMode = 1 Then%>
    <%If apstrFileNm = ""  Then%>
        <%'登録用フォーム%>
        <FORM action ="fileUpload.asp?hidMode=<%= apintMode%>&hidProcid=<%= apstrtProcid%>&hidSessionID=<%= apstrtSessionID%>&hidSysDate=<%= apstrSysDate%>" method="post" enctype="multipart/form-data" name="frmFileUpload">
	        <INPUT type="file"   name="fileInput" id="inputFile"  size="60" style="<%=xStyle%>" onchange="afFileSelect();">
	        <INPUT type="hidden" name="hidSysDate" value="<%= apstrSysDate%>">
	        <INPUT type="hidden" name="hidProcid"           value="<%= apstrtProcid%>">
	        <INPUT type="hidden" name="hidSessionID"           value="<%= apstrtSessionID%>">
        </FORM>
    <%Else%>
        <%'削除用フォーム%>
        <FORM action ="fileUpload.asp?hidMode=<%= apintMode%>&hidProcid=<%= apstrtProcid%>&hidSessionID=<%= apstrtSessionID%>&hidSysDate=<%= apstrSysDate%>&hidDelFlg=1" method="post" name="frmFileDelete">
	        <%= apstrFileNm%>
	        <INPUT type="submit" name="btnSubmit" style="width:50px;height:20px" value="削除">
	        <INPUT type="hidden" name="hidSysDate"  value="<%= apstrSysDate%>">
	        <INPUT type="hidden" name="hidFileName" value="<%= apstrFileNm%>">
	        <INPUT type="hidden" name="hidMode"     value="<%= apintMode%>">
	        <INPUT type="hidden" name="hidDelFlg"   value="1">
	        <INPUT type="hidden" name="hidProcid"           value="<%= apstrtProcid%>">
	        <INPUT type="hidden" name="hidSessionID"           value="<%= apstrtSessionID%>">
        </FORM>
    <%End If%>
<%Else%>
    <%If apstrFileNm = ""  Then%>
        <%'登録用フォーム%>
        <FORM action ="fileUpload.asp?hidMode=<%= apintMode%>&hidProcid=<%= apstrtProcid%>&hidSessionID=<%= apstrtSessionID%>&hidSysDate=<%= apstrSysDate%>" method="post" enctype="multipart/form-data" name="frmFileUpload">
	        <INPUT type="file"   name="fileInput" id="File1"  size="60" style="<%=xStyle%>" onchange="afFileSelect();">
	        <INPUT type="hidden" name="hidSysDate" value="<%= apstrSysDate%>">
	        <INPUT type="hidden" name="hidProcid"           value="<%= apstrtProcid%>">
	        <INPUT type="hidden" name="hidSessionID"           value="<%= apstrtSessionID%>">
        </FORM>
    <%Else%>
        <%'削除用フォーム%>
        <FORM action ="fileUpload.asp?hidMode=<%= apintMode%>&hidProcid=<%= apstrtProcid%>&hidSessionID=<%= apstrtSessionID%>&hidSysDate=<%= apstrSysDate%>&hidDelFlg=1" method="post" name="frmFileDelete">
	        <%= apstrFileNm%>
	        <INPUT type="submit" name="btnSubmit" style="width:50px;height:20px" value="削除">
	        <INPUT type="hidden" name="hidSysDate"  value="<%= apstrSysDate%>">
	        <INPUT type="hidden" name="hidFileName" value="<%= apstrFileNm%>">
	        <INPUT type="hidden" name="hidMode"     value="<%= apintMode%>">
	        <INPUT type="hidden" name="hidDelFlg"   value="1">
	        <INPUT type="hidden" name="hidProcid"           value="<%= apstrtProcid%>">
	        <INPUT type="hidden" name="hidSessionID"           value="<%= apstrtSessionID%>">
        </FORM>
    <%End If%>
<%End If%>
</BODY>
</HTML>
<%
End Sub
%>
