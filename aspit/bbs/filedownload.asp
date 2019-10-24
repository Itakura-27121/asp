<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common_t/include.asp"-->
<!--#INCLUDE FILE="vbscript.asp"-->
<%
'************************************************************************
'*  ファイル名　  : filedownload.asp
'*  版数　　　　　: 001
'*  機能概要　　　: インラインフレーム用ファイルダウンロードページ
'*  備考　　　　　:
'*  更新履歴	  : 2009/08/31 Rev 9.8.31 新規作成 by 鈴木
'*  更新履歴      : 2011/01/26 Rev 11.1.26 iPad/iPhone対応を追加  by 神田
'*  更新履歴      : Rev 11.8.9 Android端末対応(Includeするﾌｧｲﾙをcommon_t以下に変更) by 神田
'*  更新履歴　　　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'*  更新履歴　    : Rev 15.2.16 ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ不具合対応 by 樋野
'************************************************************************
%>
<%
	'■ 変数宣言
	Dim apstrSysDate	'ワーク作成日時
	Dim apstrToukouCd	'投稿番号
	Dim apintSeqNo		'連番
	Dim apblnDownload	'ダウンロード処理フラグ
	Dim apstrBgColor	'背景色
	
	'添付ファイル情報
	Dim apstrFileName	'ファイル名
	Dim apstrOldFileName 'ファイル名(実体)
	Dim apblnOldData	'旧データフラグ
	Dim apblnImage		'画像ファイルフラグ
	Dim apblnPdf		'PDFファイルフラグ
	Dim apstrtProcid	'PGIDを設定
	Dim apstrtSessionId	'SessionIdを設定
	
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<META http-equiv="Pragma" content="no-cache"> 
<META http-equiv="Cache-Control" content="no-cache"> 
<META http-equiv="Expires" content="0"> 
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<TITLE>ファイルダウンロード</TITLE>
<SCRIPT Language="JavaScript">
<!--
// ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
history.forward();

var subWin;
// ダウンロードリンク押下時処理
function afOnClickDownload(vFlgImg, vFlgPdf)
{
	<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	//ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末は全ﾌｧｲﾙをﾎﾟｯﾌﾟｱｯﾌﾟ表示
		asWindowChk();	
		var option
		option = 'width=850,status=0,resizable=1';
		option = option + ',toolbar=0,scrollbars=1';
		option = option + ',location=0,menubar=0,directories=0';

		subWin = window.open('','subWin',option);
		frmFileDownload.target="subWin"
		// 画像表示の場合、別ASPにて表示
		if (vFlgImg == '1') {
			frmFileDownload.action = 'imgdisplay.asp'
		}

		frmFileDownload.submit();

	<%Else%>
		if ((vFlgImg == '1') || (vFlgPdf == '1')) {
			// ファイル内容をポップアップ表示
			asWindowChk();	
			var option
			option = 'width=850,status=0,resizable=1';
			option = option + ',toolbar=0,scrollbars=1';
			option = option + ',location=0,menubar=0,directories=0';

			subWin = window.open('','subWin',option);
			frmFileDownload.target="subWin"
			// 画像表示の場合、別ASPにて表示
			if (vFlgImg == '1') {
				frmFileDownload.action = 'imgdisplay.asp'
			}
			
		} else {
			//画像以外ダウンロード
			frmFileDownload.target="_self"
		}
		frmFileDownload.submit();

	<%End If%>

}

// サブウィンドを閉じる
function asWindowChk(){
	if (subWin!=null) {
		if (!subWin.closed) {
			subWin.close();
		}
		subWin = null;
	}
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
	apblnDownload    = (CStr(Request("hidFlgDownload")) = "1")
	apblnOldData     = (CStr(Request("hidFlgOldData")) = "1")
	apblnImage       = (CStr(Request("hidFlgImage")) = "1")
	apblnPdf         = (CStr(Request("hidFlgPdf")) = "1")
	apstrFileName    = Request("hidFileName")
	apstrOldFileName = Request("hidOldFileName")
	apstrSysDate     = Request("hidSysDate")
	apstrToukouCd    = Request("hidToukouCd")
	apintSeqNo       = CInt(Request("hidSeqNo"))
	apstrBgColor     = Request("hidBgColor")
	apstrtProcid	 = Request("hidProcid")			'PGIDを取得
	apstrtSessionId	 = Request("hidSessionID")		'SessionIDを取得
	
	'DB接続
	If Not cfConnectDatabase Then
		Call asOutputDBConnectErrLogBBS("filedownload.asp", "asMain", apstrtProcid)
		Call asErrorHTML()
		Exit Sub
	End If
	
	'処理モード別
	If Not apblnDownload Then
		'添付ファイル情報取得
		If Not afGetFileInfo() Then
			'DB接続解除
			Call cfCloseDatabase
			'メッセージ表示
			Call asErrorHTML()
			Exit Sub
		End If
	Else
		'ダウンロード処理実行
		If apblnOldData Then
			'旧ファイルの場合
			Call asDownloadOld()
		Else
			'新ﾌｧｲﾙの場合
			Select Case True
				Case apblnImage
					'画像ファイルの場合
					Call asDispImageHTML()
				Case apblnPdf
					'PDFﾌｧｲﾙの場合
					Call asDisplayPdf()
				Case Else
					'その他のファイルの場合
					Call asDownload()
			End Select
		End If
	End If
	
	'ダウンロード用リンクを表示
	Call asMakeHTML()
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub
%>

<%
Function afGetFileInfo()
'************************************************************************
'*  関数名　　: Function afGetFileInfo() 
'*  版数　　　: 001
'*  機能概要　: ファイル情報取得処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False失敗
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xstrExtention
	Dim xintTempCnt
	Dim xarrTempData()
	
	afGetFileInfo = False
	
	'SQL文作成
	xSql = ""
	Select Case True
		Case apstrSysDate <> ""
			xSql = xSql & "SELECT ﾌｧｲﾙ名"
			xSql = xSql & "     , 1 AS 添付ﾌﾗｸﾞ"
			xSql = xSql & "     , '' AS 旧ﾌｧｲﾙ名"
			xSql = xSql & "  FROM WM_ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
			xSql = xSql & " WHERE SESSIONID = '" & apstrtSessionId & "'"
			xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
		Case apintSeqNo = 0
			xSql = xSql & "SELECT ﾌｧｲﾙ名1K"
			xSql = xSql & "     , 添付ﾌﾗｸﾞ"
			xSql = xSql & "     , ﾌｧｲﾙ名1"
			xSql = xSql & "  FROM MP_掲示板新規"
			xSql = xSql & " WHERE 投稿番号 = '" & apstrToukouCd & "'"
		Case Else
			xSql = xSql & "SELECT ﾌｧｲﾙ名"
			xSql = xSql & "     , 添付ﾌﾗｸﾞ"
			xSql = xSql & "     , '' AS 旧ﾌｧｲﾙ名"
			xSql = xSql & "  FROM MP_掲示板回答"
			xSql = xSql & " WHERE 投稿番号 = '" & apstrToukouCd & "'"
			xSql = xSql & "   AND 連番     =  " & apintSeqNo
	End Select
	'SQL文実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempData, False)
		Case SQL_NG
			'エラー
			Call csOutputLogTxt(Err.number, "afGetTenpuFileName(file.asp):" & Err.Description & "【SQL】" & xSql, "Error", "bbs")
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			Call csOutputLogTxt(Err.number, "afGetTenpuFileName(file.asp):他ユーザーにより削除されています【SQL】" & xSql, "Error", "bbs")
			Exit Function
	End Select
	
	'ﾌｧｲﾙ情報設定
	apstrFileName    = xarrTempData(0, 0)
	apblnOldData     = (xarrTempData(1, 0) = "2")
	apstrOldFileName = xarrTempData(2, 0)
	xstrExtention    = UCase(Split(apstrFileName,".")(UBound(Split(apstrFileName,"."))))
	For xIdx = 0 To Ubound(agarrPouUpFileExtentionsImage)
		If (xstrExtention = agarrPouUpFileExtentionsImage(xIdx)) Then
			apblnImage = True
			Exit For
		End If
	Next
	For xIdx = 0 To Ubound(agarrPouUpFileExtentionsPdf)
		If (xstrExtention = agarrPouUpFileExtentionsPdf(xIdx)) Then
			apblnPdf = True
			Exit For
		End If
	Next
	
	'正常終了
	afGetFileInfo = True
End Function
%>

<%
Sub asDispImageHTML()
'************************************************************************
'*  関数名　　: Sub asDispImageHTML() 
'*  版数　　　: 001
'*  機能概要　: 画像表示HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする by 鈴木
'*  更新履歴　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
%>
<IMG SRC="imgdisplay.asp?hidSysDate=<%= apstrSysDate%>&hidToukouCd=<%= apstrToukouCd%>&hidSeqNo=<%= apintSeqNo%>&hidProcid=<%= apstrtProcid%>">
<%
End Sub
%>

<%
sub asDisplayPdf()
'************************************************************************
'*  関数名　　: asDisplayPdf() 
'*  機能概要　: PDF表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
	Dim xSql
	Dim xobjRs
	
On Error Resume Next

	Response.Expires = 0
	Response.Buffer = TRUE
	Response.Clear
	
	Response.ContentType = "Application/pdf"
	
	'SQL文作成
	Select Case True
		Case apstrSysDate <> ""
			xSql = xSql & "SELECT ﾌｧｲﾙ"
			xSql = xSql & "  FROM WM_ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
			xSql = xSql & " WHERE SESSIONID = '" & apstrtSessionId & "'"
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
	Set xobjRs = objConn.Execute(xSql)

	Response.BinaryWrite xobjRs("ﾌｧｲﾙ")	
	
End Sub
%>

<%
Sub asDownload()
'************************************************************************
'*  関数名　　: asDownload() 
'*  機能概要　: ダウンロード
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
	Dim xBuffer
	Dim xSql
	Dim xobjBASP
	Dim xobjRs
	
On Error Resume Next

	'SQL文作成
	Select Case True
		Case apstrSysDate <> ""
			xSql = xSql & "SELECT ﾌｧｲﾙ"
			xSql = xSql & "  FROM WM_ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
			xSql = xSql & " WHERE SESSIONID = '" & apstrtSessionId & "'"
			xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
		Case apintSeqNo = 0
			xSql = xSql & "SELECT 添付ﾌｧｲﾙ      AS ﾌｧｲﾙ"
			xSql = xSql & "  FROM MP_掲示板新規"
			xSql = xSql & " WHERE 投稿番号 = '" & apstrToukouCd & "'"
		Case Else
			xSql = xSql & "SELECT 添付ﾌｧｲﾙ AS ﾌｧｲﾙ"
			xSql = xSql & "  FROM MP_掲示板回答"
			xSql = xSql & " WHERE 投稿番号 = '" & apstrToukouCd & "'"
			xSql = xSql & "   AND 連番     =  " & apintSeqNo
	End Select
	'SQL実行
	Set xobjRs = objConn.Execute(xSql)

	Response.Expires = 0
	Response.Buffer = True
	Response.Clear

	Set xobjBASP = Server.CreateObject("BASP21")
	Response.ContentType = "application/octet-stream;name=" & apstrFileName
	Response.AddHeader "Content-Disposition","attachment;filename=" & apstrFileName
	Response.AddHeader "Content-Length", Ubound(xobjRs("ﾌｧｲﾙ"))+1
	Response.BinaryWrite xobjRs("ﾌｧｲﾙ")	
	Response.Flush
	Response.End
	
	Set xobjBASP = Nothing
	Set xobjRs   = Nothing

end sub
%>

<%
Sub asDownloadOld()
'************************************************************************
'*  関数名　　: asDownloadOld() 
'*  機能概要　: ダウンロード
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/09/10 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
	Dim xobjBASP
	Dim xBuffer

	Response.Expires = 0
	Response.Buffer = TRUE
	Response.Clear

	Set xobjBASP = Server.CreateObject("BASP21")
	xBuffer = xobjBASP.BinaryRead(BBS_FILE_DIR & apstrOldFileName)

	Response.ContentType = "application/octet-stream;name=" & apstrFileName
	Response.AddHeader "Content-Disposition","attachment;filename=" & apstrFileName
	Response.BinaryWrite xBuffer
	
	Response.Flush
	Response.End
	
	Set xobjBASP = Nothing
	
End Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML作成処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする by 鈴木
'*  更新履歴　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
%>
<%If apstrBgColor = "" Then%>
<BODY>
<%Else%>
<BODY style="background-color:<%= apstrBgColor%>;">
<%End If%>
<FORM action ="filedownload.asp?hidSessionID=<%= apstrtSessionID%>&hidSysDate=<%= apstrSysDate%>" method="post" name="frmFileDownload">
	<A href="javascript:afOnClickDownload('<%If apblnImage Then Response.Write("1") End If%>','<%If apblnPdf Then Response.Write("1") End If%>');">
		<%= apstrFileName%>
	</A>
	<INPUT type="hidden" name="hidFlgDownload" value="1">
	<INPUT type="hidden" name="hidFlgOldData"  value="<%If apblnOldData Then Response.Write("1") End If%>">
	<INPUT type="hidden" name="hidFlgImage"    value="<%If apblnImage Then Response.Write("1") End If%>">
	<INPUT type="hidden" name="hidFlgPdf"      value="<%If apblnPdf Then Response.Write("1") End If%>">
	<INPUT type="hidden" name="hidFileName"    value="<%= apstrFileName%>">
	<INPUT type="hidden" name="hidOldFileName" value="<%= apstrOldFileName%>">
	<INPUT type="hidden" name="hidSysDate"     value="<%= apstrSysDate%>">
	<INPUT type="hidden" name="hidToukouCd"    value="<%= apstrToukouCd%>">
	<INPUT type="hidden" name="hidSeqNo"       value="<%= apintSeqNo%>">
	<INPUT type="hidden" name="hidBgColor"     value="<%= apstrBgColor%>">
	<INPUT type="hidden" name="hidProcid"      value="<%= apstrtProcid%>">
	<INPUT type="hidden" name="hidSessionID"  value="<%= apstrtSessionID%>">
</FORM>
</BODY>
</HTML>
<%
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML作成処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする by 鈴木
'************************************************************************
%>
<BODY>
処理がタイムアウトになりました<BR>
時間をおいて再度実行してください。
</BODY>
</HTML>
<%
End Sub
%>

