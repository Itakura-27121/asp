<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : filedownload.asp
'*  版数　　　　　: 001
'*  機能概要　　　: インラインフレーム用ファイルダウンロードページ
'*  備考　　　　　:
'*  更新履歴	  : 2009/08/31 Rev 9.8.31 新規作成		by 鈴木
'*          	  : 2009/09/11 Rev 9.9.11 FAQ用に変更	by Seike
'*  　　　　　    : 2011/01/26 Rev 11.1.26 iOS対応 by 神田
'************************************************************************
%>
<%
	'■ 変数宣言
	Dim apintMsgCd		'メッセージコード
	Dim apstrSysDate	'ワーク作成日時
	Dim apstrQID		'問合せＩＤ
	Dim apblnDownload	'ダウンロード処理フラグ
	Dim apstrBgColor	'背景色
	'添付ファイル情報
	Dim apstrFileName		'ファイル名
	Dim apstrOldFileName	'ファイル名(実体)
	Dim apblnOldData		'旧データフラグ
	Dim apblnImage			'画像ファイルフラグ
	Dim apblnPdf			'PDFファイルフラグ
	Dim apblnHyouzi			'表示フラグ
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
<%Select Case Cstr(Trim(Session("LogonDevice")))%>
	<%Case G_CON_IPAD,G_CON_IPHONE%>
	//iPad・iPhoneﾛｸﾞｵﾝ時は全ﾌｧｲﾙをﾎﾟｯﾌﾟｱｯﾌﾟ表示
		asjCloseWindow();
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

	<%Case Else%>
		if ((vFlgImg == '1') || (vFlgPdf == '1')) {
			// ファイル内容をポップアップ表示
			asjCloseWindow();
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
<%End Select%>
}
// サブウィンドを閉じる
function asjCloseWindow(){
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
<%	'メイン処理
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
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする	by 鈴木
'*			  : 2009/09/11 Rev 9.9.11 FAQ用に変更	by Seike
'************************************************************************

	'引継ぎ値取得
	apblnDownload    = (CStr(Request("hidFlgDownload")) = "1")
	apblnImage       = (CStr(Request("hidFlgImage")) = "1")
	apblnPdf         = (CStr(Request("hidFlgPdf")) = "1")
	apstrFileName    = Request("hidFileName")
	apstrSysDate     = Request("hidSysDate")
	apstrQID		 = Request("hidID")
	'Rev9.9.11 明細の色にあわせる為フレーム背景色設定
	Const IchiranLineColor1 = "#fafad2"					'一覧行の背景色(偶数行)
	Const IchiranLineColor2 = "#ffe4b5"					'一覧行の背景色(奇数行)
	if Request("hidBgColor") = "1" then
		apstrBgColor=IchiranLineColor1
	elseif Request("hidBgColor") = "2" then
		apstrBgColor=IchiranLineColor2
	end if
	'by Seike
	apblnHyouzi		 = Request("hidhyouzi")

	'データベース接続
	If Not cfConnectDatabase Then 
		Call csOutputLogTxt(err.number, "asMain(filedownload.asp):データベース接続エラー " &  err.Description, "Error","FAQ")
		apintMsgCd = 99
		Call asMessageHTML()
		Exit Sub
	End If
	'処理モード別
	If Not apblnDownload Then
		'添付ファイル情報取得
		If Not afGetFileInfo() Then
			'メッセージ表示
			Call asMessageHTML()
			Exit Sub
		End If
	Else
		'ダウンロード処理実行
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
	
	'ダウンロード用リンクを表示
	Call asMakeHTML()
	
	'データベース接続解除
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
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする	by 鈴木
'*            : 2009/09/11 Rev 9.9.11 FAQ用に変更	by Seike
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xstrExtention
	Dim xintTempCnt
	Dim xarrTempData()
	
	afGetFileInfo = False
	xSql = ""
	
	'SQL文作成
	if apstrSysDate<>"" then
				xSql = xSql & "SELECT ﾌｧｲﾙ名"
				xSql = xSql & "  FROM WM_ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ"
				xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
				xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	else
				xSql = xSql & "SELECT ﾌｧｲﾙ名,添付ﾌｧｲﾙ as ﾌｧｲﾙ"
				xSql = xSql & "  FROM KN_回答"
				xSql = xSql & " WHERE 問合ID = " & apstrQID
	end if
	'SQL文作成

	'SQL文実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempData, False)
		Case SQL_NG
			'エラー
			apintMsgCd = 99
			Call csOutputLogTxt(Err.number, "afGetTenpuFileName(file.asp):" & Err.Description & "【SQL】" & xSql, "Error", "FAQ")
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintMsgCd = 98
			Exit Function
	End Select
	
	'ﾌｧｲﾙ情報設定
	apstrFileName    = xarrTempData(0, 0)
	'清家追加
	'apstrSysDate	 = xarrTempData(1, 0)
	'清家追加終了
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
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする	by 鈴木
'*            : 2009/09/11 Rev 9.9.11 FAQ用に変更	by Seike
'************************************************************************
%>
<IMG SRC="imgdisplay.asp?hidSysDate=<%= apstrSysDate%>&hidID=<%= apstrQID%>">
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
'*  更新履歴　: 2009/09/10 Rev 9.8.27 新規作成		by M.Iiduka
'*            : 2009/09/11 Rev 9.9.11 FAQ用に変更	by Seike
'************************************************************************
	Dim xSql
	Dim xobjRs
	
On Error Resume Next

	Response.Expires = 0
	Response.Buffer = TRUE
	Response.Clear
	Response.ContentType = "Application/pdf"

	xSql = xSql & "SELECT 添付ﾌｧｲﾙ as ﾌｧｲﾙ"
	xSql = xSql & "  FROM KN_回答"
	xSql = xSql & " WHERE 問合ID = " & apstrQID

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
'*  更新履歴　: 2009/09/10 Rev 9.8.27 新規作成		by M.Iiduka
'*            : 2009/09/11 Rev 9.9.11 FAQ用に変更	by Seike
'************************************************************************
	Dim xBuffer
	Dim xSql
	Dim xobjBASP
	Dim xobjRs
	
On Error Resume Next

	xSql = " SELECT 添付ﾌｧｲﾙ as ﾌｧｲﾙ "
	xSql = xSql & "  FROM KN_回答"
	xSql = xSql & " WHERE 問合ID = " & apstrQID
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
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML作成処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする	by 鈴木
'*            : 2009/09/11 Rev 9.9.11 FAQ用に変更	by Seike
'************************************************************************
%>
<%If apstrBgColor = "" Then%>
<BODY>
<%Else%>
<BODY style="background-color:<%= apstrBgColor%>;">
<%End If%>
	<FORM action ="filedownload.asp" method="post" name="frmFileDownload" >
			<%if apblnHyouzi = 1 then%>
			<table width="30px">
				<tr valign="middle">
					<td align="center">
						<A href="javascript:afOnClickDownload('<%If apblnImage Then Response.Write("1") End If%>','<%If apblnPdf Then Response.Write("1") End If%>');">
							有
						</A>
					</td>
				</tr>
			</table>	
			<%else%>
			<A href="javascript:afOnClickDownload('<%If apblnImage Then Response.Write("1") End If%>','<%If apblnPdf Then Response.Write("1") End If%>');">
				<%= apstrFileName%>
			</A>
			<%end if%>
		<INPUT type="hidden" name="hidFlgDownload" value="1">
		<INPUT type="hidden" name="hidFlgImage"    value="<%If apblnImage Then Response.Write("1") End If%>">
		<INPUT type="hidden" name="hidFlgPdf"      value="<%If apblnPdf Then Response.Write("1") End If%>">
		<INPUT type="hidden" name="hidFileName"    value="<%= apstrFileName%>">
		<INPUT type="hidden" name="hidSysDate"     value="<%= apstrSysDate%>">
		<INPUT type="hidden" name="hidID"    value="<%= apstrQID%>">
		<INPUT type="hidden" name="hidBgColor"     value="<%= apstrBgColor%>">
	</FORM>
</BODY>
</HTML>
<%
End Sub
%>

<%
Sub asMessageHTML()
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML作成処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする	by 鈴木
'*            : 2009/09/11 Rev 9.9.11 FAQ用に変更	by Seike
'************************************************************************
	Dim xstrMsg
	
	Select Case apintMsgCd
		Case 98
			xstrMsg = "他ユーザーによりデータが削除されています。"
		Case 99
			xstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください。"
	End Select
%>
<BODY>
<%= xstrMsg%>
</BODY>
</HTML>
<%
End Sub
%>