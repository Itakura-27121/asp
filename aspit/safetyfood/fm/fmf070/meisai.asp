<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 005
'*  機能概要　　　: 商品規格書出力の明細画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2008/11/17 Rev 8.11.17 新規登録 by M.Iiduka
'*          　　　: 2009/05/25 Rev 9.5.25 FDBメーカー対応 by M.Iiduka
'*          　　　: 2009/11/05 Rev 9.11.5  企業登録商品情報、非公開項目設定に対応 by 鈴木
'*          　　　: 2010/08/24 Rev 10.8.24 食の安心改善対応(利用者区分引数追加) by 土井
'*          　　　: 2010/10/04 Rev 10.10.4  OpenOfficeの規格書出力に対応 by 鈴木
'*          　　　: 2011/08/29 Rev 11.8.29  セレクトボックスサイズを変更 by M.Iiduka
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">

<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">

</head>
<script language="JavaScript">
<!--

function asOnClick(xValue, xType){
	var xExe;
	xExe = frmStart.hidExe.value + " " + xValue + " " + xType;
	csOpenStatusWin(frmStart.hidSessionID.value,frmStart.hidDateTime.value,5,xExe,frmStart.hidStyle.value);
}

function csOpenStatusWin(xSession,xCreDate,xCount,xExeData,xStyle){
	var url
	var option
	var intLeft
	var intTop

	intLeft = (screen.width - 400) / 2;
	intTop = (screen.height - 100) / 2;
	if(intLeft<0) intLeft = 0;
	if(intTop<0) intTop = 0;
		
	url = '../../../food/common/status.asp';
	url = url + '?int_SessionID=' + xSession + '&str_creDate=' + xCreDate + '&int_count=' + xCount + '&str_exe=' + xExeData + '&str_style=' + xStyle;

	option = 'width=400,height=100,left=' + intLeft + ',top=' + intTop + ','
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindowKikaku',option)

}

function csExecute(xFlg){
	document.frmStart.hidPhase.value=xFlg;
	document.frmStart.submit();
}

-->
</script>
<%
	Dim agPhase
	Dim apstrKigyoCd
	Dim apstrSessionID
	Dim apstrDateTime
	Dim apstrOutPutPath
	Dim apstrOutPutFile
	Dim apstrTraderCd
	Dim apstrMakerCd
	Dim apstrMakerPrivateCd
	Dim apstrCommonItemCd
	Dim apstrItfCd
	'↓add-sta↓ Rev 9.11.5 By 鈴木
	Dim apstrKigyoRegistFlg		'企業登録ﾌﾗｸﾞ(0:業者・メーカー登録 1:企業登録)
	Dim apstrSecretFlg			'非公開ﾌﾗｸﾞ(0:公開 1:非公開)
	Dim apstrSecretQualityFlg	'品質非公開ﾌﾗｸﾞ(0:公開 1:非公開)
	Dim apstrSecretValueFlg		'価格非公開ﾌﾗｸﾞ(0:公開 1:非公開)
	'↑add-end↑ Rev 9.11.5 By 鈴木
	
	'メイン
	Call Main
	
	'DB切断
	Call cfCloseDatabase
%>


<%
Sub Main()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'引継情報を変数に格納
	agPhase = Request("hidPhase")
	'  SESSIONID
	If Request("hidSessionID") = "" Then
		apstrSessionID = session.SessionID
	Else
		apstrSessionID = Request("hidSessionID")
	End If
	'  作成日時
	If Request("hidDateTime") = "" Then
		apstrDateTime = cfSetdatetime()
	Else
		apstrDateTime = Request("hidDateTime")
	End If
	'  ITFコード
	If Request("hidITFCode") = "" Then
		apstrItfCd = "0"
	Else
		apstrItfCd = Request("hidITFCode")
		apstrItfCd = replace(apstrItfCd, ",", "*****")
	End if
	apstrKigyoCd          = Trim(Request("hidKigyoCd"))					'企業CD
	apstrOutPutPath       = Replace(RPT_OUTPUT_PATH,"\","\\") & "\\"	'出力ファイルパス
	apstrOutPutFile       = "result" & apstrSessionID					'出力ファイル名
	apstrOutPutFile       = apstrOutPutFile & Replace(Replace(Replace(apstrDateTime," ",""),"/",""),":","") & ".xls"
	apstrTraderCd         = Request("hidTraderCd")						'業者CD
	apstrMakerCd          = Request("hidMakerCd")						'メーカーコード
	apstrMakerPrivateCd   = Request("hidMakerPrivateCd")				'メーカープライベートコード
	apstrCommonItemCd     = Request("hidCommonItemCd")					'共通商品コード
	'↓add-sta↓ Rev 9.11.5 By 鈴木
	apstrKigyoRegistFlg	  = Request("hidKigyoRegistFlg")
	apstrSecretFlg        = Request("hidSecretFlg")
	apstrSecretQualityFlg = Request("hidSecretQualityFlg")
	apstrSecretValueFlg   = Request("hidSecretValueFlg")
	'↑add-end↑ Rev 9.11.5 By 鈴木

	'DB接続
	If Not(cfConnectDatabase) Then
		Call asErrorHTML(99)
		Exit Sub
	End If
	
	Select Case CStr(agPhase)
		Case ""
			'初期表示時
			Call asTemplateHTML()
		Case "100"
			'Java正常終了時
			asErrorHTML(1)
		Case "200"
			'規格書ダウンロード
			If Not(afCSVDL()) Then
				Call asErrorHTML(4)
			End If
		Case Else
			'Java異常終了時
			asErrorHTML(CInt(agPhase))
	End Select
	
End Sub
%>

<%
Sub asTemplateHTML()
'************************************************************************
'*  関数名      : Sub asTemplateHTML() 
'*  版数        : 001
'*  機能概要    : テンプレート選択HTML文の作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　	: 2008/07/11 Rev 8.7.11 新規作成  by M.Iiduka
'*          　  : 2009/11/05 Rev 9.11.5 M_FDBﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄに企業区分を追加 by 鈴木
'*          　　: 2011/08/29 Rev 11.8.29  セレクトボックスサイズを変更 by M.Iiduka
'************************************************************************
	Dim xExe
	Dim xSql
	Dim xTemplateCnt
	Dim xTemplateTbl()
	
	'-----------------------------------------------
	' Javaプログラムの起動コマンドラインを作成
	'-----------------------------------------------
	xExe = Replace(SERVER_EXEPATH_FDB, "\", "\\") & "BatchFdb\\batchfdbkikaku.bat"
	xExe = xExe & " " & apstrSessionID
	xExe = xExe & " " & Replace(apstrDateTime, " ", "-")
	xExe = xExe & " " & apstrOutPutPath & apstrOutPutFile
	If Trim(apstrKigyoRegistFlg) <> "1" Then
		xExe = xExe & " " & Trim(apstrTraderCd)
	Else
		xExe = xExe & " " & Trim(apstrKigyoCd)
	End If
	xExe = xExe & " " & Trim(apstrMakerCd)
	xExe = xExe & " " & Trim(apstrMakerPrivateCd)
	xExe = xExe & " " & Trim(apstrCommonItemCd)
	If Trim(apstrItfCd) <> "" Then
		xExe = xExe & " " & Trim(apstrItfCd)
	Else
		xExe = xExe & " 0"
	End If
	'↓add-sta↓ Rev 9.11.5 By 鈴木
	xExe = xExe & " " & Trim(apstrKigyoRegistFlg)
	xExe = xExe & " " & Trim(apstrSecretFlg)
	xExe = xExe & " " & Trim(apstrSecretQualityFlg)
	xExe = xExe & " " & Trim(apstrSecretValueFlg)
	xExe = xExe & " " & Trim(Session("wk_ComCd"))
	xExe = xExe & " " & Trim(Session("wk_BrcCd"))
	'↑add-end↑ Rev 9.11.5 By 鈴木
	
	'-----------------------------------------------
	' 登録テンプレート一覧取得
	'-----------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT ﾃﾝﾌﾟﾚｰﾄID"
	xSql = xSql & "     , ﾃﾝﾌﾟﾚｰﾄ名称"
	xSql = xSql & "  FROM M_FDBﾌｧｲﾙﾃﾝﾌﾟﾚｰﾄ"
	xSql = xSql & " WHERE ﾌｧｲﾙ区分 = 0"
	xSql = xSql & "   AND (   企業区分 = 0"
	xSql = xSql & "        OR 企業区分 = " & Session("wk_ComType")
	xSql = xSql & "       )"
	If apstrKigyoCd = "" Then
		xSql = xSql & "   AND 企業CD = 0"
	Else
		xSql = xSql & "   AND (   企業CD = 0"
		xSql = xSql & "        OR 企業CD = " & apstrKigyoCd
		xSql = xSql & "       )"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       ﾃﾝﾌﾟﾚｰﾄID"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTemplateCnt, xTemplateTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asTemplateHTML(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "fmf070")
			Call asErrorHTML(99)
			Exit Sub
		Case SQL_DATA_NONE
			Call asErrorHTML(99)
			Exit Sub		
	End Select
	
	'-----------------------------------------------
	' HTML作成
	'-----------------------------------------------
%>
<center>
<body>
<form action="meisai.asp" method="POST" name="frmStart" target="fraMeisai">
	<table width="100%" height="100%">
	<tr>
		<td>
			<table width="280px" height="22px">
			<tr>
				<td width="80px" nowrap class="tdHead">
					<font color="white">テンプレート</font>
				</td> 
				<td nowrap class="tdData">
					<select name="selTemplate" style="WIDTH:210px" size="1">
						<%Call csMakeList(xTemplateTbl, 0, 1, Null, False, xTemplateCnt)%>
					</select>
				</td>
				<td>
					<input type ="button" value="帳票出力" onclick="asOnClick(selTemplate.value, <%=Session("wk_ComType")%>);" id=button1 name=button1>
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	<input type ="hidden" name="hidPhase"     value="0">
	<input type ="hidden" name="hidSessionID" value="<%=apstrSessionID%>">
	<input type ="hidden" name="hidDateTime"  value="<%=apstrDateTime%>">
	<input type ="hidden" name="hidExe"       value="<%=xExe%>">
	<input type ="hidden" name="hidStyle"     value="../../Safetyfood/common/ss_fm.css">
</form>
</center>
</body>
</html>
<%
End Sub
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名      : Sub asErrorHTML() 
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : apintError :エラーの種類
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　	: 2008/1117 Rev 8.11.7 新規作成  by M.Iiduka
'************************************************************************
	Dim xMsg  'エラーメッセージ
	
	'エラー分別
	Select Case apintError
		Case 1
			xMsg = "正常に終了しました"	
		Case 2
			xMsg = "テンプレートマスタの登録がありません"
		Case 3
			xMsg = "ファイルがありません"	
		Case 4
			xMsg = "ファイルダウンロードに失敗しました"	
		Case 99
			xMsg = "データベースエラー(管理者に問い合わせてください)"
		Case 996
			xMsg = "EXCEL出力に失敗しました"
		Case 997
			xMsg = "FDB商品情報(画像)の取得に失敗しました"
		Case 998
			xMsg = "FDB商品情報(ITF)の取得に失敗しました"
		Case 999
			xMsg = "FDB商品情報の取得に失敗しました"
	End Select

	'HTML作成
%>	
<body onload="<%If CStr(agPhase) = "100" Then%>frmDownLoad.submit();<%End If%>">
<center>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center"><font color="red"><strong><% = xMsg%><strong></font>
	</td>
</tr>
<tr align="center">
	<td>
		<input type="button" value="閉じる" name="btnClose" style="HEIGHT: 25px; WIDTH: 70px" onclick="parent.close()">
	</td>
</tr>
</table>
</center>
<form action="meisai.asp" method="POST" name="frmDownLoad" target="fraMeisai">
	<input type ="hidden" name="hidOutPutPath" value="<%= Replace(apstrOutPutPath,"\\","\")%>">
	<input type ="hidden" name="hidOutPutFile" value="<%= apstrOutPutFile%>">
	<input type ="hidden" name="hidPhase"      value="200">
</form>
</body>
</html>
<%
End Sub
%>

<%
Function afCSVDL()
'************************************************************************
'*  関数名      : Function afCSVDL()
'*  版数        : 001
'*  機能概要    : EXCELファイルのダウンロード
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2008/11/18 Rev 8.11.17 新規登録 by M.Iiduka
'************************************************************************
	Dim ReadDirectory	'読み込みファイル格納ディレクトリ
	Dim FileNmExcel
	Dim FileNmOpenOfice
	Dim IsExistExcelFile
	Dim IsExistOpenOfficeFile
	Dim objBASP
	Dim Buffer
	Dim FSO				'FileSystemObject
	
	'変数に値をセット
	ReadDirectory         = Trim(CStr(Request("hidOutPutPath")))
	FileNmExcel           = Trim(CStr(Request("hidOutPutFile")))
	FileNmOpenOfice       = Replace(FileNmExcel, ".xls", ".ods")
	IsExistExcelFile      = False
	IsExistOpenOfficeFile = False
	Set FSO = CreateObject("Scripting.FileSystemObject")
	
	'エクセルファイルの存在チェック
	If FSO.FileExists(ReadDirectory & FileNmExcel) Then
		IsExistExcelFile = True
	End If
	
	'オープンオフィスファイルの存在チェック
	If FSO.FileExists(ReadDirectory & FileNmOpenOfice) Then
		IsExistOpenOfficeFile = True
	End If
	
	'ファイルが存在しない場合エラーメッセージを表示
	If (IsExistExcelFile = False) And (IsExistOpenOfficeFile = False) Then
		afCSVDL = False
		Call asErrorHTML(3)
		Exit Function
	End If
	
	'ファイルのダウンロードを実行
	Set objBASP = Server.CreateObject("BASP21")
	If IsExistExcelFile Then
		Buffer = objBASP.BinaryRead(ReadDirectory & FileNmExcel)
	Else
		Buffer = objBASP.BinaryRead(ReadDirectory & FileNmOpenOfice)
	End If
	
	Response.Buffer = True
	Response.Clear
	
	If InStr(Request.ServerVariables("HTTP_USER_AGENT"), " MSIE 5.5;") > 0 Then
	'IE 5.5 の場合の回避策
		Response.ContentType = "application/octet-stream-dummy"
	Else
	'その他のブラウザ
		Response.ContentType = "application/octet-stream"
	End If
	If IsExistExcelFile Then
		'Response.ContentType = "application/vnd.ms-excel"
		'Response.AddHeader "content-disposition", "inline;filename=商品規格書.xls"
		Response.AddHeader "Content-Disposition", "attachment;filename=商品規格書.xls"
	Else
		'Response.AddHeader "content-disposition", "inline;filename=商品規格書.ods"
		Response.AddHeader "Content-Disposition", "attachment;filename=商品規格書.ods"
	End If
	Response.BinaryWrite Buffer
	'FSO.deleteFile ReadDirectory & FileNm

	Set objBASP = Nothing
	Response.Flush 
	
	Set FSO = Nothing
	Response.Clear 
	Response.Buffer = False
	
	afCSVDL = True
	
End Function
%>