<%@ Language=VBScript %>
<% Option Explicit %>
<!-- gyotaiTenpoListWindow.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : gyotaiTenpoListWindow.asp
'*  機能概要    : 業態店舗リスト画面
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf430/const.asp"-->
<!--#INCLUDE FILE="../tmf430/default_html.asp"-->
<!--#INCLUDE FILE="../tmf430/default_js.asp"-->
<!--#INCLUDE FILE="../tmf430/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf430/function_html.asp"-->
<!--#INCLUDE FILE="../tmf430/function_js.asp"-->
<!--#INCLUDE FILE="../tmf430/function_vbs.asp"-->
<%
Dim aparrGyotaiTbl()	'業態リスト配列
Dim apintGyotaiCnt		'業態リスト配列件数
Dim aparrTenpoTbl()		'店舗リスト配列
Dim apintTenpoCnt		'店舗リスト配列件数
Dim xDivHeaderWidth
Dim xDivCommandClass
Dim xMsg

	'--------------------------------------------------
	' セッション処理
	'--------------------------------------------------
	'セッションの値設定
	Call cfSessionSet
	'セッションチェック
	If Not cfValidateSessionConnection() Then
		Response.End()
	End If

	apstrLogName = Request("hidLogName")

	
	'--------------------------------------------------
	' デバッグモード向け共通処理呼出
	'--------------------------------------------------
	Call csCollectDebugInformation(apblnConst_DebugMode, apDebugInformation)
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	'DB接続
	If cfConnectDatabase Then
		'表示タイトル設定
		apstrTitle = "業態・店舗一覧"
		P_CON_TITLE_BROWSER = apstrTitle
		
		'表示前処理を実行
		asInitialize_GyotaiTenpoList()
		
		'DB接続解除
		Call cfCloseDatabase
		
	Else
		'DB接続エラー
		apintDefault_ErrCd = 99
	End If
	
	'--------------------------------------------------
	' HTML生成処理実行
	'--------------------------------------------------
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		xDivHeaderWidth = "100%"
		xDivCommandClass = "divCommand divCommandLock"
	Else
		'ヘッダ部幅を100%にするとiPadで端末回転時に拡大されていく為、PCのみ100%とする
		xDivHeaderWidth = "800px"
		'コマンド部を固定にするとAndroidで端末回転時にボタンが消える為、PCのみ固定とする
		xDivCommandClass = "divCommand"
	End If
	xMsg = Replace(MSG_COMF001, "{0}", P_CON_TITLE_BROWSER)
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'--------------------------------------------------
' CSS読み込み（全機能共通、機能別、プログラム固有）
'--------------------------------------------------
Call csIncludeCommonCssHtmlHeader()
%>
<link rel="StyleSheet" type="text/css" href="<%= TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tmf430/program.css?20130823a">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

<%'▼▼▼ 画面ヘッダ部 ▼▼▼%>
<div class="divHeader">
    <table width="<% = xDivHeaderWidth %>">
	<tr height="80px">
		<td>
			<%'コマンド画面%>
		    <div class="<% = xDivCommandClass %>" style="z-index:11;">
				<div class="divImageBox divImageBox_th">
					<%'【右側】%>
					<img src="<% = G_CON_IMG_CMD_CLOSE_WIN %>" name="imgClose" alt="閉じる" class="img_right img_button" onclick="if(confirm('<% = xMsg %>')) {window.close();}" />
				</div>
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
				<!--#INCLUDE FILE="../tmf430/title.asp"-->
			</div>
		</td>
	</tr>
	</table>
</div>
<%'▼▼▼ 画面メイン部 ▼▼▼%>
<div class="divMain">
	<%
	If apintDefault_ErrCd = 0 Then
		'画面表示
		Call asCreateHtml_GyotaiTenpoList()
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../tmf430/error.asp"-->
		<%
	End If
	%>
</div>
</body>
</html>
<%


Sub asInitialize_GyotaiTenpoList()
'************************************************************************
'*  関数名      : Sub asInitialize_GyotaiTenpoList()
'*  機能概要    : 業態・店舗一覧画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'*              : Rev 15.10.5  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xArray
	Dim xIdx
    Dim xResultCode
	
	If cfRequestToCStr("hidGyotaiList") <> "" Then
		xArray = Split(cfRequestToCStr("hidGyotaiList"), ",")
		Set xParameterList = New ParameterList
		'SQL文
		xSql = "SELECT"
		xSql = xSql & " [業態CD]"
		xSql = xSql & ",[業態名称]"
		xSql = xSql & " FROM [M_業態] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		xSql = xSql & " AND [業態CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'業態CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
		'SQL実行
		
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apintGyotaiCnt, aparrGyotaiTbl, "asInitialize_GyotaiTenpoList(gyotaiTenpoListWindow.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            Call csOutputSqlLogError_Param("asInitialize_GyotaiTenpoList(gyotaiTenpoListWindow.asp):SQL_DATA_NONE", xSql, xParameterList)
        Case Else
            'SQL_NG
            apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        End Select

		Set xParameterList = Nothing
	End If
	
	If cfRequestToCStr("hidTenpoList") <> "" Then
		xArray = Split(cfRequestToCStr("hidTenpoList"), ",")
		Set xParameterList = New ParameterList
		'SQL文
		xSql = "SELECT"
		xSql = xSql & " [店舗CD]"
		xSql = xSql & ",[店舗名称]"
		xSql = xSql & " FROM [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
		xSql = xSql & " AND [店舗CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'店舗CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
		'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apintTenpoCnt, aparrTenpoTbl, "asInitialize_GyotaiTenpoList(gyotaiTenpoListWindow.asp)", apstrLogName, apblnConst_DebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
            Call csOutputSqlLogError_Param("asInitialize_GyotaiTenpoList(gyotaiTenpoListWindow.asp):SQL_DATA_NONE", xSql, xParameterList)
        Case Else
            'SQL_NG
            apintDefault_ErrCd = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        End Select

		Set xParameterList = Nothing
	End If
	
End Sub

Sub asCreateHtml_GyotaiTenpoList()
'************************************************************************
'*  関数名      : Sub asCreateHtml_GyotaiTenpoList()
'*  機能概要    : 業態・店舗一覧画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.1  No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	Dim xMessage
	Dim xIdx
	If apintGyotaiCnt > 0 Then
		If apintTenpoCnt > 0 Then
			xMessage = "■発注データ実績のある業態・店舗一覧"
		Else
			xMessage = "■発注データ実績のある業態一覧"
		End If
	Else
		If apintTenpoCnt > 0 Then
			xMessage = "■発注データ実績のある店舗一覧"
		End If
	End If

%>
<div style="width: 740px;">
	<span class="forMessage"><% = xMessage %></span>
	<table width="100%">
	<% If apintGyotaiCnt > 0 Then %>
	<tr>
		<td class="cell_header2">
			業態名
		</td>
	</tr>
	<%		For xIdx = 0 To UBound(aparrGyotaiTbl, 2) %>
	<tr>
		<td class="cell_field">
			<% = cfHtmlEncode(aparrGyotaiTbl(1, xIdx))  %>
		</td>
	</tr>
	<%		Next %>
	<% End If %>
	<% If apintTenpoCnt > 0 Then %>
	<tr>
		<td class="cell_header2">
			店舗名
		</td>
	</tr>
	<%		For xIdx = 0 To UBound(aparrTenpoTbl, 2) %>
	<tr>
		<td class="cell_field">
			<% = cfHtmlEncode(aparrTenpoTbl(1, xIdx))  %>
		</td>
	</tr>
	<%		Next %>
	<% End If %>
	</table>
</div>
<%
End Sub
%>
