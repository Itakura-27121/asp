<!-- common.asp -->
<%
'************************************************************************
'*  ファイル名  : common.asp
'*  機能概要    : 共通初期処理
'*  備考        : 
'*  更新履歴    : Rev 12.12.3 新規作成 by 福岡
'*              : Rev 14.9.9  デバイス判別修正 by 吉村
'************************************************************************
%>

<%
	'データ取得など
	Call asMain()

	'HTML作成
	Call asCreateDefaultHtml()
%>


<%
Sub asMain()


	'セッションの値設定
	Call cfSessionSet

	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))

	apintErrCd = 0
	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apintTenpoKbn	  = 9
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")

	'DB接続
	If Not cfConnectDatabase() Then
		'DB接続エラー
		aplngErrorCd = 99
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(common.asp):" & err.Description, "Error", SESSION("PROCID"))
		Exit Sub
	End If

	'検索部データ取得
	If Not afMain_Kensaku() Then
		'DB接続解除
		Call cfCloseDatabase()
		Exit Sub
	End If

	'DB接続解除
	Call cfCloseDatabase()

End Sub
%>

<%
Sub asCreateDefaultHtml()
'************************************************************************
'*  関数名      : Sub asCreateDefaultHtml()
'*  機能概要    : 初期表示画面のHTML作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.12.3 新規作成 by 福岡
'*              : Rev 14.9.9  デバイス判別修正 by 吉村
'************************************************************************
Dim xWidthStyle
    If cfEqDeviceType(G_CON_DEVICE_PC) Then
        'PC
        If CStr(Session("wk_ComType")) <> CON_TENPO Then'店舗以外
            xWidthStyle  = "width:750px;"
        Else
            xWidthStyle  = "width:650px;"
        End If
    Else
        'タブレット
        xWidthStyle  = "width:600px;"
    End If
    If cfEqDeviceType(G_CON_DEVICE_VX_100) Then
        'VX-100
        xWidthStyle  = "width:550px;"
    End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'* 共通処理Include *
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()

'* 店舗選択Include *
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
'* 企業選択Include *
Call csIncludeKigyoSelectHeader()
'* 科目選択Include *
Call csIncludeKoguchiGenkinKamokuSelectHeader()

'* 共通関数Include *
Call csGetCookie
Call csSetCookie
%>

<%
'* 個別のJavaScript *
If apintErrCd = 0 Then
	Call asJavaScript_Command()
	Call asJavaScript_Common()
	Call asJavaScript_Title()
	Call asJavaScript_Kensaku()
End If
%>
<script type="text/javascript" src="../../common/javascript/ecl.js"></script>
<link rel="StyleSheet" type="text/css" href="<%= TF_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tfr180/tfr180.css">
<title><%= P_CON_TITLE %></title>
</head>


<body>
<div id="idDivMain">

<%'◆◆◆ヘッダー部◆◆◆%>
<div class="divHeader">
	<%'◇◇コマンド画面◇◇%>
	<div class="divCommand">
		<!--コマンド画面を表示-->
		<!--#INCLUDE FILE="command.asp"-->
	</div>

	<%'◇◇タイトル画面◇◇%>
	<div class="divTitle" style="<%=xWidthStyle%>">
		<!--タイトル画面を表示-->
		<!--#INCLUDE FILE="title.asp"-->
	</div>

</div>

<%'◆◆◆メイン部◆◆◆%>
<div class="divMain">
<%
	If apintErrCd = 0 Then
%>
	<%'◇◇検索画面◇◇%>
	<div id="divKensaku" style="<%=xWidthStyle%>">
		<div id="divKensakuFrame" class="divKensakuFrame">
<%
		'検索画面作成関数呼び出し
		Call asMakeHtml_Kensaku()
%>
		</div>
	</div>
<%
	Else
		'エラー画面
		Call asMakeErrorHtml()
	End If
%>

	<%'◇◇明細画面◇◇%>
	<div id="divMeisai_jouken" style="<%=xWidthStyle%>"></div>
	<div id="divMeisai_meisai"></div>

<%
	'検索待機中画像
	Call csCommonAjaxWaitHtml()
%>
</div>

<%
Call csCommonDivHtml()				'共通使用div読込み用
Call csCreateTenpoSearchHtml()		'【POPUP】店舗検索画面
%>

</div>
</body>
</html>
<%
End Sub
%>
