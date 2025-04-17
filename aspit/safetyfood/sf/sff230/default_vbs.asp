<!-- Rev 25.4.17 default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
'************************************************************************
'*  ファイル名  : default_vbs.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 12.11.6 新規作成 by 神田
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'*              : Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'*              : Rev 24.8.9   V2A9-856 iOS17・Android13対応（s-1248） by 堺
'*              : Rev 25.4.17  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366）by 川﨑
'************************************************************************
	'■変数宣言
	Dim agintDefault_ErrCd			'エラーコード
	Dim agintDefault_ShoriMode		'処理モード (0:抽出条件入力画面 1:検索実行時 2:明細表示時)
	Dim agstrDefault_WorkDateTime	'ワーク日時
	
	'セッションの値設定
	Call cfSessionSet_sf
	
	'セッションチェック
	If Not cfSessionCheck_sf() Then
		Response.End()
	End If
	
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	'Call csCheckUseFunction(SESSION("PROCID"))
	
	'初期処理を実行
	Call asInitialize()
	
	'HTMLを作成
	Call asCreateDefaultHtml()
	
%>

<%
Sub asInitialize()
'************************************************************************
'*  関数名		: Sub asInitialize()
'*  機能概要	: 初期処理を実行
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev 12.11.6 新規作成 by 神田
'************************************************************************
	
	'--------------------------------------------------
	' 共通変数の初期化
	'--------------------------------------------------
	agintDefault_ErrCd        = 0
	agintDefault_ShoriMode    = P_CON_SHORI_MODE_JYOKEN
	If Trim(CStr(Request("hidShoriMode"))) <> "" Then
		agintDefault_ShoriMode = CInt(Trim(CStr(Request("hidShoriMode"))))
	End If
	agstrDefault_WorkDateTime = cfSetDatetime()
	If Trim(CStr(Request("hidWorkDateTime"))) <> "" Then
		agstrDefault_WorkDateTime = Trim(CStr(Request("hidWorkDateTime")))
	End If
	
	
	'--------------------------------------------------
	' SSOチェック
	'--------------------------------------------------
	If CStr(Trim(Session("SSOLogonID"))) = "" Then
		agintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabaseSecond = False Then
		agintDefault_ErrCd = 99
		Exit Sub
	End If
	
	'--------------------------------------------------
	' 画面表示前処理実行
	'--------------------------------------------------
	Select Case agintDefault_ShoriMode
		
		Case P_CON_SHORI_MODE_JYOKEN
			
			'条件入力画面表示前処理を実行
			If Not afInitialize_Jyoken() Then
				Call cfCloseDatabase
				Exit Sub
			End If
		
		Case P_CON_SHORI_MODE_MEISAI
			
			'明細画面表示前処理を実行
			If Not afInitialize_Meisai() Then
				Call cfCloseDatabase
				Exit Sub
			End If
			
	End Select
	
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
End Sub
%>

<%
Sub asCreateDefaultHtml()
'************************************************************************
'*  関数名		: Sub asCreateDefaultHtml()
'*  機能概要	: 初期表示画面のHTML作成
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev 12.11.6 新規作成 by 神田
'*              : Rev 24.8.9  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'*              : Rev 25.4.17  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366）by 川﨑
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()
Call csSetCookie()
Call csGetCookie()
'表示画面別のヘッダファイル
If agintDefault_ErrCd = 0 Then
	Call asCreateJavascriptHtml_Common()
	Select Case agintDefault_ShoriMode
		Case P_CON_SHORI_MODE_JYOKEN
			Call asCreateJavascriptHtml_Jyoken()
		Case P_CON_SHORI_MODE_MEISAI
			Call asCreateJavascriptHtml_Meisai()
	End Select
End If
%>
<link rel="StyleSheet" type="text/css" href="<%= SF_CSS%>">
<%If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then%>
<link rel="StyleSheet" type="text/css" href="../sff230/ss_sff230_androidTablet.css?20250417">
<%Else%>
<link rel="StyleSheet" type="text/css" href="../sff230/ss_sff230.css?20240722">
<%End If%>
<script type="text/javascript">
<!--
history.forward();
//-->
</script>
<!--
<%'初期表示高速化のためcommon.js内で動的に読み込む%>
<script type="text/javascript" src="../sff230/ajax.js"></script>
-->
<title>見積検索</title>
</head>
<body>

<div class="divHeader">
	<table>
	<tr height="80px">
		<td>
			<%'コマンド画面%>
			<div class="divCommand" style="z-index:11;">
			<!--#INCLUDE FILE="../sff230/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
			<!--#INCLUDE FILE="../sff230/title.asp"-->
			</div>
		</td>
	</tr>
	</table>
</div>



<div class="divMain">
	
	<%
	If agintDefault_ErrCd = 0 Then
		'画面表示前処理の正常終了時 ⇒ 画面表示
		Select Case agintDefault_ShoriMode
			
			Case P_CON_SHORI_MODE_JYOKEN
				Call asCreateHtml_Jyoken()

			Case P_CON_SHORI_MODE_MEISAI
				Call asCreateHtml_Meisai()
				
		End Select
	Else
		'画面表示前処理の異常終了時 ⇒ エラーメッセージ表示
		%>
		<!--#INCLUDE FILE="../sff230/error.asp"-->
		<%
	End If
	%>

</div>

<%'共通使用div読込み用%>
<%Call csCommonDivHtml()%>

<%'コメンド部のIE6SELECTボックス隠蔽対応%>
<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
<iframe src="../../../food/common_t/vbs_null.asp" id="idCommandBackgroundIFrame" class="CommandBackgroundIFrame">
</iframe>
<%End If%>

</body>
</html>
<%	
End Sub
%>
