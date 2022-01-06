<!-- Rev 17.10.5 default_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
'************************************************************************
'*  ファイル名  : default_vbs.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 11.7.24 版数を001とする by 鈴木
'*              : Rev 12.4.16 タブレット端末での表示に対応 by 鈴木
'*              : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'*              : Rev 17.11.13 No.17_065 商品情報検索システム改修_2次 by 矢俣
'*              : Rev 22.1.6   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
	'■変数宣言
	Dim agintDefault_ErrCd			'エラーコード
	Dim agintDefault_ShoriMode		'処理モード (0:抽出条件入力画面 1:検索実行時 2:明細表示時)
	Dim agstrDefault_WorkDateTime	'ワーク日時
    Dim xstrGamenmei                '画面名(L_アクセスログ登録用)
	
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
'*  引数		: 
'*  備考		:
'*  更新履歴	: Rev11.7.24 新規作成 by 鈴木
'*              : Rev 17.11.13 No.17_065 商品情報検索システム改修_2次 by 矢俣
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

'◇L_アクセスログ項目の画面名の取得
   Select Case agintDefault_ShoriMode
		
	Case P_CON_SHORI_MODE_JYOKEN
		xstrGamenmei = "商品検索"

	Case P_CON_SHORI_MODE_MEISAI
          Select Case Cint(Trim(CStr(Request("hidMeisaiKubun"))))
          '商品一覧画面
              CASE P_CON_MEISAI_KUBUN_SHOHIN
                  xstrGamenmei = "商品検索結果_一覧"                                 
          'JANメーカー一覧
              CASE P_CON_MEISAI_KUBUN_MAKER
                  xstrGamenmei = "商品検索結果_JANメーカー一覧"
          'メーカー一覧
              CASE P_CON_MEISAI_KUBUN_MAKER_KOKUBU
                  xstrGamenmei = "商品検索結果_メーカー一覧"
          'カテゴリ一覧
              CASE P_CON_MEISAI_KUBUN_CATEGORY
                  xstrGamenmei = "商品検索結果_カテゴリー一覧"

          End Select		
			
	End Select	
	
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
    '◇初回ログインかどうかの判断
    If Trim(CStr(Request("hidShoriMode"))) = "" Then
        If Not afInsert_AccessLog(xstrGamenmei,"表示","")Then
            Call cfCloseDatabase
            Exit Sub
        End If
    End If

	Select Case agintDefault_ShoriMode
		
		Case P_CON_SHORI_MODE_JYOKEN
			
			'条件入力画面表示前処理を実行
			If Not afInitialize_Jyoken() Then
				Call cfCloseDatabase
				Exit Sub
			End If
		
		Case P_CON_SHORI_MODE_MEISAI
        '戻るボタンや方向ボタンではログを出さない
        If Trim(CStr(Request("hidCommandInitFlag"))) = "1" Then
            If Not afInsert_AccessLog(xstrGamenmei,"表示","")Then
                Call cfCloseDatabase
                Exit Sub
            End If
        End If		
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
'*  関数名      : Sub asCreateDefaultHtml()
'*  機能概要    : 初期表示画面のHTML作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev11.7.24 新規作成 by 鈴木
'*              : Rev 17.11.13 No.17_065 商品情報検索システム改修_2次 by 矢俣
'*              : Rev 22.1.6   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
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
<link rel="StyleSheet" type="text/css" href="../sff050/ss_sff050_androidTablet.css?20161006">
<%Else%>
<link rel="StyleSheet" type="text/css" href="../sff050/ss_sff050.css?20220106">
<%End If%>

<script type="text/javascript">
<!--
history.forward();
//-->
</script>
<!--
<%'初期表示高速化のためcommon.js内で動的に読み込む%>
<script type="text/javascript" src="../sff050/ajax.js"></script>
-->
<title>商品データ照会</title>
</head>
<body>

<div class="divHeader">
	<table>
	<tr height="80px">
		<td>
			<%'コマンド画面%>
			<div class="divCommand" style="z-index:11;">
			<!--#INCLUDE FILE="../sff050/command.asp"-->
			</div>
		</td>
	</tr>
	<tr>
		<td>
			<%'タイトル画面%>
			<div class="divTitle">
			<!--#INCLUDE FILE="../sff050/title.asp"-->
			</div>
		</td>
	</tr>
	</table>
</div>

<div class="divMain">
	<input type="hidden" id="idGamenmei" value="<%= xstrGamenmei %>">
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
		<!--#INCLUDE FILE="../sff050/error.asp"-->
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
