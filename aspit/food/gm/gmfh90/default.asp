<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'* ファイル名   : default.asp
'* 機能概要     : 食材在庫情報管理マスタ：フレーム分割
'* 備考         :
'* 更新履歴     : 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'*              : 2011/09/15 Rev 11.9.15 入力項目に賞味期限ｾｯﾄﾌﾗｸﾞを追加 by 酒匂
'*              : 2012/04/16 Rev 12.4.16 食材コードの大小チェックバグ修正 by 山村
'*              : 2012/05/28 Rev 12.5.28 食材コードの大小チェックバグ修正(TO未指定時) by 山村
'*              : Rev 13.10.30 食材の途中で明細が改行する かつ 新規に管理対象とする場合に不正データが登録されるバグ修正 by 鈴木
'*　　　　		: Rev 14.10.30 食材単位の場合、卸在庫を使用する企業分の食材のみ表示するように修正 by 土井
'************************************************************************
'
' -------------------------------------------------------------------------------------
' ☆メモ
'                       ：フレーム名    ：フォーム名    ：aspファイル
' タイトル部分          ：fraTitle      ：(なし)        ：title.asp
' 検索部分              ：fraKensaku    ：frmKensaku    ：kensaku.asp
' コマンドボタン部分    ：fraCommand    ：(なし)        ：command.asp
' 明細部分              ：fraMeisai     ：frmMeisai     ：meisai.asp
' メニュー画面に戻る    ：fraCommand    ：frmMenu       ：command.asp
' top画面に戻る         ：fraCommand    ：frmTop        ：command.asp
' -------------------------------------------------------------------------------------
Dim apUseFrame
%>
<!-- Revision 14.10.30 -->
<%
	SESSION("PROCID") = "GMFH90"
	
	'メイン処理
	Call asMain

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain 
'*	版数			: 001
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
Dim xUrl

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	apUseFrame = True
	If apUseFrame Then
		'フレーム作成
		Call asMake_HtmlFrame()
	Else
		'★今回使用しない・処理例★
		'使用ﾃﾞﾊﾞｲｽﾁｪｯｸ
		Select Case Session("LogonDevice")
		Case G_CON_IPAD
			'iPadﾛｸﾞｵﾝ時
			xUrl = "default_ipad.asp"
		Case G_CON_IPHONE
			'iPhoneﾛｸﾞｵﾝ時
			xUrl = "default_iphone.asp"
		Case Else
			'PCﾛｸﾞｵﾝ時
			xUrl = "default_noframe.asp"
		End Select
		xUrl = xUrl & "?hidKigyoCd=" & Session("WK_ComCD")
		
		Response.Redirect(xUrl)
		Exit Sub
	End If
	
End Sub

Sub asMake_HtmlFrame()
'************************************************************************
'*	関数名			: Sub asMake_HtmlFrame 
'*	版数			: 001
'*	機能概要		: HTMLフレーム作成処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
Dim xTitleHeight
	If Session("wk_ComType") = 2 Then
		'仕入先ログイン
		xTitleHeight = 258
	Else
		xTitleHeight = 230
	End If

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>食材在庫情報管理マスタ</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>
<frameset rows="<% = xTitleHeight %>px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="280px,*,120px" frameborder="YES" border="1" framespacing="1" rows="*">
		<!--タイトル部分のファイル指定(右上)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(左上)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンドボタン部分のファイル指定(左下)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(右)-->
	<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
</frameset>

<!--フレームが使用できないブラウザでの処理-->
<noframes>
	<body>
		<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
</noframes>
</html>
<%
End Sub

Sub asReadMe()
'************************************************************************
'*	機能概要		: 説明書きのMEMOです。
'*					: プロシージャとしては呼び出されません。
'************************************************************************
%>
<!--

○ファイル命名の説明

・KEYWORD.asp				：フレーム分割用のASPファイルです
・KEYWORD_main.asp			：制御処理を記述したASPファイルです
・KEYWORD_html.asp			：HTMLを記述したASPファイルです
・KEYWORD_javascript.asp	：JavaScript関数を記述したASPファイルです
・KEYWORD_sql.asp			：DBアクセス処理を記述したASPファイルです


○上記命名に従わないファイルの説明
・0common_vbscript.asp	：プロジェクト共通のvbscript処理を記述したASPファイルです
・default.asp			：フレームの親のASPファイルです
・default_noframe.asp	：フレームを使用しない場合のASPファイルです（今回はサンプル）
・error.asp				：エラー画面のASPファイルです


○キーワードの説明

・title		：フレーム上部左側のタイトル画面です
・kensaku	：フレーム上部中央の検索画面です
・command	：フレーム上部右側のコマンド画面です
・meisai	：フレーム下部の明細画面です。更新処理も含みます。


○命名ルールに従ったファイルについて、詳細
・KEYWORD.asp
	フレーム分割用なので、制御処理や画面表示用処理の呼び出しを記述します。
	自身にはロジックを実装しません。
	INCLUDEは「0common_vbscript.asp」と「KEYWORD_main.asp」。

・KEYWORD_main.asp
	制御処理です。
	計算処理や判断処理、DBアクセス処理の呼び出しを記述します。
	モジュール変数・定数の定義があれば、ここで行います。
	INCLUDEは「KEYWORD_html.asp」、「KEYWORD_javascript.asp」（あれば）、「KEYWORD_sql.asp」。

・KEYWORD_html.asp
	HTMLを記述します。
	JavaScriptについて、関数呼び出しや、関数定義呼び出しは行いますが、中身は記述しません。
	INCLUDEはありません。

・KEYWORD_javascript.asp
	JavaScript関数の定義と実装を記述します。
	INCLUDEはありません。

・KEYWORD_sql.asp
	DBアクセス処理を記述します。
	この処理はDBアクセスのみを記述し、HTML記述は呼び元に任せることに注意。
	INCLUDEはありません。

○共通処理ファイルについて、詳細
・0common_vbscript.asp
	共通のvbscript処理を記述します。
	グローバル変数・定数を定義し、共通処理をプロシージャ・関数として記述します。
	commonのINCLUDEをここで記述します。
	今回は「../../common/include.asp」、「../../common/putlog.asp」。


○INCLUDEについて、補足
・無思慮にINCLUDEすると、フレーム統合版で二重INCLUDEによるエラーが発生します。
  別のKEYWORD_xxx.aspの処理を使いたくなった場合、KEYWORD.aspでINCLUDEすると、二重INCLUDEを防ぎやすい。
-->
<%
End Sub
%>
