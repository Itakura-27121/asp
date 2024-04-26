<!-- common_vbs -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_vbs.asp
'*  機能概要    : 会計連携ダウンロード：共通VBScript
'*  備考        :
'*  更新履歴    : Rev 11.11.4  新規作成 by 吉村
'*              : Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'*              : Rev 19.2.21  変換表設定レイヤのレイアウトが崩れている部分を修正(help-3384) by 末永
'*              : Rev 22.5.26 V2A9-300 ファームバンキング対応（s-1133） by 川上
'*              : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************
'■定数宣言
Const P_CON_LOG_NAME = "tsf230"
Const P_CON_CSS_PATH = "../tsf230/tsf230.css?Rev=22.9.22b"
Const P_CON_AJAX_TIMEOUT = 10000
Const P_CON_MAX_COUNT_DEFAULT = 10 '定期出力実行履歴最大表示件数

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 18007
Const P_CON_SUB_TITLE_NO = 0
Const P_CON_SUB_TITLE_NO_1 = 1    '先方負担手数料設定画面
Dim apintSubTitleNo

Const P_CON_KBN_KEIHI_ALL = 9
Const P_CON_KBN_KEIHI_KEIHIKAMOKU = 1
Const P_CON_KBN_KEIHI_SHIIREKAMOKU = 0

Const P_CON_FILTER_EXISTS     = 1   '設定済
Const P_CON_FILTER_NOT_EXISTS = 0   '未設定
Const P_CON_FILTER_ALL        = 9   '全て

Const P_CON_OUTPUT_TYPE_MULTI = 0   '複合仕訳
Const P_CON_OUTPUT_TYPE_SINGLE = 1  '単一仕訳

Const P_CON_DATA_SOURCE_MEISAI = 0   '支払明細
Const P_CON_DATA_SOURCE_TICKET = 1   'チケット

'事業者区分
Const P_CON_ZIGYOSYA_KBN_MISETTEI = "0" '未設定
Const P_CON_ZIGYOSYA_KBN_KAZEI    = "1" '課税事業者
Const P_CON_ZIGYOSYA_KBN_MENZEI   = "2" '免税事業者

'事業者登録番号
Const P_CON_ZIGYOSYA_TOROKUARI_CHECK = 0   '登録有り
Const P_CON_ZIGYOSYA_TOROKUNASHI_CHECK = 1 '登録無し


'請求書システム承認データ抽出
Const P_CON_SEIKYUSYO_SYONINDATA_TYUSYUTSU = 1 '請求書システム承認済データのみ抽出する

'M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀのｼｽﾃﾑID
Const P_CON_SEIKYUSYSTEMMODULE = 29  '請求システムのモジュール

'--- ﾛｸﾞｲﾝ情報による表示DLﾊﾟﾀｰﾝ区分
Const P_CON_DL_PATTERN_KBN_HONBU		= "1,3,11,13,30,31,32,50,51,52,53"	'--- 本部ﾛｸﾞｲﾝ
Const P_CON_DL_PATTERN_KBN_SEE			= "2,12,30,31"					    '--- ｼﾞｰﾛｸﾞｲﾝ
Const P_CON_DL_PATTERN_KBN_JOKEN_ONLY	= "60"							    '--- 条件部のみ
Const P_CON_DL_PATTERN_KBN_IVY			= "50,51,52,53"					    '--- アイビー

'固定値区分
Const P_CON_DL_FIX_TYPE_KBN_TARGET_PERIOD_LAST_DAY = "9" '対象期間の最終日

'「対象期間の最終日」使用ビュー名称
Const P_CON_USE_KBN_TARGET_PERIOD_LAST_DAY_VIEW_NAME = "[VS_会計連携仕入明細データ], [VS_会計連携在庫データ]"

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

'■変数宣言
Dim apblnShowDownloadBtn	'ダウンロードボタン表示可否
Dim apblnShowDeleteBtn		'削除ボタン表示可否
Dim apblnShowUpdateBtn		'更新ボタン表示可否

Dim apstrTitle				'タイトル文字列
Dim apstrSubTitle			'サブタイトル文字列

Dim apstrSessionId			'セッションID
Dim apstrCreateDate			'作成日時
Dim apstrServerName			'サーバー名
Dim apstrMessage			'メッセージ
Dim apstrDetail				'詳細

Dim apintTenpoKbn
apintTenpoKbn = G_CON_TENPO_KBN_ALL

Dim apModuleUserKigyo_Setting '請求書発行システムのモジュールを利用するユーザが存在する企業のユーザ数取得用

Dim apblnDegugMode			'デバッグモード

'初期化
	apblnShowDownloadBtn = False
	apblnShowDeleteBtn = False
	apblnShowUpdateBtn = False
	apstrSessionId = Session.SessionID
	apstrCreateDate = cfSetDatetime()
	apstrServerName = cfGetServerName()
	apstrMessage = ""
	apstrDetail = ""

'デバッグモード設定
	apblnDegugMode = False
'	apblnDegugMode = True		'リリース前にこの行コメントアウト



Sub asErrorLogTxt(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asErrorLogTxt
'*	機能概要		: エラーログ
'*	引数			: vMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
	Call csOutputLogTxt(err.number, vMessage, "Error", P_CON_LOG_NAME)
End Sub

Sub asOutputDebugModeLogMessage(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asOutputDebugModeSqlLogTxt
'*	機能概要		: デバッグログ
'*	引数			: vMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
	If apblnDegugMode Then
		Call csOutputLogTxt(err.number, vMessage, "Debug", P_CON_LOG_NAME)
	End If
End Sub

Sub asOutputDebugModeSqlLogTxt(ByVal vPlaceName, ByVal vSql)
'************************************************************************
'*	関数名			: Sub asOutputDebugModeSqlLogTxt
'*	機能概要		: SQL文字列出力用デバッグログ
'*	引数			: vPlaceName："関数名(aspファイル名)"
'*					: vSql：SQL
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
	If apblnDegugMode Then
		Call csOutputLogTxt(err.number, vPlaceName & ":【SQL】" & vSql, "Debug", P_CON_LOG_NAME)
	End If
End Sub

Sub asMake_MessageHtml(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asMake_MessageHtml
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: ByVal vMessage メッセージ
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
	Call asMake_MessageHtml_Height(vMessage, "70%")
End Sub

Sub asMake_MessageHtml_Height(ByVal vMessage, ByVal vHeight)
'************************************************************************
'*	関数名			: Sub asMake_MessageHtml
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: ByVal vMessage メッセージ
'*					: ByVal vHeight 高さ
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
%>
<div>
	<table width="90%" height="<% = vHeight %>">
	<tr>
		<td width="90%" height="<% = vHeight %>" align="center" valign="middle">
			<span class="forMessage"><% = vMessage %></span>
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>
