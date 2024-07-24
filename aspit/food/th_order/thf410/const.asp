<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 新規時導入ではないので、確認できた定数のみこのファイルに移動する
'*              : とりあえず、common_vbs.aspから移動
'*  更新履歴    : Rev 14.7.4 新規作成 by 吉村
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'*              : Rev 24.7.24  V2A9-856 iOS17・Android13対応（s-1248）by 高栁
'************************************************************************
'分岐できるように変数にする
Dim P_CON_CSS_THF410
	P_CON_CSS_THF410 = "../thf410/thf410.css?201501011100a"
	
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		P_CON_CSS_THF410 = "../thf410/thf410_tablet.css?Rev=24.7.24"
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		P_CON_CSS_THF410 = "../thf410/thf410_smartphone.css?Rev=24.7.24"
	End If

Const G_CON_IMG_ICON_COMMENT = "../thf410/image/comment.gif"

Const P_CON_IMG_ICON_HACCHUYOSOKUJIKKOU = "../thf410/images/hacchuyosokujikkou.gif"
Const P_CON_IMG_ICON_YOSOKUKEKKAHYOUJI  = "../thf410/images/yosokukekkahyouji.gif"

Const P_CON_PROGRAMCHKID = "THF41"	'プログラムIDチェック用文字列

Const P_CON_TITLE	= "週間発注必要数量算出"  'タイトル
Const P_CON_SUB_TITLE_ID = 8009               'サブタイトル
Const P_CON_SUB_TITLE_NO = 0

CONST P_CON_PHASE_MATH_RESULT			= 0		'--- 予測結果表示
CONST P_CON_PHASE_MATH_YOSOKU			= 1		'--- 発注予測実行
CONST P_CON_PHASE_MATH_TRANSITION		= 2		'--- ページ遷移
CONST P_CON_PHASE_MATH_UPDATE			= 3		'--- 更新ボタン押下処理
CONST P_CON_PHASE_MATH_EXE_SUCCESS		= 100	'--- EXE処理終了:成功
CONST P_CON_PHASE_MATH_EXE_DATANONE		= 998	'--- EXE処理終了:データ無し
CONST P_CON_PHASE_MATH_EXE_ERROR		= 999	'--- EXE処理終了:エラー

CONST P_CON_MEISAI_SEARCH_KBN_ALL						= 0		'--- 全件
CONST P_CON_MEISAI_SEARCH_KBN_MIKENPIN_SIYOSUMAINASU	= 1		'--- 使用数ﾏｲﾅｽ
CONST P_CON_MEISAI_SEARCH_KBN_TANAOROSIMI				= 2		'--- 棚卸未実施
CONST P_CON_MEISAI_SEARCH_KBN_HACHUTEISEI				= 3		'--- 発注訂正

'発注分類
Const P_CON_HACCHUBUNRUI_TENPO                          = 0		'--- 0:店舗発注分類
Const P_CON_HACCHUBUNRUI_GYOTAI                         = 1		'--- 1:業態発注分類
%>
