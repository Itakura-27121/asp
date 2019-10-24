<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 新規時導入ではないので、確認できた定数のみこのファイルに移動する
'*              : とりあえず、common_vbs.aspから移動
'*  更新履歴    : Rev 14.7.4 新規作成 by 吉村
'************************************************************************
'分岐できるように変数にする
Dim P_CON_CSS_thf390
	P_CON_CSS_thf390 = "../thf390/thf390.css?201407041524a"
	
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		P_CON_CSS_thf390 = "../thf390/thf390_tablet.css?201407041524a"
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		P_CON_CSS_thf390 = "../thf390/thf390_smartphone.css?201407041524a"
	End If

Const G_CON_IMG_ICON_COMMENT = "../thf390/image/comment.gif"

Const P_CON_IMG_ICON_HACCHUYOSOKUJIKKOU = "../thf390/images/hacchuyosokujikkou.gif"
Const P_CON_IMG_ICON_YOSOKUKEKKAHYOUJI  = "../thf390/images/yosokukekkahyouji.gif"

Const P_CON_HONBU = "THF390"
Const P_CON_PROGRAMCHKID = "THF39"	'プログラムIDチェック用文字列

Const P_CON_TITLE	= "週間発注必要数量算出"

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
%>
