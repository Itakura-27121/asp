<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.8.6 新規作成 by 原田
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "振替目的マスタ"	'ブラウザのタイトルバーに表示されるタイトル
Const P_CON_TITLE_LAYER   = "振替目的"		'レイヤーのタイトルバーに表示されるタイトル

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))

'【店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)】
Const P_CON_TENPOKBN    = 9				'全て

'【FC区分(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)】
Const P_CON_FCKBN       = 0				'通常

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 5

'【画像パス】
Const IMG_ADD = 		"../../../food/common_t/images/button/SubAddition.gif"	'追加
Const IMG_SETTING  = 	"../../../food/common_t/images/button/PdfSettei.gif"	'設定
Const IMG_DElETE  = 	"../../../food/common_t/images/button/SubDelete.gif"	'削除
Const IMG_UPDATE = 		"../../../food/common_t/images/button/SubUpdate.gif"	'更新
Const IMG_INSERT = 		"../../../food/common_t/images/button/SubInsert.gif"	'登録

'【コマンド(0:登録、1:更新、 2:削除】
Const P_CON_LAYER_MODE_INSERT  = 0 '追加
Const P_CON_LAYER_MODE_UPDATE  = 1 '設定
Const P_CON_LAYER_MODE_DELETE  = 2 '削除

'【L_ログ引数】
Const P_CON_INS_UPD_DEL = 1

'【明細列】
Const P_CON_COL_LAYER_MOKUTEKI_CD        = 0		'振替目的CD
Const P_CON_COL_LAYER_MOKUTEKI_NAME      = 1		'振替目的
Const P_CON_COL_LAYER_KAMOKU_SEIGYO      = 2		'振替先科目制御
Const P_CON_COL_LAYER_KAMOKU_CD          = 3		'振替先科目CD
Const P_CON_COL_LAYER_TENPOBUMON_SEIGYO  = 4		'振替先店舗部門制御
Const P_CON_COL_LAYER_TENPO_CD           = 5		'振替先店舗CD
Const P_CON_COL_LAYER_BUMON_CD           = 6		'振替先部門CD
Const P_CON_COL_LAYER_SHIYOU_SEIGYO      = 7		'振替目的使用制御
Const P_CON_COL_LAYER_TENPO_HYOJIJYUN    = 8		'振替先店舗CD表示順

'【ラジオボタン（振替先科目制御）】
Const P_CON_RDO_KAMOKU_ARI          = 0		'振替先科目制御（科目変更有り）
Const P_CON_RDO_KAMOKU_NASHI        = 1		'振替先科目制御（科目変更無し）

'【ラジオボタン（振替先店舗部門制御）】
Const P_CON_RDO_TENPOBUMON_ARI          = 0		'振替先店舗部門制御（入力有り）
Const P_CON_RDO_TENPOBUMON_KOTEI        = 1		'振替先店舗部門制御（入力有り（固定））
Const P_CON_RDO_TENPOBUMON_NASHI        = 2		'振替先店舗部門制御（入力無し（自店舗自部門））

'【ラジオボタン（振替目的使用制御）】
Const P_CON_RDO_SHIYOU_HONBUTENPO     = 0		'振替目的使用制御（本部・店舗で使用）
Const P_CON_RDO_SHIYOU_HONBU          = 1		'振替目的使用制御（本部のみ使用）
Const P_CON_RDO_SHIYOU_TENPO          = 2		'振替目的使用制御（本部のみ使用）

'【棚卸実施区分】
Const P_CON_TANAOROSHI_BUMON          = 1		'部門単位
Const P_CON_TANAOROSHI_TENPO          = 2		'店舗単位


'【エラー定数】
Const P_CON_NO_EXIST_KIGYO      = 1		'企業
Const P_CON_NO_EXIST_TENPO      = 2		'店舗
Const P_CON_NO_EXIST_BUMON      = 3		'部門
Const P_CON_NO_EXIST_KAMOKU     = 4		'科目
Const P_CON_NO_EXIST_HURIKAE    = 5		'振替目的
Const P_CON_INSERT_ERROR        = 7		'既に登録されている
Const P_CON_UPDATE_ERROR        = 8		'未登録
Const P_CON_NG_ERROR            = 99	'不明なエラー
%>