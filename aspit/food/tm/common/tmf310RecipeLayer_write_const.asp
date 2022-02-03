<!-- tmf310RecipeLayer_write_const.asp -->
<%
'************************************************************************
'*  ファイル名  : tmf310RecipeLayer_write_const.asp
'*  機能概要    : 定数宣言
'*  備考        :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by ishikawa
'*              : Rev 22.2.2   No.262 廃棄入力、レシピメニューマスタ画面で不使用食材・半製品を非表示にしたい（s-1123） by 鈴木
'************************************************************************
Response.Charset = "Shift_JIS"

Dim apTMF310LayerintRecipePhase

Dim apUserAgent
Dim apVersionForJQuery

apUserAgent = Request.ServerVariables("HTTP_USER_AGENT")
If InStr(apUserAgent, "MSIE 6.0") > 0 Then
	apVersionForJQuery = G_CON_VERSION4JQUERY_IE8_PREVIOUS
ElseIf InStr(apUserAgent, "MSIE 7.0") > 0 And InStr(apUserAgent, "Trident/7.0") = 0 Then
	apVersionForJQuery = G_CON_VERSION4JQUERY_IE8_PREVIOUS
ElseIf InStr(apUserAgent, "MSIE 8.0") > 0 Then
	apVersionForJQuery = G_CON_VERSION4JQUERY_IE8_PREVIOUS
Else
	apVersionForJQuery = G_CON_VERSION4JQUERY_IE9_ORLATER
End If

Const P_CON_TMF310_LAYER_MAX_COUNT_DEFAULT = 10

'【処理モード】
'■■■明細画面用
Const P_CON_TMF310_LAYER_SHORI_MODE_MEISAI = 1							'メニューレシピ明細(検索画面)
Const P_CON_TMF310_LAYER_SHORI_MODE_MEISAI_GYOTAITENPO = 2				'業態/店舗明細画面
Const P_CON_TMF310_LAYER_SHORI_MODE_MEISAI_MULTI = 3						'メニュー明細画面（複数）
Const P_CON_TMF310_LAYER_SHORI_MODE_MEISAI_TANITU = 4					'メニュー明細画面（単一）
'Const P_CON_TMF310_LAYER_SHORI_MODE_MEISAI_GENKAKOUSHIN = 5				'原価更新
Const P_CON_TMF310_LAYER_SHORI_MODE_MEISAI_SYOKUZAICHANGE = 6			'レシピ変更食材選択
Const P_CON_TMF310_LAYER_SHORI_MODE_MEISAI_SYOKUZAICHANGE_UPDATE = 7		'レシピ変更食材選択(更新)
Const P_CON_TMF310_LAYER_SHORI_MODE_MEISAI_RECIPEUPDATE = 8				'レシピ更新

Const P_CON_TMF310_LAYER_SHORI_MODE_MEISAI_TRANSITION_GYOTAITENPO = 12	'メニュー明細遷移画面（業態/店舗）
Const P_CON_TMF310_LAYER_SHORI_MODE_MEISAI_TRANSITION_TANITU = 10		'メニュー明細遷移画面（単一）
Const P_CON_TMF310_LAYER_SHORI_MODE_MEISAI_TRANSITION_MULTI = 11			'メニュー明細遷移画面（複数）
Const P_CON_TMF310_LAYER_SHORI_MODE_MEISAI_GENKAKOUSHIN_TANITU = 14		'原価更新（単一）
Const P_CON_TMF310_LAYER_SHORI_MODE_MEISAI_GENKAKOUSHIN_MULTI = 15		'原価更新（複数）
Const P_CON_TMF310_LAYER_SHORI_MODE_MEISAI_GENKAKOUSHIN_GYOTAITENPO = 16	'原価更新（業態/店舗）

Const P_CON_TMF310_LAYER_SHORI_MODE_MEISAIPHASE_GYOTAITENPO = 0			'メニュー明細遷移画面（業態/店舗）
Const P_CON_TMF310_LAYER_SHORI_MODE_MEISAIPHASE_TANITU = 1				'メニュー明細遷移画面（単一）
Const P_CON_TMF310_LAYER_SHORI_MODE_MEISAIPHASE_MULTI = 2				'メニュー明細遷移画面（複数）

'■■■レシピ瀬鄭画面用
Const P_CON_TMF310_LAYER_SHORI_MODE_RECIPE_SETTEI = 1					'レシピ設定画面(初期表示)
Const P_CON_TMF310_LAYER_SHORI_MODE_RECIPE_SYOKUZAI_SEARCH = 2			'レシピ設定画面(食材検索)
Const P_CON_TMF310_LAYER_SHORI_MODE_RECIPE_UPDATE = 3					'レシピ設定画面(更新)

Const P_CON_TMF310_LAYER_SHORI_MODE_MENU = 0							'メニューレシピ明細
Const P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN = 1						'半製品レシピ明細

Const P_CON_TMF310_LAYER_HANSEIHIN_RECIPE_SETTEI_TANI_KIGYO = 0			'半製品レシピ単位（企業）
Const P_CON_TMF310_LAYER_HANSEIHIN_RECIPE_SETTEI_TANI_TENPO = 1			'半製品レシピ単位（店舗）

'■■■食材検索ウィンドウ
Const P_CON_TMF310_LAYER_SYOKUZAI_POP_MODE_KENSAKU = 1					'食材検索ウィンドウ(初期表示)
Const P_CON_TMF310_LAYER_SYOKUZAI_POP_MODE_MEISAI = 2					'食材検索ウィンドウ(明細表示)
Const P_CON_TMF310_LAYER_SYOKUZAI_POP_MODE_MEISAI_TRANSITION = 3			'食材検索ウィンドウ(遷移時明細表示)
Const P_CON_TMF310_LAYER_SYOKUZAI_POP_MODE_TANITU_SEARCH = 4				'レシピ設定画面食材検索テキストより遷移
Const P_CON_TMF310_LAYER_SYOKUZAI_POP_MODE_SYOKUZAICHANGE = 5			'食材変更画面より検索
Const P_CON_TMF310_LAYER_SYOKUZAI_POP_MODE_SYOKUZAICHANGE_INITIAL = 7	'食材変更画面初期表示変更前食材セット

Const P_CON_TMF310_LAYER_SYOKUZAI_POP_HYOJIKBN_SYOKUZAISITEI = 0			'食材検索画面表示区分(初期検索画面検索)
Const P_CON_TMF310_LAYER_SYOKUZAI_POP_HYOJIKBN_RECIPE = 1				'食材検索画面表示区分(レシピ設定画面検索)
Const P_CON_TMF310_LAYER_SYOKUZAI_POP_HYOJIKBN_CHANGEBEFORE = 2			'食材検索画面表示区分(食材変更画面変更前検索)
Const P_CON_TMF310_LAYER_SYOKUZAI_POP_HYOJIKBN_CHANGEAFTER = 3			'食材検索画面表示区分(食材変更画面変更後検索)


'■■■アップロード
Const P_CON_TMF310_LAYER_SHORI_MODE_UPLOAD = 0							'アップロード初期画面
Const P_CON_TMF310_LAYER_SHORI_MODE_UPLOAD_HISTORY = 1					'アップロード履歴画面
'■■■添付資料
Const P_CON_TMF310_LAYER_SHORI_MODE_ATTACHE = "0"						'添付資料初期画面
Const P_CON_TMF310_LAYER_SHORI_MODE_ATTACHE_DOWNLOAD = "1"				'添付資料ダウンロード画面
Const P_CON_TMF310_LAYER_SHORI_MODE_SYOHIN_INFO_DOWNLOAD = "2"			'商品情報ダウンロード処理
Const P_CON_TMF310_LAYER_SHORI_MODE_ATTACHE_DELETE = "3"					'添付資料削除処理

Const P_CON_TMF310_LAYER_INS_UPD_DEL = 1									'InsLog用処理区分(登録・更新・削除)

'検索区分(コード)
Const P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_SINGLE  = 1	'値指定
Const P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_MULTI   = 2	'複数指定
Const P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_FORWARD = 3	'前方一致
Const P_CON_TMF310_LAYER_SEARCH_KUBUN_CODE_RANGE   = 4	'範囲指定

'メニューコード検索複数指定可能件数
Const P_CON_TMF310_LAYER_MAX_MENU_CODE_MULTIPLE = 500

'検索区分(テキスト)
Const P_CON_TMF310_LAYER_SEARCH_KUBUN_TEXT_AND  = 1	'AND
Const P_CON_TMF310_LAYER_SEARCH_KUBUN_TEXT_OR   = 2	'OR
Const P_CON_TMF310_LAYER_SEARCH_KUBUN_TEXT_NONE = 3	'含まない

'検索区分(取扱食材)
Const P_CON_TMF310_LAYER_SEARCH_KUBUN_HANDLING_ON  = 1	'取扱中
Const P_CON_TMF310_LAYER_SEARCH_KUBUN_HANDLING_ALL = 2	'全て
Const P_CON_TMF310_LAYER_SEARCH_KUBUN_HANDLING_OFF = 3	'取扱終了

'明細単位
Const P_CON_TMF310_LAYER_MENUTANI_GYOTAITENPO = 1	'業態/店舗
Const P_CON_TMF310_LAYER_MENUTANI_GYOTAI = 2			'業態
Const P_CON_TMF310_LAYER_MENUTANI_TENPO = 3			'店舗
'使用ﾒﾆｭｰ
Const P_CON_TMF310_LAYER_GYOTAIMENU = 0				'業態ﾒﾆｭｰ
Const P_CON_TMF310_LAYER_TENPOMENU = 1				'店舗ﾒﾆｭｰ

Const P_CON_TMF310_LAYER_HANSEIHIN_RECIPETANI_KIGYO = 0	'企業
Const P_CON_TMF310_LAYER_HANSEIHIN_RECIPETANI_TENPO = 1	'店舗

'レシピ区分
Const P_CON_TMF310_LAYER_RECIPEKBN_GYOTAI           = 0 '業態
Const P_CON_TMF310_LAYER_RECIPEKBN_GYOTAITENPO      = 1 '業態/店舗
Const P_CON_TMF310_LAYER_RECIPEKBN_TENPO            = 2 '店舗
Const P_CON_TMF310_LAYER_RECIPEKBN_KIGYO            = 3 '企業
Const P_CON_TMF310_LAYER_RECIPEKBN_HANSEIHIN_TENPO  = 4 '半製品:店舗


'新旧区分
Const P_CON_TMF310_LAYER_RECIPE_COMMON = 0		'共通（新旧区分）
Const P_CON_TMF310_LAYER_RECIPE_NEW = 2			'新（新旧区分）

'【ガイダンス識別ID】
Const P_CON_TMF310_LAYER_GUIDANCE_FIRST								=    0	'初期表示（未選択）
Const P_CON_TMF310_LAYER_GUIDANCE_MEISAITANI							=    1	'明細単位
Const P_CON_TMF310_LAYER_GUIDANCE_GYOTAI								=    2	'業態名
Const P_CON_TMF310_LAYER_GUIDANCE_TENPO								=    3	'店舗名
Const P_CON_TMF310_LAYER_GUIDANCE_MENUTYUSYUTUJOKEN					=    10	'ﾒﾆｭｰ抽出条件
Const P_CON_TMF310_LAYER_GUIDANCE_MENUGROUP							=    11	'ﾒﾆｭｰｸﾞﾙｰﾌﾟ
Const P_CON_TMF310_LAYER_GUIDANCE_MENUBUMON							=    12	'ﾒﾆｭｰ部門
Const P_CON_TMF310_LAYER_GUIDANCE_MENUBUNRUI1						=    13	'ﾒﾆｭｰ分類1
Const P_CON_TMF310_LAYER_GUIDANCE_MENUBUNRUI2						=    14	'ﾒﾆｭｰ分類2
Const P_CON_TMF310_LAYER_GUIDANCE_MENUCODE							=    15	'ﾒﾆｭｰｺｰﾄﾞ
Const P_CON_TMF310_LAYER_GUIDANCE_MENUMEISYO							=    16	'ﾒﾆｭｰ名称
Const P_CON_TMF310_LAYER_GUIDANCE_TAISYOBI							=    17	'対象日
Const P_CON_TMF310_LAYER_GUIDANCE_SYOKUZAISITEI						=    21	'食材指定
Const P_CON_TMF310_LAYER_GUIDANCE_SYOKUZAICODE						=    22	'食材ｺｰﾄﾞ
Const P_CON_TMF310_LAYER_GUIDANCE_SYOKUZAIMEISYO						=    23	'食材名称
Const P_CON_TMF310_LAYER_GUIDANCE_FINISH								=   99	'最終表示

Const P_CON_TMF310_LAYER_GUIDANCE_HANSEIHIN_FIRST					=    0	'初期表示（未選択）
Const P_CON_TMF310_LAYER_GUIDANCE_HANSEIHIN_RECIPETANI				=    1	'レシピ単位
Const P_CON_TMF310_LAYER_GUIDANCE_HANSEIHIN_TENPO					=    2	'店舗名
Const P_CON_TMF310_LAYER_GUIDANCE_HANSEIHIN_TYUSYUTUJOKEN			=    10	'半製品抽出条件
Const P_CON_TMF310_LAYER_GUIDANCE_HANSEIHIN_CODE						=    11	'ｺｰﾄﾞ
Const P_CON_TMF310_LAYER_GUIDANCE_HANSEIHIN_MEISYO					=    12	'名称
Const P_CON_TMF310_LAYER_GUIDANCE_HANSEIHIN_TAISYOBI					=    13	'対象日
Const P_CON_TMF310_LAYER_GUIDANCE_HANSEIHIN_DAIBUNRUI				=    14	'大分類
Const P_CON_TMF310_LAYER_GUIDANCE_HANSEIHIN_CHUBUNRUI				=    15	'中分類
Const P_CON_TMF310_LAYER_GUIDANCE_HANSEIHIN_HAISOBUMON				=    16	'配送部門
Const P_CON_TMF310_LAYER_GUIDANCE_HANSEIHIN_SYOKUZAISITEI			=    21	'食材指定
Const P_CON_TMF310_LAYER_GUIDANCE_HANSEIHIN_SYOKUZAICODE				=    22	'食材ｺｰﾄﾞ
Const P_CON_TMF310_LAYER_GUIDANCE_HANSEIHIN_SYOKUZAIMEISYO			=    23	'食材名称

'【区分値】
'検索条件
Const P_CON_TMF310_LAYER_MEISAI_KENSAKU_SUCCESS = 1	'処理成功
Const P_CON_TMF310_LAYER_MEISAI_KENSAKU_NONE    = 2	'データ無し
Const P_CON_TMF310_LAYER_MEISAI_KENSAKU_ERROR   = 3	'処理エラー


'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_TMF310_LAYER_AJAX_TIMEOUT = 150000


'【画像パス】
'コマンドボタン
Const P_CON_TMF310_LAYER_IMG_CMD_MENURECIPE		= "../tmf310/images/MenuRecipe.gif"			'メニューレシピ
Const P_CON_TMF310_LAYER_IMG_CMD_HANSEIHINRECIPE = "../tmf310/images/HanseihinRecipe.gif"	'半製品レシピ
Const P_CON_TMF310_LAYER_IMG_CMD_SYOKUZAIHENKO	= "../tmf310/images/SyokuzaiChange.gif"		'食材指定変更
Const P_CON_TMF310_LAYER_IMG_CMD_GENKAKOUSHIN	= "../tmf310/images/GenkaKoushin.gif"		'原価更新

Const P_CON_TMF310_LAYER_IMG_ARROW				= "../tmf310/images/syokuzaichangearrow.gif"'矢印

'明細画面

'レシピ設定画面
'食材変更画面
Const P_CON_TMF310_LAYER_IMG_BTN_ATTACHECONFIG   = "../../../food/tm/tmf310/images/btn_attacheconfig.gif"		'添付資料
Const P_CON_TMF310_LAYER_IMG_BTN_SYOHININFODL    = "../../../food/tm/tmf310/images/btn_syohininfo_DL.gif"		'商品情報ダウンロード(添付資料)
Const P_CON_TMF310_LAYER_IMG_BTN_ATTACHEDL       = "../../../food/tm/tmf310/images/btn_attache_DL.gif"			'添付ダウンロード(添付資料)
Const P_CON_TMF310_LAYER_IMG_BTN_REGIST          = "../../../food/tm/tmf310/images/btn_regist.gif"				'登録(添付資料)
Const P_CON_TMF310_LAYER_IMG_BTN_CONFIG			 = "../../../food/tm/tmf310/images/btn_config.gif"				'設定(明細画面)
Const P_CON_TMF310_LAYER_IMG_BTN_DETAILCONFIG    = "../../../food/tm/tmf310/images/btn_detailconfig.gif"		'詳細設定(明細画面)
Const P_CON_TMF310_LAYER_IMG_BTN_ALLDELETE		 = "../../../food/tm/tmf310/images/btn_alldelete_yellow.gif"	'全削除(レシピ設定画面)
Const P_CON_TMF310_LAYER_IMG_BTN_MAXIMIZE_BLACK	 = "../../../food/tm/tmf310/images/btn_maximize_black.gif"		'最大化(黒色)
Const P_CON_TMF310_LAYER_IMG_BTN_MINIMIZE_BLACK	 = "../../../food/tm/tmf310/images/btn_minimize_black.gif"		'最小化(黒色)
Const P_CON_TMF310_LAYER_IMG_BTN_OPENTMFK20	     = "../../../food/tm/tmf310/images/btn_open_tmfk20.gif"		    '食材設定画面遷移用

'[M_ﾚｼﾋﾟ基本設定]
'調理工程表使用区分
Const P_CON_TMF310_LAYER_COOKPROCESS_TABLE_USE_KBN_NOT_USE = 0
Const P_CON_TMF310_LAYER_COOKPROCESS_TABLE_USE_KBN_USE = 1

'ﾒﾆｭｰ使用ﾌﾗｸﾞ(0:業態ﾒﾆｭｰ 1:店舗ﾒﾆｭｰ 9:未定(業態/店舗 使用しないが仮))
Const P_CON_TMF310_LAYER_MENU_SIYO_FLG_GYOTAI       = 0
Const P_CON_TMF310_LAYER_MENU_SIYO_FLG_TENPO        = 1
Const P_CON_TMF310_LAYER_MENU_SIYO_FLG_NOT_DECIDE   = 9

'業態店舗からの遷移フラグ 0:遷移なし 1:遷移あり (店舗CDを表示順としてみるのかの判断)
Const P_CON_TMF310_LAYER_GYOTAI_TENPO_SENI_FLG_SENI     = 0
Const P_CON_TMF310_LAYER_GYOTAI_TENPO_SENI_FLG_NOT_SENI = 1

%>
