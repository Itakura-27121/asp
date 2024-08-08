<!-- Rev 24.8.7 vbs_const.asp -->
<%
'************************************************************************
'*  ファイル名  : vbs_const.asp
'*  機能概要    : 共通グローバル変数宣言
'*  備考        : ★cssなどのバージョン更新は↑のRevのみ更新し、
'*              :   更新履歴には書かないようにすること。
'*  更新履歴    : Rev 14.10.30 画像ファイルパスを const_img.asp に分離 吉村
'*              : Rev 14.12.5  勤怠改修４次(G_CON_DL_PATTEN_COLUMNS_MAX：500→600) by 内田
'*              : Rev 14.12.19 プロトタイプ用にG_CON_RESULT_CODE_REPORT_SERVER_ERRORを追加 by 吉村
'*              : Rev 15.1.21  csSessionSetLogonDeviceを修正・D000-000019に対応 by 山村
'*              : Rev 15.3.13  COMMON_LTE_IE9_CSSを追加 by 吉村
'*              : Rev 15.5.12  csSessionSetLogonDeviceを修正・D000-000013に対応 by 安田
'*              : Rev 15.6.22  デバイス判定対応 by 樋野
'*              : Rev 15.8.27  G_CON_RESULT_CODE_NG_RETRY_POSSIBLEを追加およびデバイス判定部の修正 by 吉村
'*              : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 生産管理で用いる定数を追加 by 吉村
'*              : Rev 16.2.2   RecompileOption追加 by 吉村
'*              : Rev 16.2.4   選択無し表示ラベルの区分追加(OB) by 八太
'*              : Rev 16.8.31  TU_CSSを追加 by 佐藤
'*              : Rev 17.1.13  G_CON_HASU_SHORI_METHOD_XXXを追加 by 吉村
'*              : Rev 17.2.2   選択無し表示ラベルの区分追加(全ての部門) by 力久
'*              : Rev 17.2.6   選択無し表示ラベルの区分追加(メニューグループ、メニュー部門、メニュー分類、食材分類) by 森川
'*              : Rev 17.3.1   選択無し表示ラベルの区分追加(時間帯) by 吉村
'*              : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL ss_common.css更新対応 by 吉村
'*              : Rev 17.9.5   障害対応・ss_common.cssのRev 17.3.29の検索レイヤ用CSSを追加 by 吉村
'*              : Rev 17.10.6  G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHOを追加 by 鈴木
'*              : Rev 17.11.16 選択無し表示ラベルの区分追加(科目、配送パターン) by 吉村み
'*              : Rev 18.4.17  選択無し表示ラベルの区分追加(発注分類) by 吉村
'*              : Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'*              : Rev 19.10.25 タブレットでの説明レイヤの赤枠がはみ出ていたレイアウトバグの修正 by 小川
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） ss_common_tablet.css更新対応  by 川村
'*              : Rev 20.1.22  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） ss_common_smartphone.css更新対応  by 川村
'*              : Rev 20.2.5   No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） ss_common_smartphone.css更新対応  by 川村
'*              : Rev 21.7.14  【保守対応】2021年の特例措置祝日対応(help-6890) by tamura
'*              : Rev 21.10.27 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-1-1,3-1-2,3-2,7 ss_common.css更新対応 by 吉村
'*              : Rev 21.12.20 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'*              : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'*              : Rev 24.7.25  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************

'ポータルのシステムID
	Const SYS_PORTAL_ID_MYMENU	 = 0	'マイメニュー
	Const SYS_PORTAL_ID_URIAGE	 = 1	'売上
	Const SYS_PORTAL_ID_KINTAI	 = 2	'勤怠
	Const SYS_PORTAL_ID_ANSHIN	 = 3	'食の安心
	Const SYS_PORTAL_ID_ORDER	 = 4	'発注
	Const SYS_PORTAL_ID_SHIIRE	 = 5	'仕入
	Const SYS_PORTAL_ID_SHIFT	 = 6	'シフト
	Const SYS_PORTAL_ID_KOGUCHI	 = 7	'小口現金
	Const SYS_PORTAL_ID_ZAIKO	 = 8	'在庫
	Const SYS_PORTAL_ID_ORDER_SHIIRESAKI	 = 9	'仕入先発注
	Const SYS_PORTAL_ID_SEISAN_KANRI    	 = 10	'生産管理

'ポータルのシステムログイン者区分
	Const SYS_PORTAL_ID_LOGIN_KBN_NORMAL = 0	'通常
	Const SYS_PORTAL_ID_LOGIN_KBN_SEE	 = 1	'ｼﾞｰ
	Const SYS_PORTAL_ID_LOGIN_KBN_SOR	 = 2	'ｻﾞｰ
	Const SYS_PORTAL_ID_LOGIN_KBN_SVR	 = 3	'SVR

'デバイス種別（形状・OS）
	Const G_CON_DEVICE_PC				=	1	'PC
	Const G_CON_DEVICE_FEATURE_PHONE	=	2	'フィーチャー・フォン（一般携帯・ガラケー：判定未対応）
	Const G_CON_DEVICE_SMARTPHONE		=	4	'スマートフォン
	Const G_CON_DEVICE_TABLET			=	8	'タブレット
	Const G_CON_DEVICE_IOS				=  16	'iOS
	Const G_CON_DEVICE_ANDROID			=  32	'Android
	Const G_CON_DEVICE_WINMOBILE		=  64	'Windowsモバイル（判定未対応）
	Const G_CON_DEVICE_VX_100			= 128	'VX-100
'デバイス定数
	Const G_CON_DEVICE_IPHONE			=  20	'iPhone（＝4(スマートフォン)＋16（iOS））
	Const G_CON_DEVICE_IPAD				=  24	'iPad（＝8(タブレット)＋16（iOS））
	Const G_CON_DEVICE_ANDROID_PHONE	=  36	'Android携帯（＝4(スマートフォン)＋32（Android））
	Const G_CON_DEVICE_ANDROID_TABLET	=  40	'Androidタブレット（＝8(タブレット)＋32（Android））
	Const G_CON_DEVICE_ANDROID_VX_100	= 168	'VX-100（＝8(タブレット)＋32（Android）＋128(VX-100)）
	
'売上の検索条件での対象期間(年)の範囲
	Const URIAGE_YEARRANGE_INPUT	 = 1
	Const URIAGE_YEARRANGE_PREV		 = 2

'仕入れの検索条件での対象期間(年)の範囲
    Const SHIIRE_YEARRANGE_PREV = 2

'ダウンロードパターン設定にて、選択できる項目の項目数上限値
	Const G_CON_DL_PATTEN_COLUMNS_MAX	 = 600

'jQueryのバージョン指定用定数(vbs_html.aspに移動)
'	Const G_CON_VERSION4JQUERY_OLD			 = 0	'既存の古いバージョン（jquery-1.5.1）
'	Const G_CON_VERSION4JQUERY_IE8_PREVIOUS	 = 1	'IE8以前をサポートするバージョン（jquery-1.11.0）
'	Const G_CON_VERSION4JQUERY_IE9_ORLATER	 = 2	'IE9以降のバージョンバージョン（jquery-2.1.0）

'ParameterListのRecompileOption
	Const G_CON_RECOMPILE_NONE			=	0	'RECOMPILEなし
	Const G_CON_RECOMPILE_ANALYZE		=	1	'RECOMPILE要否を解析（デフォルト）
	Const G_CON_RECOMPILE_FORCE			=	2	'RECOMPILEあり

'セレクトボックス部品用・FCMode
	Const G_CON_FC_MODE_NORMAL	 = 0	'通常
	Const G_CON_FC_MODE_SEE		 = 1	'ｼﾞｰ(franchisee)
	Const G_CON_FC_MODE_SER		 = 2	'ｻﾞｰ(franchiser)
	Const G_CON_FC_MODE_SVR		 = 3	'SVR

'セレクトボックス部品用・マスタ参照区分
	Const G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION											= 0	'[M_企業選択]を参照
	Const G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI											= 1	'[M_企業仕入先]を参照
	Const G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO											= 2	'[M_仕入先営業所設定]を参照
	Const G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION									= 3	'[M_店舗仕入先選択]を参照
	Const G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO					= 4	'[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照
    Const G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO	= 5	'[M_企業仕入先]と[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照

	Const G_CON_MASTER_REFER_TYPE_MASTER	 = 1	'旧・互換のため残す・マスタ系用（M_企業仕入先を参照）
	Const G_CON_MASTER_REFER_TYPE_TRANS		 = 2	'旧・互換のため残す・実績系用（M_仕入先営業所設定を参照）

'セレクトボックス部品用・店舗区分
	Const G_CON_TENPO_KBN_TENPO			 = 0	'店舗
	Const G_CON_TENPO_KBN_TENPO_HONBU	 = 1	'店舗+本部
	Const G_CON_TENPO_KBN_TENPO_HAISOU	 = 2	'店舗+配送
	Const G_CON_TENPO_KBN_HONBU_HAISOU	 = 3	'本部+配送
	Const G_CON_TENPO_KBN_HAISOU		 = 4	'配送
	Const G_CON_TENPO_KBN_ALL			 = 9	'全て

'セレクトボックス部品用・先頭項目のラベル(※一部のセレクトボックスのみサポート)
	Const G_CON_NOSELECT_LABEL_TYPE_DEFAULT		            = 0	    'デフォルト（選択無し）
	Const G_CON_NOSELECT_LABEL_TYPE_SHITEINASHI	            = 1	    '指定無し
	Const G_CON_NOSELECT_LABEL_TYPE_KIHONHAISOU	            = 2	    '基本配送
	Const G_CON_NOSELECT_LABEL_TYPE_ALL_KIGYO	            = 3	    '全企業
	Const G_CON_NOSELECT_LABEL_TYPE_ALL_EIGYOSHO            = 4	    '全営業所
	Const G_CON_NOSELECT_LABEL_TYPE_BLANK		            = 5	    '(空白)
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_GYOTAI            = 6	    '全ての業態
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO             = 7	    '全ての店舗
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_CHIKU             = 8	    '全ての地区
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_DAIBUNRUI         = 9	    '全ての大分類
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_CHUBUNRUI         = 10	'全ての中分類
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_SHIIRESAKI        = 11	'全ての仕入先
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_EIGYOSHO          = 12	'全ての営業所
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO             = 13	'全ての企業
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_ORDERBOOK         = 14	'全てのオーダーブック
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_BUMON             = 15	'全ての部門
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_GROUP        = 16	'全てのメニューグループ
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_BUMON        = 17	'全てのメニュー部門
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_BUNRUI       = 18	'全てのメニュー分類
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_SHOKUZAIBUNRUI    = 19	'全ての食材大分類
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_TIME_ZONE         = 20	'全ての時間帯
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_KAMOKU            = 21	'全ての科目
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_HAISOU_PATTERN    = 22	'全ての配送パターン
    Const G_CON_NOSELECT_LABEL_TYPE_EVERY_HACCHU_BUNRUI     = 23	'全ての発注分類

'セレクトボックス部品用・連動種別(※一部のセレクトボックスのみサポート)
	Const G_CON_COUPLING_TYPE_SINGLE_FORM_ONLY	 = 0	'単一選択フォームアイテム限定（※デフォルト）
	Const G_CON_COUPLING_TYPE_ONE_VALUE_FILTER	 = 1	'単一値限定・マルチセレクトで複数選択時は"選択無し"(値0)選択と同一扱い
'	Const G_CON_COUPLING_TYPE_MULTI_VALUE_FILTER = 2	'複数値指定時も指定に従って連動（※未使用・定数名の案）

'セレクトボックス部品用・特殊値オプション(※一部のセレクトボックスのみサポート)
	Const G_CON_SPECIAL_VALUE_TYPE_DEFAULT		 = 0	'デフォルト（特殊値なし）
	Const G_CON_SPECIAL_VALUE_TYPE_999NOSELECT	 = 1	'最先頭項目に値=-999の"選択無し"を追加

'セレクトボックス部品用・仕入先ユーザ用の営業所セレクト特殊値
	Const G_CON_S_ALL_EIGYOSHO = "9999" '全ての営業所

'取扱区分(企業食材セレクトボックスなどで使用)
	Const G_CON_TORIATSUKAI_KUBUN_USABLE		 = 1	'使用中
	Const G_CON_TORIATSUKAI_KUBUN_DISCON		 = 2	'終了分
	Const G_CON_TORIATSUKAI_KUBUN_ALL			 = 9	'全件

'検索条件・コード指定ラジオボタン用・指定条件区分値
	Const G_CON_SHITEI_METHOD_VALUE				= 1		'値指定
	Const G_CON_SHITEI_METHOD_MULTIPLE			= 2		'複数指定
	Const G_CON_SHITEI_METHOD_PREFIX_SEARCH 	= 3		'前方一致
	Const G_CON_SHITEI_METHOD_RANGE				= 4		'範囲指定

'検索条件・名称指定ラジオボタン用・指定条件区分値
	Const G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH		= 1		'曖昧検索
	Const G_CON_NAME_SHITEI_METHOD_EXACT_MATCH		= 2		'完全一致
	Const G_CON_NAME_SHITEI_METHOD_FORWARD_MATCH 	= 3		'前方一致
	Const G_CON_NAME_SHITEI_METHOD_BACKWARD_MATCH	= 4		'後方一致

'端数処理方法(共通関数cfCalculateHasuByDigit用・VB.NetのCommonEnum.HasuShoriMethodと対応)
	Const G_CON_HASU_SHORI_METHOD_FLOOR		 = 0	'切捨て
	Const G_CON_HASU_SHORI_METHOD_ROUND		 = 1	'四捨五入
	Const G_CON_HASU_SHORI_METHOD_CEILING	 = 2	'切上げ
	Const G_CON_HASU_SHORI_METHOD_NONE		 = 9	'端数処理なし

'よくあるResultCode値（これ以外の結果コードは各画面で自由に）
	Const G_CON_RESULT_CODE_SUCCESSFUL			= 0		'成功
	Const G_CON_RESULT_CODE_NO_DATA				= 1		'データ無し
	Const G_CON_RESULT_CODE_DUPLICATE			= 2		'重複あり
	Const G_CON_RESULT_CODE_UPDATED_OTHER		= 3		'他ユーザ更新済
	Const G_CON_RESULT_CODE_REPORT_SERVER_ERROR = 4		'レポートサーバーエラー
	Const G_CON_RESULT_CODE_NG_RETRY_POSSIBLE	= 8888	'エラー（リトライ可能）
	Const G_CON_RESULT_CODE_NG					= 9999	'エラー
	
'国分受発注・食材コード無し時単位CD
	Const G_CON_TANNI_CODE_CASE		= 1        'ケース
	Const G_CON_TANNI_CODE_BARA		= 148      'バラ
	
'軽減税率関連

	'消費税計算方法区分
	Const G_CON_TAX_CALC_METHOD_KUBUN_EXCLUDE_TAX = 1       '税抜金額の積み上げ
	Const G_CON_TAX_CALC_METHOD_KUBUN_INCLUDE_TAX = 2       '税込金額の積み上げ

	'消費税率区分
	Const G_CON_TAXRATE_KUBUN_REDUCED  = 0          '軽減税率
	Const G_CON_TAXRATE_KUBUN_STANDARD = 1          '標準税率

    '適格請求書発行事業者登録番号出力区分
    Const G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING           = 0   '出力しない
    Const G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SEIKYUSHO         = 1   '請求書に出力
    Const G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SHIHARAI_TUCHISHO = 2   '支払通知書に出力
    Const G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOHIN_MEISAISHO   = 3   '納品明細書に出力

    '適格請求書仕入先登録番号の固定頭文字
    Const G_CON_CHAR_REGISTRATION_NUMBER_INITIAL = "T"

'税表示区分
    Const G_CON_TAX_HYOJI_KUBUN_INCLUDE = 1       '税込
	Const G_CON_TAX_HYOJI_KUBUN_EXCLUDE = 2       '税抜

'CommandTypeEnum
' 参考：<a href="http://msdn.microsoft.com/ja-jp/library/cc389765.aspx">http://msdn.microsoft.com/ja-jp/library/cc389765.aspx</a>
	Const adCmdUnspecified = -1		'コマンド タイプ引数を指定しません。
	Const adCmdText		   = 1		'CommandText をコマンド、またはストアドプロシージャ呼び出しの、文字列による定義として評価します。
	Const adCmdTable	   = 2		'CommandText を、列が内部で生成された SQL クエリによってすべて返されるテーブル名として評価します。
	Const adCmdStoredProc  = 4		'CommandText をストアド プロシージャ名として評価します。
	Const adCmdUnknown	   = 8		'既定値です。CommandText プロパティのコマンド タイプが不明であることを表します。
	Const adCmdFile		   = 256	'永続的に保存された Recordset のファイル名として CommandText を評価します。Recordset.Open または Requery でのみ使用されます。
	Const adCmdTableDirect = 512	'列がすべて返されるテーブル名として CommandText を評価します。Recordset.Open または Requery でのみ使用されます。Seek メソッドを使用するには、Recordset を adCmdTableDirect で開く必要があります。

'パラメータ化クエリ実行直後のエラーオブジェクトの情報
	Dim apErrNumber_Param			'Err.Number
	Dim apErrDescription_Param		'Err.Description
	Dim apErrSource_Param			'Err.Source

'項目説明管理機能用
	Dim apDescriptionAll
	Dim apDescriptionIdList
	Set apDescriptionIdList = Nothing
	'Set apDescriptionIdList = CreateObject("Scripting.Dictionary") 'CreateObjectは各画面で
	apDescriptionAll = False

'------------------------------------------------------
' JavaScript
'------------------------------------------------------
Dim CALENDER_JS			'カレンダーJavaScript

	CALENDER_JS = "../../../food/common_t/js_calender.js?Rev=21.7.14"	'カレンダーJavaScript

    If cfEqDeviceType(G_CON_DEVICE_IPAD) Then
 		'iPadログオン時
		CALENDER_JS = "../../../food/common_t/js_calender_smartphone.js?Rev=21.7.14"
    ElseIf cfEqDeviceType(G_CON_DEVICE_IPHONE) Then
		'iPhoneログオン時
		CALENDER_JS = "../../../food/common_t/js_calender_smartphone.js?Rev=21.7.14"
    ElseIf cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
        'Androidログオン時
        if cfEqDeviceType(G_CON_DEVICE_TABLET) Then
 			'タブレット
			CALENDER_JS = "../../../food/common_t/js_calender_smartphone.js?Rev=21.7.14"     
        Else
 			'スマートフォン
			CALENDER_JS = "../../../food/common_t/js_calender_smartphone.js?Rev=21.7.14"
        End If
    Else          
		'その他ログオン時
		'  必要に応じて上書き
	End If

'------------------------------------------------------
' スタイルシート
'------------------------------------------------------
Const COMMON_T_CSS_REVISION = "24.7.25"   '更新リビジョン

Dim COMMON_CSS			'共通用
Dim COMMON_LTE_IE9_CSS	'IE9以下共通用
Dim COMMON_SEARCH_CSS	'共通検索画面用
Dim TA_CSS				'売上管理機能用
Dim TB_CSS				'勤怠機能用
Dim TC_CSS				'生産管理用
Dim TF_CSS				'小口現金機能用
Dim TG_CSS				'在庫用
Dim TH_CSS				'発注用
Dim TJ_CSS				'業者_受注管理用
Dim TJ_TABRET_CSS		'業者_受注管理用(タブレット用)
Dim TJ_SMARTPHONE_CSS	'業者_受注管理用(スマートフォン用)
Dim TM_CSS				'マスタメンテ用
Dim TN_CSS				'仕入先発注用
Dim TS_CSS				'仕入用
Dim TU_CSS				'売掛用
Dim SF_CSS				'食の安心用
Dim INPUT_NUMBER_CSS	'数値入力用

	COMMON_CSS			= "../../../food/common_t/ss_common.css?Rev=" & COMMON_T_CSS_REVISION			'共通用
	COMMON_LTE_IE9_CSS	= "../../../food/common_t/ss_common_lteIE9.css?Rev=15.3.16"		'IE9以下共通用
	COMMON_SEARCH_CSS	= "../../../food/common_t/ss_common_search.css?Rev=14.3.20"		'共通検索画面用
	TA_CSS				= "../../../food/common_t/ss_ta.css?Rev=14.4.14"				'売上管理機能用
	TB_CSS				= "../../../food/common_t/ss_tb.css?Rev=14.4.14"				'勤怠機能用
	TC_CSS				= "../../../food/common_t/ss_tc.css?Rev=16.5.24"				'生産管理用
	TF_CSS				= "../../../food/common_t/ss_tf.css?Rev=22.12.22"				'小口現金機能用
	TG_CSS				= "../../../food/common_t/ss_tg.css?Rev=15.3.11"				'在庫用
	TH_CSS				= "../../../food/common_t/ss_th.css?Rev=14.4.14"				'発注用
	TJ_CSS				= "../../../food/common_t/ss_tj.css?Rev=14.4.14"				'業者_受注管理用
	TJ_TABRET_CSS		= "../../../food/common_t/ss_tj_tablet.css?Rev=11.12.07"		'業者_受注管理用(タブレット用)
	TJ_SMARTPHONE_CSS	= "../../../food/common_t/ss_tj_smartphone.css?Rev=11.12.07"	'業者_受注管理用(スマートフォン用)
	TM_CSS				= "../../../food/common_t/ss_tm.css?Rev=14.4.14"				'マスタメンテ用
	TN_CSS				= "../../../food/common_t/ss_tn.css?Rev=14.4.14"				'仕入先発注用
	TS_CSS				= "../../../food/common_t/ss_ts.css?Rev=14.4.14"				'仕入用
	TU_CSS				= "../../../food/common_t/ss_tu.css?Rev=14.8.1"				    '売掛用
	SF_CSS				= "../../../food/common_t/ss_sf.css?Rev=14.4.14"				'食の安心用
	INPUT_NUMBER_CSS	= "../../../food/common_t/ss_input_number.css?Rev 15.3.6"		'数値入力用
	'必要に応じて上書き
    If cfEqDeviceType(G_CON_DEVICE_IPAD) Then
		'iPad
		COMMON_CSS		  = "../../../food/common_t/ss_common_tablet.css?Rev=" & COMMON_T_CSS_REVISION
    ElseIf cfEqDeviceType(G_CON_DEVICE_IPHONE) Then
		'iPhone
		COMMON_CSS		  = "../../../food/common_t/ss_common_smartphone.css?Rev=" & COMMON_T_CSS_REVISION
		COMMON_SEARCH_CSS = "../../../food/common_t/ss_common_search_smartphone.css"
    ElseIf cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
        'Android
        if cfEqDeviceType(G_CON_DEVICE_TABLET) Then
			'タブレット
			COMMON_CSS		  = "../../../food/common_t/ss_common_tablet.css?Rev=" & COMMON_T_CSS_REVISION
        Else
			'スマートフォン
			COMMON_CSS		  = "../../../food/common_t/ss_common_smartphone.css?Rev=" & COMMON_T_CSS_REVISION
			COMMON_SEARCH_CSS = "../../../food/common_t/ss_common_search_smartphone.css"
        End If
	End If



'------------------------------------------------------
' 画像ファイルパスは images/const_img.asp に移動
'------------------------------------------------------
%>
<!--#INCLUDE FILE="images/const_img.asp"-->
