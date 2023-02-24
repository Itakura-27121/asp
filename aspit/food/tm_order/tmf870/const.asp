<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正等) by 森川
'*              : Rev 22.9.29 No.339 配送締時間設定へのアラート機能追加 by 村山
'************************************************************************

'【移行判定制御フラグ】
'  フラグがTrueの場合、新受発注に移行しているかの判定を行います。
'  フラグがFalseの場合、新受発注移行前企業と同様の動作となります。
Dim apblnConst_IkoSeigyo
'apblnConst_IkoSeigyo = False
apblnConst_IkoSeigyo = True

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = false
'apblnConst_DebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "配送・締時間設定(基本)"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle_Title

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13002	'サブタイトルID
Const P_CON_SUB_TITLE_NO = 0	    'サブタイトル枝番
Dim apstrTitle_SubTitle

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION（M_企業選択を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI（M_企業仕入先を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO（M_仕入先営業所設定を参照）
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = False

'【ログオン仕入先CD】
Dim aplngLogonShiiresakiCd
aplngLogonShiiresakiCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン店舗CD】
Dim aplngTenpoCd
aplngTenpoCd	= cfTryCLng(Trim(Session("wk_BrcCD")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))

'【店舗区分】
'0:G_CON_TENPO_KBN_TENPO（店舗）
'1:G_CON_TENPO_KBN_TENPO_HONBU（店舗+本部）
'2:G_CON_TENPO_KBN_TENPO_HAISOU（店舗+配送）
'3:G_CON_TENPO_KBN_HONBU_HAISOU（本部+配送）
'4:G_CON_TENPO_KBN_HAISOU（配送）
'9:G_CON_TENPO_KBN_ALL（全て）
'※店舗関連共通部品の未使用時は不要
Dim apintTenpoKbn
apintTenpoKbn = G_CON_TENPO_KBN_ALL

Const P_CON_MEISAI_RESULT_SUCCESS		    = 1	'処理成功
Const P_CON_MEISAI_RESULT_DATA_NONE		    = 2	'データ無し
Const P_CON_MEISAI_RESULT_ERROR			    = 3	'処理エラー
Const P_CON_MEISAI_RESULT_NOT_UPDATE        = 4 '登録・更新不可先（複写時確認NG）
Const P_CON_MEISAI_RESULT_NO_COMMON         = 5 '通常配送設定なし

'【処理モード】
Const P_CON_SHORI_MODE_MEISAI	    = 1	'明細検索・表示画面表示
Const P_CON_SHORI_MODE_COPY	        = 2	'複写登録

'【区分値】
'表示条件1
Const P_CON_KOBETU_ONLY = 1	    '個別設定の登録データのみ表示
Const P_CON_KOBETU_ALL  = 2	    '全て表示
'表示条件2
Const P_CON_JYOUI_ON    = 1	    '上位の設定情報を表示する（上位設定に準拠する場合）
Const P_CON_JYOUI_OFF   = 2	    '上位の設定情報を表示しない
'表示条件3
Const P_CON_TORIHIKI_ONLY = 1	'取引のある店舗データのみ表示
Const P_CON_TORIHIKI_ALL  = 2	'全て表示
'検索条件（検索・レイヤー表示時に使用）
Const P_CON_KENSAKU_HAISO = 1	'配送
Const P_CON_KENSAKU_SHIME = 2	'締時間
'祝祭日休業設定
Const P_CON_HOLIDAY_ON = 0	    '通常
Const P_CON_HOLIDAY_OFF = 1	    '休日

'企業・営業所・店舗区分
Const P_CON_KBN_KIGYO       = 1	    '企業
Const P_CON_KBN_EIGYOSHO    = 2	    '営業所
Const P_CON_KBN_TENPO       = 3	    '店舗
Const P_CON_KBN_CD_SHITEI   = 4	    'CD指定（同じ階層のものを取得）
Const P_CON_KBN_JOUI_NONE   = 99    '上位設定なし

'表示情報
Const P_CON_TUJYO_HAISO = 1	    '通常受注(通常配送)
Const P_CON_TUIKA_HAISO = 2	    '即受け追加受注(追加配送)

'配送締区分（更新・確認時に使用）
Const P_CON_HAISOSHIME_KBN_HAISO        = 1    '配送
Const P_CON_HAISOSHIME_KBN_SHIMEJIKAN   = 2    '締時間

'Update処理区分(xintDelUpdFlg)
Const P_CON_MODIFY_FLG_UPDATE           = 0     '更新処理
Const P_CON_MODIFY_FLG_DELETE           = 1     '個別設定削除処理

'ピッキング日存在フラグ（通常配送と追加配送のピッキング設定の比較に使用）
Const P_CON_PICKING_SETTEI_NONE         = 0     'ピッキング設定無し
Const P_CON_PICKING_SETTEI_EXIST        = 1     'ピッキング設定有り
Const P_CON_PICKING_DATA_NONE           = 2     '対象データ無し（チェックは行わない）

'配下店舗or営業所の締時間・納品日取得SQLのインデックス
Const P_CON_HAIKA_DATA_SHIMETIME_1      = 3     '-- 締時間1
Const P_CON_HAIKA_DATA_SHIMETIME_7      = 9     '-- 締時間7
Const P_CON_HAIKA_DATA_LEADTIME_1       = 10    '-- 納品日1
Const P_CON_HAIKA_DATA_LEADTIME_7       = 16    '-- 納品日7

'営業所レイヤー選択時の配下店舗存在フラグ
Const P_CON_HAIKA_TENPO_FLG             = 17    '営業所設定レイヤー使用時に店舗の上位営業所存在チェック

'【列INDEX】
'-- 明細結果一覧データ
Const P_CON_COL_KBN 			        = 0		    '-- 区分
Const P_CON_COL_KIGYO_CD		        = 1		    '-- 企業CD
Const P_CON_COL_EIGYOSHO_CD		        = 2		    '-- 営業所CD
Const P_CON_COL_TENPO_CD		        = 3		    '-- 店舗CD
Const P_CON_COL_COM_CD  		        = 4		    '-- コード
Const P_CON_COL_COM_NM			        = 5		    '-- 名称
Const P_CON_COL_JYOUI_NM	            = 6		    '-- 上位名称
Const P_CON_COL_S_EIGYOSHO_CD           = 7		    '-- 仕入先営業所CD
Const P_CON_COL_JYOUI_KIGYO_NM	        = 8		    '-- 上位企業名称
Const P_CON_COL_NOHINBI_1		        = 9		    '-- 納品日1
Const P_CON_COL_NOHINBI_2		        = 10	    '-- 納品日2
Const P_CON_COL_NOHINBI_3 		        = 11	    '-- 納品日3
Const P_CON_COL_NOHINBI_4  		        = 12		'-- 納品日4
Const P_CON_COL_NOHINBI_5  		        = 13		'-- 納品日5
Const P_CON_COL_NOHINBI_6  		        = 14		'-- 納品日6
Const P_CON_COL_NOHINBI_7 		        = 15		'-- 納品日7
Const P_CON_COL_PICKINGBI_1		        = 16	    '-- ピッキング日1
Const P_CON_COL_PICKINGBI_2		        = 17	    '-- ピッキング日2
Const P_CON_COL_PICKINGBI_3 	        = 18	    '-- ピッキング日3
Const P_CON_COL_PICKINGBI_4  	        = 19	    '-- ピッキング日4
Const P_CON_COL_PICKINGBI_5  	        = 20		'-- ピッキング日5
Const P_CON_COL_PICKINGBI_6  	        = 21		'-- ピッキング日6
Const P_CON_COL_PICKINGBI_7 	        = 22		'-- ピッキング日7
Const P_CON_COL_SHIMEJIKAN_1	        = 23	    '-- 締時間1
Const P_CON_COL_SHIMEJIKAN_2	        = 24	    '-- 締時間2
Const P_CON_COL_SHIMEJIKAN_3 	        = 25	    '-- 締時間3
Const P_CON_COL_SHIMEJIKAN_4  	        = 26	    '-- 締時間4
Const P_CON_COL_SHIMEJIKAN_5      	    = 27		'-- 締時間5
Const P_CON_COL_SHIMEJIKAN_6  	        = 28		'-- 締時間6
Const P_CON_COL_SHIMEJIKAN_7 	        = 29		'-- 締時間7
Const P_CON_COL_KOBETUSETTEI_FLG 	    = 30	    '-- 個別設定フラグ
Const P_CON_COL_PICKING_FLG 	        = 31	    '-- ピッキングフラグ
Const P_CON_COL_HOLIDAY_HAISO_FLG       = 32	    '-- 配送休日設定フラグ
Const P_CON_COL_TUIKA_KOBETU_FLG 	    = 33	    '-- 個別設定フラグ(追加配送)
Const P_CON_COL_TUIKA_ENABLEKIGYO_FLG 	= 34	    '-- 追加配送設定可能企業ﾌﾗｸﾞ
Const P_CON_COL_PICKING_KBN_COMPARE 	= 35	    '-- 比較先のピッキング設定区分（※複写・配送設定検索時のみ使用）

'-- 明細結果一覧データ(休日配送設定)
Const P_CON_COL_HD_KIGYO_CD		    = 0		    '-- 企業CD
Const P_CON_COL_HD_SHIIRESAKI_CD    = 1		    '-- 仕入先CD
Const P_CON_COL_HD_EIGYOSHO_CD	    = 2		    '-- 営業所CD
Const P_CON_COL_HD_TENPO_CD		    = 3		    '-- 店舗CD
Const P_CON_COL_HD_HAISO_PATTERN_CD = 4		    '-- 配送パターン
Const P_CON_COL_HD_WEEK			    = 5		    '-- 第何週
Const P_CON_COL_HD_YOBI			    = 6		    '-- 曜日

'-- 設定登録データ(レイヤー)
Const P_CON_COL_L_NOHINBI_1		    = 0		    '-- 納品日1
Const P_CON_COL_L_NOHINBI_2		    = 1	        '-- 納品日2
Const P_CON_COL_L_NOHINBI_3 		= 2	        '-- 納品日3
Const P_CON_COL_L_NOHINBI_4  		= 3		    '-- 納品日4
Const P_CON_COL_L_NOHINBI_5  	    = 4 		'-- 納品日5
Const P_CON_COL_L_NOHINBI_6 	    = 5	    	'-- 納品日6
Const P_CON_COL_L_NOHINBI_7		    = 6		    '-- 納品日7
Const P_CON_COL_L_PICKINGBI_1		= 7 	    '-- ピッキング日1
Const P_CON_COL_L_PICKINGBI_2	    = 8	        '-- ピッキング日2
Const P_CON_COL_L_PICKINGBI_3 	    = 9	        '-- ピッキング日3
Const P_CON_COL_L_PICKINGBI_4  	    = 10	    '-- ピッキング日4
Const P_CON_COL_L_PICKINGBI_5  	    = 11		'-- ピッキング日5
Const P_CON_COL_L_PICKINGBI_6  	    = 12		'-- ピッキング日6
Const P_CON_COL_L_PICKINGBI_7 	    = 13		'-- ピッキング日7
Const P_CON_COL_L_SHIMEJIKAN_1	    = 14	    '-- 締時間1
Const P_CON_COL_L_SHIMEJIKAN_2	    = 15	    '-- 締時間2
Const P_CON_COL_L_SHIMEJIKAN_3 	    = 16	    '-- 締時間3
Const P_CON_COL_L_SHIMEJIKAN_4  	= 17	    '-- 締時間4
Const P_CON_COL_L_SHIMEJIKAN_5  	= 18		'-- 締時間5
Const P_CON_COL_L_SHIMEJIKAN_6	    = 19		'-- 締時間6
Const P_CON_COL_L_SHIMEJIKAN_7 	    = 20		'-- 締時間7
Const P_CON_COL_L_HOLIDAY    	    = 21		'-- 祝祭日休業設定

'--休日配送設定データ(レイヤー)
Const P_CON_COL_L_HD_WEEK			= 0		    '-- 第何週
Const P_CON_COL_L_HD_YOBI		    = 1		    '-- 曜日

'--締時間データ(レイヤー)
Const P_CON_COL_L_SHIME_SHIIRESAKI_CD   = 0	        '-- 仕入先CD
Const P_CON_COL_L_SHIME_KIGYO_CD	    = 1	        '-- 企業CD
Const P_CON_COL_L_SHIME_EIGYOSHO_CD     = 2 	    '-- 営業所CD
Const P_CON_COL_L_SHIME_TENPO_CD      	= 3	        '-- 店舗CD
Const P_CON_COL_L_SHIME_DATA_1	        = 4	        '-- 締時間1
Const P_CON_COL_L_SHIME_DATA_2	        = 5	        '-- 締時間2
Const P_CON_COL_L_SHIME_DATA_3 	        = 6 	    '-- 締時間3
Const P_CON_COL_L_SHIME_DATA_4  	    = 7	        '-- 締時間4
Const P_CON_COL_L_SHIME_DATA_5  	    = 8	    	'-- 締時間5
Const P_CON_COL_L_SHIME_DATA_6	        = 9 		'-- 締時間6
Const P_CON_COL_L_SHIME_DATA_7 	        = 10		'-- 締時間7

Const P_CON_COL_COPY_FROM_IKOFLG        = 14        '-- (配送設定用)新Ver.移行フラグ(0→移行前、1→移行完了)
Const P_CON_COL_COPY_FROM_SHIME_IKOFLG  = 11        '-- (締時間設定用)新Ver.移行フラグ(0→移行前、1→移行完了)

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_SEL_COUNT_DEFAULT = 15

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

'【画像パス】
'コマンドボタン
Const P_CON_IMG_CMD_HS_SETTEI_SP    = "../tmf870/images/HaisoShimejikanSetteiSp.gif"    '配送締時間(臨時)
Const P_CON_IMG_CMD_CHK_CALENDER    = "../tmf870/images/HaisoCheckCalendar.gif"         '配送確認カレンダー

CONST P_CON_INS_UPD_DEL = 1						'登録・更新・削除

Const P_CON_LAYER_UPDATE_SUCCESS		    = 1	'更新成功
Const P_CON_LAYER_DELETE_SUCCESS		    = 2	'削除成功
Const P_CON_LAYER_DELETE_ERROR			    = 3	'処理エラー
Const P_CON_LAYER_RESULT_DATA_NONE			= 4	'上位締情報なし
Const P_CON_LAYER_RESULT_SUCCESS		    = 5	'上位締情報あり
Const P_CON_LAYER_RESULT_CHECK_NG           = 6 '更新チェックNG
Const P_CON_LAYER_RESULT_CHECK_OK           = 7 '更新チェックOK


'【項目説明レイヤー】
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("HS_HyojiJyoken", 1)
Call apDescriptionIdList.Add("HS_Normal_Juchu", 1)
Call apDescriptionIdList.Add("HS_Code", 1)
Call apDescriptionIdList.Add("HS_HoliDay", 1)
Call apDescriptionIdList.Add("HS_SP_HoliDay", 1)
Call apDescriptionIdList.Add("HS_Jyuchubi", 1)
Call apDescriptionIdList.Add("HS_JyuchuShimejikan", 1)
Call apDescriptionIdList.Add("HS_Pickingbi", 1)
Call apDescriptionIdList.Add("HS_DisplayInfo", 1)
Call apDescriptionIdList.Add("HS_Add_Juchu", 1)
%>
