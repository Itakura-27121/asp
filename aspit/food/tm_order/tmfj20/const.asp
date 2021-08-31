<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'*              : Rev 15.01.15 発注支援 新受発注対応 by 藤本
'*              : Rev 15.05.08 No.15_001 カクヤス対応 by 安田
'*              : Rev 16.05.12 No.16_007 ホンダ開発対応 by 佐藤
'*              : Rev 16.7.21  No.16_026 レスポンス対応（前週実績）by 藤本
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 21.8.27  No.261 発注支援機能の強化（s-1122）By 川上
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "発注基本マスタ"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13001
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目説明】
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("HK_SyokuzaiChuBunrui", 1)
Call apDescriptionIdList.Add("HK_HacchuBunruiContent", 1)
Call apDescriptionIdList.Add("HK_OrderBookSettei", 1)
Call apDescriptionIdList.Add("HK_TotalMoneyHyouji", 1)
Call apDescriptionIdList.Add("HK_HacchuBunrui_Shiiresaki", 1)
Call apDescriptionIdList.Add("HK_HacchuBunrui_Bumon", 1)
Call apDescriptionIdList.Add("HK_HacchuInputSeigen", 1)
Call apDescriptionIdList.Add("HK_HacchuInputDataShime", 1)
Call apDescriptionIdList.Add("HK_HukusuuBumon", 1)
Call apDescriptionIdList.Add("HK_TenpoSetteiKyoka", 1)
Call apDescriptionIdList.Add("HK_KamokuShitei", 1)
Call apDescriptionIdList.Add("HacchuChangeWeek", 1)
Call apDescriptionIdList.Add("HacchuPointWeek", 1)
Call apDescriptionIdList.Add("HacchuJidoDisplay", 1)
Call apDescriptionIdList.Add("HacchuSameWeekResult", 1)
Call apDescriptionIdList.Add("HacchuKensakuItem", 1)
Call apDescriptionIdList.Add("HK_HyojunHyoujiItem", 1)
Call apDescriptionIdList.Add("HK_SentakuHissuItem", 1)
Call apDescriptionIdList.Add("HK_Sofumeri", 1)


Call apDescriptionIdList.Add("divKomokuOBSettei", 1)			'OB設定
Call apDescriptionIdList.Add("divKomokuTekiyo", 1)				'摘要
Call apDescriptionIdList.Add("divKomokuSyokuzaiCD", 1)			'食材コード
Call apDescriptionIdList.Add("divKomokuSyokuzaiName", 1)		'食材名【規格】
Call apDescriptionIdList.Add("divKomokuNouhinDay", 1)			'納品日
Call apDescriptionIdList.Add("divKomokuHaisouPattern", 1)		'配送パターン
Call apDescriptionIdList.Add("divKomokuHacchuRyou", 1)			'発注量
Call apDescriptionIdList.Add("divKomokuHacchuSimeSumi", 1)		'発注締済量
Call apDescriptionIdList.Add("divKomokuGoukeiHacchu", 1)		'合計発注量
Call apDescriptionIdList.Add("divKomokuHacchuTani", 1)			'発注単位
Call apDescriptionIdList.Add("divKomokuNyuusuu", 1)				'入数
Call apDescriptionIdList.Add("divKomokuTanka", 1)				'単価
Call apDescriptionIdList.Add("divKomokuHacchuTanka", 1)			'発注単価
Call apDescriptionIdList.Add("divKomokuMoney", 1)				'金額
Call apDescriptionIdList.Add("divKomokuZensyuResult", 1)		'前週実績
Call apDescriptionIdList.Add("divKomokuZenkaiHacchuDay", 1)		'前回発注日
Call apDescriptionIdList.Add("divKomokuZenkaiJisseki", 1)		'前回実績
Call apDescriptionIdList.Add("divKomokuShiiresakiName", 1)		'仕入先名
Call apDescriptionIdList.Add("divKomokuDaibunruiName", 1)		'大分類名
Call apDescriptionIdList.Add("divKomokuChubunruiName", 1)		'中分類名
Call apDescriptionIdList.Add("divKomokuTani", 1)				'単位
Call apDescriptionIdList.Add("divKomokuKitenDay_Zenzitu", 1)	'基点日前日
Call apDescriptionIdList.Add("divKomokuKiten_1Week", 1)			'基点日を含む1週間
Call apDescriptionIdList.Add("divKomokuTankaTani", 1)			'単価単位
Call apDescriptionIdList.Add("divKomokuTousyuRuikeiNum", 1)		'当週累計数量
Call apDescriptionIdList.Add("divKomokuTousyuRuikeiMoney", 1)	'当週累計金額
Call apDescriptionIdList.Add("divKomokuZensyuRuikeiNum", 1)		'前週累計数量
Call apDescriptionIdList.Add("divKomokuZensyuRuikeiMoney", 1)	'前週累計金額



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

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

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

'【処理モード】
Const P_CON_SHORI_MODE_KIHON	 = 1	'発注基本設定
Const P_CON_SHORI_MODE_HATYU	 = 2	'発注入力項目制御設定
Const P_CON_SHORI_MODE_SYUKAN	 = 3	'週間発注入力項目制御設定


'【区分値】
'検索条件
'Const P_CON_MEISAI_KENSAKU_SUCCESS = 1	'処理成功
'Const P_CON_MEISAI_KENSAKU_NONE    = 2	'データ無し
'Const P_CON_MEISAI_KENSAKU_ERROR   = 3	'処理エラー


'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 0

'【表示件数リスト】
Dim aparrYoubi(10)
aparrYoubi(0) = "日"
aparrYoubi(1) = "月"
aparrYoubi(2) = "火"
aparrYoubi(3) = "水"
aparrYoubi(4) = "木"
aparrYoubi(5) = "金"
aparrYoubi(6) = "土"
aparrYoubi(7) = "当日"
aparrYoubi(8) = "前日"
aparrYoubi(9) = "前々日"
aparrYoubi(10) = "翌日"


'【M_発注コントロール】
'検索条件
Const P_CON_KIGYO_CD 					= 0		'企業Cd
Const P_CON_SYOKUZAI_TYUBUNRUI_SELECT   = 1		'食材中分類表示
Const P_CON_HATYUBUNRUI_SENTAKUNASHI	= 2		'発注分類表示内容_選択なし
Const P_CON_HATYUBUNRUI_ORDERBOOK_NO 	= 3		'発注分類表示内容_未登録
Const P_CON_HATYUBUNRUI_ORDERBOOK_ALL   = 4		'発注分類表示内容_全食材
Const P_CON_ORDERBOOK  					= 5		'ｵｰﾀﾞｰﾌﾞｯｸ設定有無
Const P_CON_GOUKEIKINGAKU_GOUSAN 		= 6		'合計金額表示内容_合算金額
Const P_CON_GOUKEIKINGAKU_SHIMEZUMI    	= 7		'合計金額表示内容_発注締済
Const P_CON_GOUKEIKINGAKU_KOUSHIN   	= 8		'合計金額表示内容_未締
Const P_CON_SHIIRESAKI_HATYUBUNRUI		= 9		'発注分類表示制御使用フラグ_仕入先
Const P_CON_BUMON_HATYUBUNRUI			= 10	'発注分類表示制御使用フラグ_部門
Const P_CON_HATYUNYURYOKU_SEIGYO 		= 11	'発注入力制限機能
Const P_CON_HATYUNYURYOKU_DATASHIME    	= 12	'発注入力データの締時機
Const P_CON_KAMOKU_SHITEI   			= 13	'科目指定
Const P_CON_HUKUSUBUMON_HATYU 			= 14	'複数部門発注機能
Const P_CON_TENPO_SETEI_KYOKA    		= 15	'店舗設定許可
Const P_CON_HATYU_KIRIKAE				= 16	'週間発注での切替曜日
Const P_CON_HATYU_KITEN 				= 17	'週間発注での基点曜日
Const P_CON_MEISAI_JIDO_HYOJI    		= 18	'明細自動表示
Const P_CON_ZENSYU_JISEKI   			= 19	'前週実績表示
Const P_CON_HATYUBUNRUI 				= 20	'表示検索項目_発注分類
Const P_CON_SHIIRESAKI    				= 21	'表示検索項目_仕入先
Const P_CON_HAISOU_PATTTERN   			= 22	'表示検索項目_配送パターン
Const P_CON_SYOKUZAI_DAIBUNRUI 			= 23	'表示検索項目_食材大分類
Const P_CON_SYOKUZAI_TYUBUNRUI    		= 24	'表示検索項目_食材中分類
Const P_CON_SYOKUZAI_CD   				= 25	'表示検索項目_食材CD
Const P_CON_SYOKUZAI_NAME 				= 26	'表示検索項目_食材名称
Const P_CON_START_DATE 					= 27	'使用開始日
Const P_CON_HACCHU_SHIEN_KBN			= 28	'発注支援区分
Const P_CON_HACCHUTEN_HACCHU			= 29	'発注支援区分（発注点発注方式）
'TODO小数以下切上げを追加
Const P_CON_SHOSUIKA_KIRIAGE			= 30	'発注支援区分（発注点発注方式(小数以下切上フラグ))
Const P_CON_SHUKAN_HITUYOU_HACCHU		= 31	'発注支援区分（週間必要数量発注方式）
Const P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG			= 32	'発注UL_自動連携フラグ
Const P_CON_HACCHU_UL_JIDOU_RENKEI_FOLDER		= 33	'発注UL_自動連携フォルダ
Const P_CON_HACCHU_UL_MAIL_SEND_SETTING			= 34	'発注UL_メール送信設定
Const P_CON_HACCHU_UL_RESULT_FILE_CREATE_RECORD	= 35	'発注UL_更新結果ファイル作成設定

Const P_CON_SOFTMERIT_USE_FLG	= 36	'ｿﾌﾒﾘ使用ﾌﾗｸﾞ
Const P_CON_MIKENPIN_JIDOU_KENSAKU_FLAG			= 37	'未検品自動検索フラグ

Const P_CON_USER_ID    					= 38	'ユーザID
Const P_CON_KOUSHIN_DAY   				= 39	'更新日付

'Const P_CON_SHUKAN_HITUYOU_HACCHU		= 30	'発注支援区分（週間必要数量発注方式）
'Const P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG			= 31	'発注UL_自動連携フラグ
'Const P_CON_HACCHU_UL_JIDOU_RENKEI_FOLDER		= 32	'発注UL_自動連携フォルダ
'Const P_CON_HACCHU_UL_MAIL_SEND_SETTING			= 33	'発注UL_メール送信設定
'Const P_CON_HACCHU_UL_RESULT_FILE_CREATE_RECORD	= 34	'発注UL_更新結果ファイル作成設定

'Const P_CON_SOFTMERIT_USE_FLG	= 35	'ｿﾌﾒﾘ使用ﾌﾗｸﾞ
'Const P_CON_MIKENPIN_JIDOU_KENSAKU_FLAG			= 36	'未検品自動検索フラグ

'Const P_CON_USER_ID    					= 37	'ユーザID
'Const P_CON_KOUSHIN_DAY   				= 38	'更新日付


'【配列最初のデータ】
Const P_CON_FIRST_DATA   				= 0

'【発注基本設定画面Value値定数】
' 本部ユーザ画面表示の自動検索(未検品一覧画面)
Const P_CON_MIKENPIN_JIDOU_KENSAKU_FLAG_NONE = 0 '行わない
Const P_CON_MIKENPIN_JIDOU_KENSAKU_FLAG_EXEC = 1 '行う

'自動連携設定
Const P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_NONE = 0 '行わない
Const P_CON_HACCHU_UL_JIDOU_RENKEI_FLAG_EXEC = 1 '行う

'更新結果メール送信
Const P_CON_HACCHU_UL_MAIL_SEND_SETTING_ALL        = 0 '正常・異常とも送信
Const P_CON_HACCHU_UL_MAIL_SEND_SETTING_ERROR_ONLY = 1 '異常メールのみ送信
Const P_CON_HACCHU_UL_MAIL_SEND_SETTING_NONE       = 2 '送信なし

'更新結果ファイル作成設定
Const P_CON_HACCHU_UL_RESULT_FILE_CREATE_RECORD_ALL        = 0  '全レコード作成
Const P_CON_HACCHU_UL_RESULT_FILE_CREATE_RECORD_ERROR_ONLY = 1  'エラーレコードのみ作成

'ソフトメリット使用
Const P_CON_SOFTMERIT_USE_NONE = 0   '使用しない
Const P_CON_SOFTMERIT_USE_EXIST = 1  '使用する

Const P_MIN_YEAR = 1900
Const P_MAX_YEAR = 2999

'【表示可能項目】
'検索条件
Const P_CON_HYOJIKANOU_KOUMOKU_ID	= 0
Const P_CON_HYOJIKANOU_HYOJI_NUM 	= 1		'表示順
Const P_CON_HYOJIKANOU_HYOJI_NAME   = 2		'表示項目名
Const P_CON_HYOJIKANOU_HYOJI_LIST	= 3		'項目説明divID
Const P_CON_HYOJIKANOU_HYOJUN 		= 4		'標準表示項目区分
Const P_CON_HYOJIKANOU_HISSU   		= 5		'選択必須項目区分
Const P_CON_HYOJIKANOU_TUIKA  		= 6		'追加区分

Const P_CON_HYOJIKANOU_KOUMOKU_ID_ZENSYU_JISSEKI	= 17  '「前週実績」の項目ID

'【発注入力項目制御設定：項目ID】
Const P_CON_KOUMOKU_ID_TEKIYO				= 2
Const P_CON_KOUMOKU_ID_OB					= 1

'【週間発注入力項目制御設定：項目ID】
Const P_CON_SYUUKAN_KOUMOKU_ID_TEKIYO				= 52
Const P_CON_SYUUKAN_KOUMOKU_ID_OB					= 51


'【画像パス】
'コマンドボタン
Const P_CON_IMG_CMD_STANDARD_ITEM	= "../tmfj20/images/StandardDisplayItem.gif"	'標準表示項目に戻す
Const P_CON_IMG_CMD_ITEM_SETTING 	= "../tmfj20/images/DisplayItemSettring.gif"	'表示項目設定を行う

'【メッセージ】
Const P_CON_MSG_CONFIRM_JIDOU_RENKEI_FLAG = "自動連携設定を【行う】に変更する場合、\nシステム管理者への設定変更依頼が別途必要となります。\n\n自動連携設定を変更してよろしいですか？"
%>
