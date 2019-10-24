<!-- common.asp -->
<%
'************************************************************************
'*  モジュール名    : common.asp
'*  機能概要        : セレクトボックス共通関数（パラメータクエリ対応版）
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 13.11.25 cfGetTenpoCd_ParamのvintSelectedTenpoIndexにNULLチェックを追加 by 吉村
'*                  : Rev 13.12.2  cfGetNoSelectLabelName追加 by 吉村
'*                  : Rev 13.12.20 cfGetNoSelectLabelNameに"全企業"と"全営業所"を追加 by 吉村
'*                  : Rev 14.9.11  No.14_003 勤怠シフト改修 部署セレクト・従業員検索追加 by 吉村
'*                  : Rev 14.9.17  No.14_003 勤怠シフト改修 管理区分セレクト追加 by 吉村
'*                  : Rev 15.1.28  食材情報検索レイヤー用に 検索方法区分、食材コード型区分追加 by 内田
'*                  : Rev 15.3.12  店舗（絞込用店舗単価適用区分）用定数を追加 by 吉村
'*                  : Rev 15.12.24 THF420-仕入先用定数を追加 by 田坂
'*                  : Rev 15.12.25 THF420-物流センター用定数を追加
'*                  :              THF420-取扱商品グループ用定数を追加 by 田坂
'*                  : Rev 15.12.28 THF420-配送パターン用定数を追加 by 田坂
'*                  : Rev 16.1.12  仕入先-地区用定数を追加
'*                  :              選択無し表示ラベルの区分追加 by 鈴木
'*                  : Rev 16.2.4   メニュー部門セレクトの業態店舗区分に区分値３を追加 by 吉村
'*                  : Rev 16.2.4   選択無し表示ラベルの区分追加(OB) by 八太
'*                  : Rev 16.8.18  No.16_021 売上データダウンロードの汎用項目追加 メニューグループ・メニュー部門のVALUE_TYPE追加 by 吉村
'*                  : Rev 16.8.18  No.16_021 売上データダウンロードの汎用項目追加（#218)  分析ｸﾞﾙｰﾌﾟセレクト追加 by 藤本
'*                  : Rev 16.9.8   No.16_028 スマホ一発発注　他 発注用仕入先グループセレクト追加 by 吉村
'*                  : Rev 17.2.2   選択無し表示ラベルの区分追加(全ての部門) by 力久
'*                  : Rev 17.2.6   選択無し表示ラベルの区分追加(メニューグループ、メニュー部門、メニュー分類、食材分類) by 森川
'*                  : Rev 17.3.1   時間帯セレクト追加対応 by 吉村
'*                  : Rev 17.3.24  案件NoNo.16_074による銀行・銀行支店セレクト追加対応 by 吉村
'*                  : Rev 17.11.16 選択無し表示ラベルの区分追加(科目、配送パターン) by 吉村み
'*                  : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'*                  : Rev 18.4.17  選択無し表示ラベルの区分追加(発注分類) by 吉村
'************************************************************************


'■■■定数（selectbox_param）■■■  ★★★ セレクトボックスのフォルダ名前順に並べること！！
'銀行（値の持ち方）
Const G_CON_BANK_SELECT_VALUE_TYPE_CODE             = 0     '銀行CD
'銀行支店（値の持ち方）
Const G_CON_BANK_BRANCH_SELECT_VALUE_TYPE_CODE      = 0     '銀行支店CD
'部門（値の持ち方）
Const G_CON_BUMON_SELECT_VALUE_TYPE_CODE			= 0		'部門CD
Const G_CON_BUMON_SELECT_VALUE_TYPE_NAME			= 1		'部門CD4桁+部門名称
'分析ｸﾞﾙｰﾌﾟ（値の持ち方）
Const G_CON_BUNSEKI_GROUP_SELECT_VALUE_TYPE_CODE			    = 0		'分析ｸﾞﾙｰﾌﾟCD
Const G_CON_BUNSEKI_GROUP_SELECT_VALUE_TYPE_KIGYO_BUNSEKI_GROUP	= 1		'企業CD8桁+分析ｸﾞﾙｰﾌﾟCD4桁
'部署（値の持ち方）
Const G_CON_BUSHO_SELECT_VALUE_TYPE_CODE			= 0		'部署CD
Const G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO		= 1		'企業CD8桁+部署CD4桁
'地区（値の持ち方）
Const G_CON_CHIKU_SELECT_VALUE_TYPE_CODE			= 0		'地区CD
Const G_CON_CHIKU_SELECT_VALUE_TYPE_KIGYO_CHIKU		= 1		'企業CD8桁+地区CD4桁
'営業所（値の持ち方）
Const G_CON_EIGYOSHO_SELECT_VALUE_TYPE_CODE			= 0		'営業所CD
Const G_CON_EIGYOSHO_SELECT_VALUE_TYPE_CODE_TEXT	= 1		'営業所CD（テキストにもコード表示）
'業態（値の持ち方）
Const G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE			= 0		'業態CD
Const G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI	= 1		'企業CD8桁+業態CD4桁
'業態発注分類（値の持ち方）
Const G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE					= 0		'発注分類CD
Const G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_NAME					= 1		'発注分類CD4桁+発注分類名称 ※未実装
Const G_CON_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE_TEXT_TYPE_2		= 2		'発注分類CD（名称にコード表示追加）
'発注分類（値の持ち方）
Const G_CON_HACCHU_BUNRUI_HACCHU_SELECT_VALUE_TYPE_TENPOGYOTAIKUBUN_OBSEIGYOKUBUN_CODE = 0  '店舗業態区分1桁 + OB制御区分1桁 + 発注分類CD5桁
'店舗発注分類（値の持ち方）
Const G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE					= 0		'発注分類CD
Const G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_NAME					= 1		'発注分類CD4桁+発注分類名称
Const G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE		= 2		'業態CD4桁+店舗CD4桁+発注分類CD4桁
'発注用仕入先グループセレクト（値の持ち方）
Const G_CON_HACCHU_SHIIRESAKI_GROUP_SELECT_VALUE_TYPE_CODE = 0  '仕入先ｸﾞﾙｰﾌﾟCD
'従業員（表示対象）
Const G_CON_JUGYOIN_DISP_TYPE_BELONG				= 1		'所属のみ
Const G_CON_JUGYOIN_DISP_TYPE_OUEN					= 2		'応援のみ
Const G_CON_JUGYOIN_DISP_TYPE_ALL					= 9		'全員
'科目（値の持ち方）
Const G_CON_KAMOKU_SELECT_VALUE_TYPE_CODE			= 0		'科目CD
Const G_CON_KAMOKU_SELECT_VALUE_TYPE_KIGYO_KAMOKU	= 1		'企業CD8桁+科目CD4桁
'科目（集計区分）
Const G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_NOT_SUM		= 0		'集計科目以外
Const G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_SUMMARY		= 1		'集計科目
Const G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_ALL			= 9		'全て
'科目（経費科目）
Const G_CON_KAMOKU_SELECT_COST_KUBUN_SHIIRE			= 0		'仕入
Const G_CON_KAMOKU_SELECT_COST_KUBUN_KEIHI			= 1		'経費科目
Const G_CON_KAMOKU_SELECT_COST_KUBUN_GENKA			= 2		'原価科目
Const G_CON_KAMOKU_SELECT_COST_KUBUN_ALL			= 9		'全て
'科目（表示業務区分）
Const G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU				= 0		'全てで使用
Const G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_HACCHU_SHIIRE_ZAIKO	= 1		'発注・仕入・在庫管理のみで使用
Const G_CON_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL					= 9		'全て(絞り込みなし)
'管理区分（値の持ち方）
Const G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_CODE			    = 0		'管理区分CD
Const G_CON_KANRI_KUBUN_SELECT_VALUE_TYPE_KIGYO_KANRI_KUBUN	= 1		'企業CD8桁+管理区分CD2桁
'企業（値の持ち方）
Const G_CON_KIGYO_SELECT_VALUE_TYPE_CODE                = 0     '企業CD
'企業（データ絞込区分）
Const G_CON_KIGYO_DATA_FILTER_NONE                      = 0     '絞込なし
Const G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_CONTROL     = 1     '[M_在庫ｺﾝﾄﾛｰﾙ]の存在する企業のみに絞り込み
Const G_CON_KIGYO_DATA_FILTER_REQUIRE_ZAIKO_MIGRATION   = 2     '[M_在庫コントロール].[データ移行済フラグ]=1の企業のみに絞り込み
'メニュー部門（値の持ち方）
Const G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE					= 0		'ﾒﾆｭｰ部門CD
Const G_CON_MENU_BUMON_SELECT_VALUE_TYPE_NAME					= 1		'ﾒﾆｭｰ部門CD4桁+ﾒﾆｭｰ部門名称
Const G_CON_MENU_BUMON_SELECT_VALUE_TYPE_CODE_UNION_TEXT		= 2		'ﾒﾆｭｰ部門CD(ただし、テキストは名称が複数あるとき「～　他」とする
Const G_CON_MENU_BUMON_SELECT_VALUE_TYPE_KIGYO_CODE_UNION_TEXT	= 3		'企業CD8桁+ﾒﾆｭｰ部門CD4桁(ただし、テキストは名称が複数あるとき「～　他」とする
'メニュー部門（業態店舗区分）
Const G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_UNION	= 0		'業態メニュー部門と店舗メニュー部門のUNION
Const G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_GYOTAI	= 1		'業態メニュー部門
Const G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_TENPO	= 2		'店舗メニュー部門
Const G_CON_MENU_BUMON_SELECT_GYOTAI_TENPO_KUBUN_ANALYZE= 3		'店舗メニュー使用か業態メニュー使用かを判断
'メニュー分類（値の持ち方）
Const G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_CODE				= 0		'ﾒﾆｭｰ分類CD
Const G_CON_MENU_BUNRUI_SELECT_VALUE_TYPE_KIGYO_CODE		= 1		'企業CD8桁+ﾒﾆｭｰ分類CD4桁 ※未実装
'メニューグループ（値の持ち方）
Const G_CON_MENU_GROUP_SELECT_VALUE_TYPE_CODE					= 0		'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
Const G_CON_MENU_GROUP_SELECT_VALUE_TYPE_NAME					= 1		'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD4桁+ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
Const G_CON_MENU_GROUP_SELECT_VALUE_TYPE_CODE_UNION_TEXT		= 2		'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD(ただし、テキストは名称が複数あるとき「～　他」とする
Const G_CON_MENU_GROUP_SELECT_VALUE_TYPE_KIGYO_CODE_UNION_TEXT	= 3		'企業CD8桁+ﾒﾆｭｰｸﾞﾙｰﾌﾟCD4桁(ただし、テキストは名称が複数あるとき「～　他」とする
'仕入先（値の持ち方）
Const G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_CODE			= 0		'仕入先CD
Const G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_NAME			= 1		'仕入先CD8桁+仕入先略称？ ※未実装
Const G_CON_SHIIRESAKI_SELECT_VALUE_TYPE_WITH_HAISOU	= 2		'仕入先CD8桁+配送店舗CD4桁
'仕入先（検索レイヤ表示タイプ）
Const G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_SHIIRESAKI		= 1		'仕入先
Const G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_HAISOU			= 2		'配送店舗
Const G_CON_SHIIRESAKI_SEARCH_DATA_TYPE_ALL				= 9		'全て
'仕入先配送ﾊﾟﾀｰﾝ（値の持ち方）
Const G_CON_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE								= 0		'配送パターンCD
Const G_CON_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_KIGYO_SHIIRESAKI_HAISOU_PATTERN		= 1		'企業CD8桁+仕入先CD8桁+配送パターンCD4桁
'食材中分類（値の持ち方）
Const G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE				= 0		'中分類CD
Const G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI	= 1		'大分類CD4桁+中分類CD4桁
'食材大分類 (値の持ち方）
Const G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE				= 0		'大分類CD
Const G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_KIGYO_DAI_BUNRUI	= 1		'企業CD8桁+大分類CD4桁
'食材分類【中分類】 (値の持ち方)
Const G_CON_SHOKUZAI_DAI_CHU_BUNRUI_SELECT_VALUE_TYPE_KIGYO_DAI_CHU_BUNRUI	= 0		'企業CD8桁+大分類CD4桁+中分類CD4桁
'店舗（絞込用店舗単価適用区分）
Const G_CON_TENPO_SELECT_FILTER_TANKA_KUBUN_ONLY_NONE	= 0		'店舗単価適用しない店舗のみ
Const G_CON_TENPO_SELECT_FILTER_TANKA_KUBUN_ONLY_APPLY	= 1		'店舗単価適用する店舗のみ
Const G_CON_TENPO_SELECT_FILTER_TANKA_KUBUN_ALL     	= 9		'店舗単価適用する店舗のみ
'店舗（値の持ち方）
Const G_CON_TENPO_SELECT_VALUE_TYPE_INDEX		= 0		'店舗INDEX
'時間帯（値の持ち方）
Const G_CON_TIME_ZONE_SELECT_VALUE_TYPE_CODE							= 0		'時間帯CD
Const G_CON_TIME_ZONE_SELECT_VALUE_TYPE_KIGYO_TIME_ZONE					= 1		'企業CD8桁+時間帯出力順2桁
Const G_CON_TIME_ZONE_SELECT_VALUE_TYPE_UNION_KIGYO_GYOTAI_TIME_ZONE	= 2		'企業CD8桁+業態CD4桁+時間帯出力順2桁


'■■■定数（selectbox_shiiresaki）■■■  ★★★ セレクトボックスのフォルダ名前順に並べること！！
'仕入先-部門（値の持ち方）
Const G_CON_S_BUMON_SELECT_VALUE_TYPE_CODE			= 100		'部門CD
Const G_CON_S_BUMON_SELECT_VALUE_TYPE_NAME			= 101		'部門CD4桁+部門名称
'仕入先-地区（値の持ち方）
Const G_CON_S_CHIKU_SELECT_VALUE_TYPE_CODE			= 100		'地区CD
Const G_CON_S_CHIKU_SELECT_VALUE_TYPE_KIGYO_CHIKU	= 101		'企業CD8桁+地区CD4桁
'仕入先-営業所（値の持ち方）
Const G_CON_S_EIGYOSHO_SELECT_VALUE_TYPE_CODE			= 100		'営業所CD
Const G_CON_S_EIGYOSHO_SELECT_VALUE_TYPE_CODE_TEXT		= 101		'営業所CD（テキストにもコード表示）
'仕入先-業態（値の持ち方）
Const G_CON_S_GYOTAI_SELECT_VALUE_TYPE_CODE			= 100		'業態CD
Const G_CON_S_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI	= 101		'企業CD8桁+業態CD4桁
'仕入先-業態発注分類（値の持ち方）
Const G_CON_S_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_CODE		= 100		'発注分類CD
Const G_CON_S_HACCHU_BUNRUI_GYOTAI_SELECT_VALUE_TYPE_NAME		= 101		'発注分類CD4桁+発注分類名称 ※未実装
'仕入先-店舗発注分類（値の持ち方）
Const G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE					= 100		'発注分類CD
Const G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_NAME					= 101		'発注分類CD4桁+発注分類名称
Const G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE		= 102		'業態CD4桁+店舗CD4桁+発注分類CD4桁
'仕入先-科目（値の持ち方）
Const G_CON_S_KAMOKU_SELECT_VALUE_TYPE_CODE			= 100		'科目CD
Const G_CON_S_KAMOKU_SELECT_VALUE_TYPE_KIGYO_KAMOKU	= 101		'企業CD8桁+科目CD4桁
'仕入先-科目（集計区分）
Const G_CON_S_KAMOKU_SELECT_SUMMARY_KUBUN_NOT_SUM	= 0		'集計科目以外
Const G_CON_S_KAMOKU_SELECT_SUMMARY_KUBUN_SUMMARY	= 1		'集計科目
Const G_CON_S_KAMOKU_SELECT_SUMMARY_KUBUN_ALL		= 9		'全て
'仕入先-科目（経費科目）
Const G_CON_S_KAMOKU_SELECT_COST_KUBUN_SHIIRE		= 0		'仕入
Const G_CON_S_KAMOKU_SELECT_COST_KUBUN_KEIHI		= 1		'経費科目
Const G_CON_S_KAMOKU_SELECT_COST_KUBUN_GENKA		= 2		'原価科目
Const G_CON_S_KAMOKU_SELECT_COST_KUBUN_ALL			= 9		'全て
'仕入先-科目（表示業務区分）
Const G_CON_S_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL_GYOMU			= 0		'全てで使用
Const G_CON_S_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_HACCHU_SHIIRE_ZAIKO	= 1		'発注・仕入・在庫管理のみで使用
Const G_CON_S_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL					= 9		'全て(絞り込みなし)
'仕入先-企業（値の持ち方）
Const G_CON_S_KIGYO_SELECT_VALUE_TYPE_CODE			= 100		'企業CD
'仕入先-配送ﾊﾟﾀｰﾝ（値の持ち方）
Const G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE								= 100		'配送パターンCD
Const G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_KIGYO_SHIIRESAKI_HAISOU_PATTERN	= 101		'企業CD8桁+仕入先CD8桁+配送パターンCD4桁
Const G_CON_S_SHIIRESAKI_HAISOU_PATTERN_SELECT_VALUE_TYPE_KIGYO_HAISOU_PATTERN				= 102		'企業CD8桁+配送パターンCD4桁
'仕入先-食材中分類（値の持ち方）
Const G_CON_S_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE			= 100		'中分類CD
Const G_CON_S_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI	= 101		'大分類CD4桁+中分類CD4桁
'仕入先-食材大分類（値の持ち方）
Const G_CON_S_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE				= 100		'大分類CD
Const G_CON_S_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_KIGYO_DAI_BUNRUI	= 101		'企業CD8桁+大分類CD4桁
'仕入先-店舗（値の持ち方）
Const G_CON_S_TENPO_SELECT_VALUE_TYPE_CODE			= 100		'店舗CD
Const G_CON_S_TENPO_SELECT_VALUE_TYPE_KIGYO_TENPO	= 101		'企業CD8桁+店舗CD4桁


'■■■定数（selectbox_special）■■■  ★★★ セレクトボックスのフォルダ名前順に並べること！！
'THF420-物流センター（値の持ち方）
Const G_CON_BUTSURYUCENTER_THF420_SELECT_VALUE_TYPE_CODE		                    = 0 '物流センターCD
Const G_CON_BUTSURYUCENTER_THF420_SELECT_VALUE_TYPE_SHIIRESAKICD_BUTSURYUCENTERCODE = 1	'仕入先CD8桁 + 物流センターCD4桁

'tg用-発注分類（特殊値）
Const G_CON_HACCHU_BUNRUI_TG_VALUE_NOT_INCLUDED             = 888888888 '"いずれの発注分類にも含まれない食材"
Const G_CON_HACCHU_BUNRUI_TG_VALUE_INCLUDED_ANY             = 999999999 '"いずれかの発注分類に含まれる食材"
'THF420-発注分類（値の持ち方）
Const G_CON_HACCHUBUNRUI_THF420_SELECT_VALUE_TYPE_CODE		                = 0 '発注分類CD
Const G_CON_HACCHUBUNRUI_THF420_SELECT_VALUE_TYPE_GYOTAICD_HATYUBUNRUICD    = 1	'業態CD4桁 + 発注分類CD4桁
'TMF740-発注分類（値の持ち方）
Const G_CON_HACCHU_BUNRUI_TMF740_SELECT_VALUE_TYPE_CODE					= 0		'発注分類CD
Const G_CON_HACCHU_BUNRUI_TMF740_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE	= 1		'業態CD4桁+店舗CD4桁+発注分類CD4桁

'THF020-配送ﾊﾟﾀｰﾝ（値の持ち方）
Const G_CON_HAISOU_PATTERN_SELECT_VALUE_TYPE_CODE							= 0		'配送パターンCD
Const G_CON_HAISOU_PATTERN_SELECT_VALUE_TYPE_KUBUN_BUMON_SHIIRESAKI_PATTERN	= 1		'区分1桁+配送部門CD4桁+仕入先CD8桁+配送パターンCD4桁
'THF420-配送パターン（値の持ち方）
Const G_CON_HAISOUPATTERN_THF420_SELECT_VALUE_TYPE_CODE		                    = 0 '配送パターンCD
Const G_CON_HAISOUPATTERN_THF420_SELECT_VALUE_TYPE_SHIIRESAKICD_HAISOUPATTERNCD = 1	'仕入先CD8桁 + 配送パターンCD4桁

'TMF420-食材情報(検索方法)
Const G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_CODE = 0 '企業食材コード検索
Const G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_LAST_CODE          = 1 '最終コード検索
Const G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE         = 2 '空きコード検索
Const G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_NAME = 3 '企業食材名称検索
'TMF420-食材情報(食材コード型区分)
Const G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_NUMBER = 0 '食材コードを数値として扱う
Const G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_STRING = 1 '食材コードを文字列として扱う

'THF020-仕入先（値の持ち方）
Const G_CON_SHIIRESAKI_THF020_SELECT_VALUE_TYPE_CODE		= 0		'区分(1:仕入先、2:配送部門) + (仕入先CD or 配送部門CD 8桁)
Const G_CON_SHIIRESAKI_THF020_SELECT_VALUE_TYPE_NAME		= 1		'仕入先CD8桁+仕入先略称？  ※未実装
Const G_CON_SHIIRESAKI_THF020_SELECT_VALUE_TYPE_WITH_HAISOU	= 2		'仕入先CD8桁+配送店舗CD4桁 ※未実装
'THF020-仕入先（検索レイヤ表示タイプ）
Const G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_SHIIRESAKI	= 1		'仕入先
Const G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_HAISOU		= 2		'配送店舗
Const G_CON_SHIIRESAKI_THF020_SEARCH_DATA_TYPE_ALL			= 9		'全て
'THF420-仕入先（値の持ち方）
Const G_CON_SHIIRESAKI_THF420_SELECT_VALUE_TYPE_CODE    = 0 '仕入先CD

'THF420-取扱商品グループ（値の持ち方）
Const G_CON_TORIATSUKAISHOHINGROUP_THF420_SELECT_VALUE_TYPE_CODE		                                    = 0 '取扱商品グループCD
Const G_CON_TORIATSUKAISHOHINGROUP_THF420_SELECT_VALUE_TYPE_SHIIRESAKICD_BUTSURYUCENTERCD_SHIWAKEGROUPCD    = 1	'仕入先CD8桁 + 物流センターCD4桁 + 取扱商品グループCD4桁






Function cfCheckSelectBoxMaster_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfCheckSelectBoxMaster_Param()
'*  機能概要    : 表示店舗一覧のマスタテーブルをチェックし、必要な場合はデータ登録を行う。
'*  引数        : ByVal vintMode         : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId  : ログオンユーザID(IN)
'*              : ByVal vblnLogFlg       : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : SQL_SUCCESS:処理成功、SQL_DATA_NONE:データ無し、SQL_NG:DBエラー
'*  備考        : cfCheckSelectBoxMasterをパラメータ化クエリ化しただけなので、
'*              : こちらを呼び出せばcfCheckSelectBoxMasterの呼び出しは不要。
'*              : DB接続してから呼び出すこと
'*              : 呼出例：cfCheckSelectBoxMaster_Param(apintFcMode, Session("wk_ComCd"), Session("LogonId"), apblnConst_DebugMode)
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xMasterTableName		'表示店舗一覧を保持するテーブル名称
	Dim xblnFlgMasterExist		'店舗マスタ存在フラグ
	Dim xblnFlgMasterUpdated	'店舗マスタ更新フラグ
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	Dim xIdx
	
	cfCheckSelectBoxMaster_Param = False
	
	'変数初期化
	xMasterTableName		= cfGetTargetMasterTableName_Param(vintMode)
	xblnFlgMasterExist		= False
	xblnFlgMasterUpdated	= False
	
	'---------------------------------------------
	' 表示店舗マスタ存在チェック
	'---------------------------------------------
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT TOP 1 *"
	xSql = xSql & "  FROM " & xMasterTableName
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = ?"
	Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)	'ﾛｸﾞｵﾝ企業CD…Numeric(8, 0)
	If vintMode = G_CON_FC_MODE_SVR Then
		xSql = xSql & "   AND ﾛｸﾞｵﾝﾕｰｻﾞID = ?"
		Call xParameterList.AddVarchar(vstrLogonUserId, 8)	'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
	End If
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "cfCheckSelectBoxMaster_Param(common.asp)", "selectbox_param", vblnLogFlg)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_SUCCESS
		xblnFlgMasterExist = True
	End Select
	Set xParameterList = Nothing
	
	'---------------------------------------------
	' 企業・店舗マスタ更新チェック
	'---------------------------------------------
	If (xblnFlgMasterExist = True) Then
		Set xParameterList = New ParameterList
		xSql = ""
		xSql = xSql & "SELECT TOP 1 WK_表示店舗ﾘｽﾄ.*"
		xSql = xSql & " FROM "
		xSql = xSql & "(SELECT"
		xSql = xSql & " 表示企業CD AS 企業CD"
		xSql = xSql & ",表示店舗CD AS 店舗CD"
		xSql = xSql & ",更新日付"
		xSql = xSql & " FROM " & xMasterTableName
		xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = ?"
		Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)	'ﾛｸﾞｵﾝ企業CD…Numeric(8, 0)
		If vintMode = G_CON_FC_MODE_SVR Then
			xSql = xSql & " AND ﾛｸﾞｵﾝﾕｰｻﾞID = ?"
			Call xParameterList.AddVarchar(vstrLogonUserId, 8)	'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
		End If
		xSql = xSql & ") WK_表示店舗ﾘｽﾄ"
		xSql = xSql & " FULL JOIN "
		xSql = xSql & "(" & cfGetTenpoSelectSqlSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, xParameterList)
		xSql = xSql & ") WK_最新店舗ﾘｽﾄ"
		xSql = xSql & " ON WK_表示店舗ﾘｽﾄ.企業CD = WK_最新店舗ﾘｽﾄ.企業CD"
		xSql = xSql & " AND WK_表示店舗ﾘｽﾄ.店舗CD = WK_最新店舗ﾘｽﾄ.店舗CD"
		xSql = xSql & " WHERE "
		xSql = xSql & "(WK_表示店舗ﾘｽﾄ.更新日付 < WK_最新店舗ﾘｽﾄ.更新日付"
		xSql = xSql & " OR WK_表示店舗ﾘｽﾄ.企業CD Is Null"
		xSql = xSql & " OR WK_最新店舗ﾘｽﾄ.企業CD Is Null"
		xSql = xSql & ")"
		'SQL実行
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "cfCheckSelectBoxMaster_Param(common.asp)", "selectbox_param", vblnLogFlg)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_SUCCESS
			xblnFlgMasterUpdated = True
		End Select
		Set xParameterList = Nothing
	End If
	
	'---------------------------------------------
	' 表示店舗マスタ登録処理実行
	'---------------------------------------------
	If (xblnFlgMasterExist = False) Or (xblnFlgMasterUpdated = True) Then
		'////////// DELETE //////////
		Set xParameterList = New ParameterList
		xSql = ""
		xSql = xSql & "DELETE FROM " & xMasterTableName
		xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = ?"
		Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)	'ﾛｸﾞｵﾝ企業CD…Numeric(8, 0)
		If vintMode = G_CON_FC_MODE_SVR Then
			xSql = xSql & " AND ﾛｸﾞｵﾝﾕｰｻﾞID = ?"
			Call xParameterList.AddVarchar(vstrLogonUserId, 8)	'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
		End If
		
		'SQL実行
		If Not(cfExecSql_Param(xSql, xParameterList, xTempCnt, "cfCheckSelectBoxMaster_Param(common.asp)", "selectbox_param", vblnLogFlg)) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		Set xParameterList = Nothing
		
		'////////// INSERT //////////
		Set xParameterList = New ParameterList
		xSql = ""
		xSql = xSql & "INSERT INTO " & xMasterTableName
		xSql = xSql & "(ﾛｸﾞｵﾝ企業CD"
		If vintMode = G_CON_FC_MODE_SVR Then
			xSql = xSql & ",ﾛｸﾞｵﾝﾕｰｻﾞID"
		End If
		xSql = xSql & ",表示順"
		xSql = xSql & ",表示企業CD"
		xSql = xSql & ",表示店舗CD"
		xSql = xSql & ",表示店舗区分"
		xSql = xSql & ",表示名称"
		xSql = xSql & ",表示切替日"
		xSql = xSql & ",ﾕｰｻﾞID"
		xSql = xSql & ",更新日付"
		xSql = xSql & ")"
		xSql = xSql & " "
		xSql = xSql & "SELECT"
		xSql = xSql & " ? AS ﾛｸﾞｵﾝ企業CD"
		Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)	'ﾛｸﾞｵﾝ企業CD…Numeric(8, 0)
		If vintMode = G_CON_FC_MODE_SVR Then
			xSql = xSql & ",? AS ﾛｸﾞｵﾝﾕｰｻﾞID"
			Call xParameterList.AddVarchar(vstrLogonUserId, 8)	'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
		End If
		xSql = xSql & ",WK_店舗リスト.表示順"
		xSql = xSql & ",WK_店舗リスト.企業CD"
		xSql = xSql & ",WK_店舗リスト.店舗CD"
		xSql = xSql & ",WK_店舗リスト.店舗区分"
		xSql = xSql & ",WK_店舗リスト.表示名称"
		xSql = xSql & ",WK_店舗リスト.表示切替日"
		xSql = xSql & ",? AS ﾕｰｻﾞID"
		xSql = xSql & ",? AS 更新日付"
		Call xParameterList.AddVarchar(vstrLogonUserId, 8)	'ﾕｰｻﾞID…Varchar(8)
		Call xParameterList.AddVarchar(cfSetDatetime(), 19)	'更新日付…Varchar(19)
		xSql = xSql & " FROM "
		xSql = xSql & "(" & cfGetTenpoSelectSqlSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, xParameterList)
		xSql = xSql & ") WK_店舗リスト"
		
		'SQL実行
		If Not(cfExecSql_Param(xSql, xParameterList, xTempCnt, "cfCheckSelectBoxMaster_Param(common.asp)", "selectbox_param", vblnLogFlg)) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		Set xParameterList = Nothing
	End If
	
	'正常終了
	cfCheckSelectBoxMaster_Param = True
	
End Function


Function cfGetTenpoSelectSqlSubQuery_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByRef rParameterList)
'************************************************************************
'*  関数名      : Sub cfGetTenpoSelectSqlSubQuery_Param()
'*  機能概要    : 表示対象店舗セレクトのサブクエリを生成(通常)
'*  引数        : ByVal vintMode         : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId  : ログオンユーザID(IN)
'*              : ByRef rParameterList   : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL文字列（パラメータ化クエリ対応版）
'*  備考        : 返却されるSQLはvintModeに応じて固定。
'*              : ByRef rParameterListに追加されるパラメータは以下の通り。
'*              : 0:通常        → 1つ目:ログオン企業CD
'*              : 1:ｼﾞｰ企業本部 → 1つ目:ログオン企業CD
'*              : 2:ｻﾞｰ企業本部 → 1つ目:ログオン企業CD、2つ目:ログオン企業CD、3つ目:ログオン企業CD
'*              : 3:SVR         → 1つ目:ログオン企業CD、2つ目:ログオン企業CD、3つ目:ログオン企業CD、4つ目:ログオンユーザID
'*              : 呼出例：
'*              :   Dim xParameterList
'*              :   Set xParameterList = New ParameterList
'*              :   cfGetTenpoSelectSqlSubQuery_Param(apintFcMode, Session("wk_ComCd"), Session("LogonId"), xParameterList)
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	
	xSql = ""
	Select Case CInt(vintMode)
	Case G_CON_FC_MODE_NORMAL '通常ログオン時
		xSql = xSql & "SELECT"
		xSql = xSql & " row_number() OVER (ORDER BY M_店舗.企業CD, M_店舗.店舗CD) AS 表示順"
		xSql = xSql & ",M_店舗.企業CD"
		xSql = xSql & ",M_店舗.店舗CD"
		xSql = xSql & ",M_店舗.店舗区分"
		xSql = xSql & ",M_店舗.店舗名称 AS 表示名称"
		xSql = xSql & ",CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'"
		xSql = xSql & " THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111)"
		xSql = xSql & " ELSE '9999/99/99'"
		xSql = xSql & " END AS 表示切替日"
		xSql = xSql & ",CASE WHEN M_店舗.更新日付 > M_企業.更新日付 THEN M_店舗.更新日付 ELSE M_企業.更新日付 END AS 更新日付"
		xSql = xSql & " "
		xSql = xSql & "FROM M_店舗"
		xSql = xSql & " LEFT JOIN M_店舗詳細"
		xSql = xSql & " ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xSql = xSql & " AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & " LEFT JOIN M_企業修正"
		xSql = xSql & " ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & " LEFT JOIN M_企業"
		xSql = xSql & " ON M_店舗.企業CD = M_企業.企業CD"
		xSql = xSql & " "
		xSql = xSql & "WHERE M_店舗.企業CD = ?"
		Call rParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
	Case G_CON_FC_MODE_SEE 'ジー本部ログオン時
		xSql = xSql & "SELECT"
		xSql = xSql & " row_number() OVER (ORDER BY M_店舗.企業CD, M_店舗.店舗CD) AS 表示順"
		xSql = xSql & ",M_店舗.企業CD"
		xSql = xSql & ",M_店舗.店舗CD"
		xSql = xSql & ",M_店舗.店舗区分"
		xSql = xSql & ",M_店舗.店舗名称 AS 表示名称"
		xSql = xSql & ",CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'"
		xSql = xSql & " THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111)"
		xSql = xSql & " ELSE '9999/99/99'"
		xSql = xSql & " END AS 表示切替日"
		xSql = xSql & ",CASE WHEN M_店舗.更新日付 > M_企業.更新日付 THEN M_店舗.更新日付 ELSE M_企業.更新日付 END AS 更新日付"
		xSql = xSql & " "
		xSql = xSql & "FROM M_店舗"
		xSql = xSql & " LEFT JOIN M_店舗詳細"
		xSql = xSql & " ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xSql = xSql & " AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & " LEFT JOIN M_企業修正"
		xSql = xSql & " ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & " LEFT JOIN M_企業"
		xSql = xSql & " ON M_店舗.企業CD = M_企業.企業CD"
		xSql = xSql & " WHERE M_店舗.FCｵｰﾅｰ企業CD = ?"
		xSql = xSql & " AND M_店舗.真FC区分 = 1"	'←念のため、真FC区分も条件に追加 Rev 13.1.10
		Call rParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)	'FCｵｰﾅｰ企業CD…Numeric(8, 0)
	Case G_CON_FC_MODE_SER 'ザー本部ログオン時
		xSql = xSql & "SELECT"
		xSql = xSql & " row_number() OVER (ORDER BY CASE WHEN TMP店舗.企業CD = ? THEN 0 ELSE TMP店舗.企業CD END, TMP店舗.店舗CD) AS 表示順"
		xSql = xSql & ",TMP店舗.企業CD"
		xSql = xSql & ",TMP店舗.店舗CD"
		xSql = xSql & ",TMP店舗.店舗区分"
		xSql = xSql & ",TMP店舗.店舗名称 AS 表示名称"
		xSql = xSql & ",TMP店舗.表示切替日"
		xSql = xSql & ",TMP店舗.更新日付"
		xSql = xSql & " "
		xSql = xSql & "FROM "
		xSql = xSql & "(SELECT"
		xSql = xSql & " M_店舗.企業CD"
		xSql = xSql & ",M_店舗.店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		xSql = xSql & ",M_店舗.店舗区分"
		xSql = xSql & ",CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'"
		xSql = xSql & " THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111)"
		xSql = xSql & " ELSE '9999/99/99'"
		xSql = xSql & " END AS 表示切替日"
		xSql = xSql & ",CASE WHEN M_店舗.更新日付 > M_企業.更新日付 THEN M_店舗.更新日付 ELSE M_企業.更新日付 END AS 更新日付"
		xSql = xSql & " "
		xSql = xSql & "FROM M_店舗"
		xSql = xSql & " LEFT JOIN M_店舗詳細"
		xSql = xSql & " ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xSql = xSql & " AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & " LEFT JOIN M_企業修正"
		xSql = xSql & " ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & " LEFT JOIN M_企業"
		xSql = xSql & " ON M_店舗.企業CD = M_企業.企業CD"
		xSql = xSql & " "
		xSql = xSql & "WHERE M_店舗.企業CD = ?"
		xSql = xSql & " "
		xSql = xSql & "UNION"
		xSql = xSql & " "
		xSql = xSql & "SELECT"
		xSql = xSql & " M_店舗.企業CD"
		xSql = xSql & ",M_店舗.店舗CD"
		xSql = xSql & ",M_店舗.店舗名称"
		xSql = xSql & ",M_店舗.店舗区分"
		xSql = xSql & ",CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'"
		xSql = xSql & " THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111)"
		xSql = xSql & " ELSE '9999/99/99'"
		xSql = xSql & " END AS 表示切替日"
		xSql = xSql & ",CASE WHEN M_店舗.更新日付 > M_企業.更新日付 THEN M_店舗.更新日付 ELSE M_企業.更新日付 END AS 更新日付"
		xSql = xSql & " "
		xSql = xSql & "FROM M_店舗"
		xSql = xSql & " LEFT JOIN M_店舗詳細"
		xSql = xSql & " ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xSql = xSql & " AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & " LEFT JOIN M_企業修正"
		xSql = xSql & " ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & " LEFT JOIN M_企業"
		xSql = xSql & " ON M_店舗.企業CD = M_企業.企業CD"
		xSql = xSql & " WHERE FCｻﾞｰ企業CD = ?"
		xSql = xSql & " AND M_店舗.真FC区分 = 1"	'←念のため、真FC区分も条件に追加 Rev 13.1.10
		xSql = xSql & ") TMP店舗"
		xSql = xSql & " WHERE 1=1"
		Call rParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
		Call rParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
		Call rParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)	'FCｻﾞｰ企業CD…Numeric(8, 0)
	Case G_CON_FC_MODE_SVR 'SVRログオン時
		xSql = xSql & "SELECT"
		xSql = xSql & " row_number() OVER (ORDER BY CASE WHEN M_店舗.企業CD = ? THEN 0 ELSE M_店舗.企業CD END, M_店舗.店舗CD) AS 表示順"
		xSql = xSql & ",M_店舗.企業CD"
		xSql = xSql & ",M_店舗.店舗CD"
		xSql = xSql & ",M_店舗.店舗区分"
		xSql = xSql & ",CASE WHEN M_企業.企業CD = ? THEN M_店舗.店舗名称 ELSE M_店舗.店舗名称 + '(' + M_企業.企業略称 + ')' END AS 表示名称"
		xSql = xSql & ",CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'"
		xSql = xSql & " THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111)"
		xSql = xSql & " ELSE '9999/99/99'"
		xSql = xSql & " END AS 表示切替日"
		xSql = xSql & ",CASE WHEN M_店舗.更新日付 > M_企業.更新日付 THEN M_店舗.更新日付 ELSE M_企業.更新日付 END AS 更新日付"
		xSql = xSql & " "
		xSql = xSql & "FROM M_企業"
		xSql = xSql & " INNER JOIN M_店舗"
		xSql = xSql & " ON M_企業.企業CD = M_店舗.企業CD"
		xSql = xSql & " LEFT JOIN M_企業修正"
		xSql = xSql & " ON M_企業.企業CD = M_企業修正.企業CD"
		xSql = xSql & " LEFT JOIN M_店舗詳細"
		xSql = xSql & " ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xSql = xSql & " AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & " "
		xSql = xSql & " WHERE EXISTS "
		xSql = xSql & "(SELECT * FROM M_SVR担当店舗"
		xSql = xSql & " WHERE M_SVR担当店舗.企業CD = M_店舗.企業CD"
		xSql = xSql & " AND M_SVR担当店舗.店舗CD = M_店舗.店舗CD"
		xSql = xSql & " AND M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = ?"
		xSql = xSql & " AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = ?"
		xSql = xSql & ")"
		Call rParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
		Call rParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)	'企業CD…Numeric(8, 0)
		Call rParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
		Call rParameterList.AddVarchar(vstrLogonUserId, 8)		'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
	End Select
	
	'生成SQLを返却
	cfGetTenpoSelectSqlSubQuery_Param = xSql
	
End Function


Function cfGetTargetMasterTableName_Param(ByVal vintMode)
'************************************************************************
'*  関数名      : Function cfGetTargetMasterTableName_Param() 
'*  機能概要    : 表示店舗一覧を保持するテーブル名称を取得する
'*  引数        : ByVal vintMode         : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*  戻り値      : テーブル名文字列
'*  備考        : cfGetTargetMasterTableNameと同内容
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	cfGetTargetMasterTableName_Param = ""
	Select Case CInt(vintMode)
	Case G_CON_FC_MODE_NORMAL
		cfGetTargetMasterTableName_Param = "MT_店舗選択表示"
	Case G_CON_FC_MODE_SEE
		cfGetTargetMasterTableName_Param = "MT_店舗選択表示_See"
	Case G_CON_FC_MODE_SER
		cfGetTargetMasterTableName_Param = "MT_店舗選択表示_Sor"
	Case G_CON_FC_MODE_SVR
		cfGetTargetMasterTableName_Param = "MT_店舗選択表示_Svr"
	End Select
End Function


Function cfGetSelectedTenpoSubQuery_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, _
										  ByVal vintTenpoKbn, ByVal vstrKitenDay, ByVal vlngSelectedKigyoCd, ByVal vstrSelectedTenpoIndex, ByRef rParameterList)
'************************************************************************
'*  関数名      : Function cfGetSelectedTenpoSubQuery_Param()
'*  機能概要    : 表示対象店舗セレクトのサブクエリを生成(通常)
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKbn           : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vlngSelectedKigyoCd    : 選択企業CD(IN)
'*              : ByVal vstrSelectedTenpoIndex : 選択店舗表示順(カンマ区切り)(IN)
'*              : ByRef rParameterList         : ParameterListオブジェクト(IN/OUT)
'*  戻り値      : SQL文字列（パラメータ化クエリ対応版）
'*  備考        : ByRef rParameterListには引数に応じてパラメータが追加される。
'*              : 呼出例：
'*              :   Dim xParameterList
'*              :   Set xParameterList = New ParameterList
'*              :   cfGetSelectedTenpoSubQuery_Param(apintFcMode, Session("wk_ComCd"), Session("LogonId"), 9, apstrKitenDay, "0", "1,2,4,5", xParameterList)
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xArray
	Dim xIdx
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 表示企業CD AS 企業CD"
	xSql = xSql & ",表示店舗CD AS 店舗CD"
	xSql = xSql & ",表示順"
	xSql = xSql & ",表示名称 AS 店舗名称"
	xSql = xSql & ",表示店舗区分 AS 店舗区分"
	xSql = xSql & " FROM " & cfGetTargetMasterTableName_Param(vintMode)
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = ?"
	Call rParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)	'ﾛｸﾞｵﾝ企業CD…Numeric(8, 0)
	If CInt(vintMode) = G_CON_FC_MODE_SVR Then
		xSql = xSql & " AND ﾛｸﾞｵﾝﾕｰｻﾞID = ?"
		Call rParameterList.AddVarchar(vstrLogonUserId, 8)	'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
	End If
	Select Case CInt(vintTenpoKbn)
	Case G_CON_TENPO_KBN_TENPO			 '店舗
		xSql = xSql & " AND 表示店舗区分 = 0"
	Case G_CON_TENPO_KBN_TENPO_HONBU	 '店舗+本部
		xSql = xSql & " AND 表示店舗区分 IN (0, 1)"
	Case G_CON_TENPO_KBN_TENPO_HAISOU	 '店舗+配送
		xSql = xSql & " AND 表示店舗区分 IN (0, 2)"
	Case G_CON_TENPO_KBN_HONBU_HAISOU	 '本部+配送
		xSql = xSql & " AND 表示店舗区分 IN (1, 2)"
	Case G_CON_TENPO_KBN_HAISOU			 '配送
		xSql = xSql & " AND 表示店舗区分 = 2"
	End Select
	If CStr(vlngSelectedKigyoCd) <> "0" Then
		xSql = xSql & " AND 表示企業CD = ?"
		Call rParameterList.AddNumeric(vlngSelectedKigyoCd, 8, 0)	'表示企業CD…Numeric(8, 0)
	End If
	If InStr("," & Trim(CStr(vstrSelectedTenpoIndex)) & ",", ",0,") = 0 Then
		xArray = Split(vstrSelectedTenpoIndex, ",")
		
		xSql = xSql & " AND 表示順 IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call rParameterList.AddNumeric(xArray(xIdx), 3, 0)		'表示順…Numeric(3, 0)
		Next
		xSql = xSql & ")"
		
	End If
	If CStr(vstrKitenDay) <> "" Then
		xSql = xSql & " AND 表示切替日 >= ?"
		Call rParameterList.AddVarchar(vstrKitenDay, 10)		'表示切替日…Varchar(10)
	End If
	
	'生成SQLを返却
	cfGetSelectedTenpoSubQuery_Param = xSql
	
End Function


Function cfGetTenpoCd_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, _
							ByVal vintTenpoKbn, ByVal vstrKitenDay, ByVal vlngSelectedKigyoCd, ByVal vintSelectedTenpoIndex, ByRef vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfGetTenpoCd_Param()
'*  機能概要    : 選択店舗表示順から店舗CDを取得する
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKbn           : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vlngSelectedKigyoCd    : 選択企業CD(IN)
'*              : ByVal vintSelectedTenpoIndex : 選択店舗表示順(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : 店舗CD（見つからなかった場合は0）
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 13.11.25 vintSelectedTenpoIndexにNULLチェックを追加 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTemp
	
	If IsNull(vintSelectedTenpoIndex) Then
		cfGetTenpoCd_Param = 0
		Exit Function
	End if
	If CStr(vintSelectedTenpoIndex) = "" Then
		cfGetTenpoCd_Param = 0
		Exit Function
	End if
	
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 表示店舗CD AS 店舗CD"
	xSql = xSql & " FROM " & cfGetTargetMasterTableName_Param(vintMode)
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = ?"
	Call xParameterList.AddNumeric(vlngLogonKigyoCd, 8, 0)	'ﾛｸﾞｵﾝ企業CD…Numeric(8, 0)
	If CInt(vintMode) = G_CON_FC_MODE_SVR Then
		xSql = xSql & " AND ﾛｸﾞｵﾝﾕｰｻﾞID = ?"
		Call xParameterList.AddVarchar(vstrLogonUserId, 8)	'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
	End If
	Select Case CInt(vintTenpoKbn)
	Case G_CON_TENPO_KBN_TENPO			 '店舗
		xSql = xSql & " AND 表示店舗区分 = 0"
	Case G_CON_TENPO_KBN_TENPO_HONBU	 '店舗+本部
		xSql = xSql & " AND 表示店舗区分 IN (0, 1)"
	Case G_CON_TENPO_KBN_TENPO_HAISOU	 '店舗+配送
		xSql = xSql & " AND 表示店舗区分 IN (0, 2)"
	Case G_CON_TENPO_KBN_HONBU_HAISOU	 '本部+配送
		xSql = xSql & " AND 表示店舗区分 IN (1, 2)"
	Case G_CON_TENPO_KBN_HAISOU			 '配送
		xSql = xSql & " AND 表示店舗区分 = 2"
	End Select
	xSql = xSql & " AND 表示企業CD = ?"
	Call xParameterList.AddNumeric(vlngSelectedKigyoCd, 8, 0)		'表示企業CD…Numeric(8, 0)
	xSql = xSql & " AND 表示順 = ?"
	Call xParameterList.AddNumeric(vintSelectedTenpoIndex, 3, 0)	'表示順…Numeric(3, 0)
	If CStr(vstrKitenDay) <> "" Then
		xSql = xSql & " AND 表示切替日 >= ?"
		Call xParameterList.AddVarchar(vstrKitenDay, 10)		'表示切替日…Varchar(10)
	End If
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "cfGetTenpoCd_Param(common.asp)", "selectbox_param", vblnLogFlg)
	Case SQL_NG,SQL_DATA_NONE
		cfGetTenpoCd_Param = 0
	Case Else
		'SQL_SUCCESS
		cfGetTenpoCd_Param = CInt(xTemp)
	End Select
	Set xParameterList = Nothing
	
End Function


Function cfJudgeHeitenTenpo_Param(ByVal vintMode, ByVal vlngLogonKigyoCd, ByVal vstrLogonUserId, ByVal vintTenpoKbn, ByVal vstrKitenDay, ByVal vlngSelectedKigyoCd, ByVal vstrSelectedTenpoIndex, ByVal vblnLogFlg)
'************************************************************************
'*  関数名      : Function cfJudgeHeitenTenpo_Param()
'*  機能概要    : 閉店店舗かどうか判断
'*  引数        : ByVal vintMode               : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR(IN)
'*              : ByVal vlngLogonKigyoCd       : ログオン企業CD(IN)
'*              : ByVal vstrLogonUserId        : ログオンユーザID(IN)
'*              : ByVal vintTenpoKbn           : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て(IN)
'*              : ByVal vstrKitenDay           : 基点日(IN)
'*              : ByVal vlngSelectedKigyoCd    : 選択企業CD(IN)
'*              : ByVal vstrSelectedTenpoIndex : 選択店舗表示順(カンマ区切り)(IN)
'*              : ByVal vblnLogFlg             : デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値      : SQL_SUCCESS   : 閉店店舗でない
'*              : SQL_DATA_NONE : 閉店店舗
'*              : SQL_NG        : DBｴﾗｰ
'*  備考        : DB接続してから呼び出すこと
'*              : 呼出例：cfJudgeHeitenTenpo_Param(apintFcMode, Session("wk_ComCd"), Session("LogonId"), 9, apstrKitenDay, "0", "1,2,3", apblnConst_DebugMode)
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xReturnValue
	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 企業CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & " FROM "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(vintMode, vlngLogonKigyoCd, vstrLogonUserId, vintTenpoKbn, vstrKitenDay, vlngSelectedKigyoCd, vstrSelectedTenpoIndex, xParameterList)
	xSql = xSql & ") WK_選択店舗"
	'SQL実行
	xReturnValue = cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "cfJudgeHeitenTenpo_Param(common.asp)", "selectbox_param", vblnLogFlg)
	Set xParameterList = Nothing
	
	cfJudgeHeitenTenpo_Param = xReturnValue
	
End Function


Function cfSessionCheck_t_Select_Param()
'************************************************************************
'*  関数名      : Function cfSessionCheck_t_Select_Param() 
'*  機能概要    : 新システム向けセッションチェック(SelectBox用)
'*  引数        : 無し
'*  戻り値      : True:チェックOK、False:チェックNG
'*  備考        : cfSessionCheck_t_Selectと同内容
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'************************************************************************
    
    cfSessionCheck_t_Select_Param = cfValidateSessionConnection()
    
End Function


Function cfGetNoSelectLabelName(ByVal vintNoSelectLabelType)
'************************************************************************
'*  関数名      : Function cfGetNoSelectLabelName() 
'*  機能概要    : 選択なし項目のラベル名称を取得する
'*  引数        : ByVal vintNoSelectLabelType : 選択なし項目のラベル区分(IN)
'*  戻り値      : 選択なし項目のラベル名称
'*  備考        : 
'*  更新履歴    : Rev 13.12.2  新規作成 by 吉村
'*              : Rev 13.12.20 "全企業"と"全営業所"を追加 by 吉村
'*              : Rev 16.1.12  区分追加対応 by 鈴木
'*              : Rev 16.2.4   選択無し表示ラベルの区分追加(OB) by 八太
'*              : Rev 17.2.2   選択無し表示ラベルの区分追加(全ての部門) by 力久
'*              : Rev 17.2.6   選択無し表示ラベルの区分追加(メニューグループ、メニュー部門、メニュー分類、食材分類) by 森川
'*              : Rev 17.3.1   選択無し表示ラベルの区分追加(時間帯) by 吉村
'*              : Rev 17.11.16 選択無し表示ラベルの区分追加(科目、配送パターン) by 吉村み
'*              : Rev 18.4.17  選択無し表示ラベルの区分追加(発注分類) by 吉村
'************************************************************************
	Select Case CInt(vintNoSelectLabelType)
	Case G_CON_NOSELECT_LABEL_TYPE_SHITEINASHI
		cfGetNoSelectLabelName  = "指定無し"
	Case G_CON_NOSELECT_LABEL_TYPE_KIHONHAISOU
		cfGetNoSelectLabelName  = "基本配送"
	Case G_CON_NOSELECT_LABEL_TYPE_ALL_KIGYO
		cfGetNoSelectLabelName  = "全企業"
	Case G_CON_NOSELECT_LABEL_TYPE_ALL_EIGYOSHO
		cfGetNoSelectLabelName  = "全営業所"
	Case G_CON_NOSELECT_LABEL_TYPE_BLANK
		cfGetNoSelectLabelName  = "　"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_GYOTAI
		cfGetNoSelectLabelName  = "全ての業態"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO
		cfGetNoSelectLabelName  = "全ての店舗"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_CHIKU
		cfGetNoSelectLabelName  = "全ての地区"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_DAIBUNRUI
		cfGetNoSelectLabelName  = "全ての大分類"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_CHUBUNRUI
		cfGetNoSelectLabelName  = "全ての中分類"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_SHIIRESAKI
		cfGetNoSelectLabelName  = "全ての仕入先"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_EIGYOSHO
		cfGetNoSelectLabelName  = "全ての営業所"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO
        cfGetNoSelectLabelName  = "全ての企業"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_ORDERBOOK
        cfGetNoSelectLabelName  = "全てのオーダーブック"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_BUMON
        cfGetNoSelectLabelName  = "全ての部門"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_GROUP
        cfGetNoSelectLabelName  = "全てのメニューグループ"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_BUMON
        cfGetNoSelectLabelName  = "全てのメニュー部門"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_MENU_BUNRUI
        cfGetNoSelectLabelName  = "全てのメニュー分類"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_SHOKUZAIBUNRUI
        cfGetNoSelectLabelName  = "全ての食材大分類"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_TIME_ZONE
        cfGetNoSelectLabelName  = "全ての時間帯"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_KAMOKU
        cfGetNoSelectLabelName  = "全ての科目"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_HAISOU_PATTERN
        cfGetNoSelectLabelName  = "全ての配送パターン"
    Case G_CON_NOSELECT_LABEL_TYPE_EVERY_HACCHU_BUNRUI
        cfGetNoSelectLabelName  = "全ての発注分類"
    Case Else
		cfGetNoSelectLabelName  = "選択無し"
	End Select
End Function

%>
