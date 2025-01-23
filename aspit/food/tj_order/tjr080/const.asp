<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'*              : Rev 19.10.2  No.19_024  納品明細書の検索項目追加2(s-1003) (2次フェーズ) by 藤本
'*              : Rev 20.1.29  No.34 店舗価格、本部価格の表示の改修（s-1014）
'*              : Rev 23.4.28  V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 24.1.11 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 森口
'*              : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）   by 山下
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
apintConst_SystemPortalId = SYS_PORTAL_ID_SHIIRE

'【タイトル】
Const P_CON_TITLE_BROWSER = "納品明細書"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 10003
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目説明】
'不要

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType    '管理者か否か
apstrComType		 = Trim(Session("ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION			                （M_企業選択を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI			                （M_企業仕入先を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO			                （M_仕入先営業所設定を参照）
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION	                （M_店舗仕入先選択を参照）
'4:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO    (M_店舗仕入先選択とM_仕入先営業所設定を参照)
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = False

'【営業所無しユーザ全営業所操作フラグ】
Dim apEigyoshoResultFlg

'【配送ルートグループ・配送ルート存在チェック】
Dim apblnHaisouRouteFlg

'【電子帳簿保存利用仕入先判断フラグ】
Dim apDenshiChoboFlg

'【参照不可店舗の除外フラグ】
Dim apintExcludeUnavailable
apintExcludeUnavailable = 1

'【ログオン仕入先・企業CD】
Dim aplngLogonShiiresakiCd
aplngLogonShiiresakiCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン営業所CD】
Dim apintLogonEigyoshoCd
apintLogonEigyoshoCd	= cfTryCInt(Trim(Session("wk_BrcCd")), 0)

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
Const P_CON_SHORI_MODE_MEISAI	 = 1	'明細検索・表示画面表示

'【エラーコード】
Const P_CON_ERROR_CODE_JUCHUKIHON_NONE      = 1
Const P_CON_ERROR_CODE_KIGYO_NONE           = 2
Const P_CON_ERROR_CODE_SHIIRESAKI_NONE      = 3
Const P_CON_ERROR_CODE_TENPO_NONE           = 4
Const P_CON_ERROR_CODE_KAMOKU_NONE          = 5
Const P_CON_ERROR_CODE_ERROR_ELSE           = 99


'【区分値】
'検索条件
Const P_CON_MEISAI_KENSAKU_SUCCESS = 1	'処理成功
Const P_CON_MEISAI_KENSAKU_NONE    = 2	'データ無し
Const P_CON_MEISAI_KENSAKU_ERROR   = 3	'処理エラー
Const P_CON_MEISAI_KENSAKU_WAIT    = 4  'ワーク作成処理完了待ち

'出力形式
Const P_CON_OUTPUT_FORM_MEISAI_SINGLE       = 0   '単票(6行明細)
Const P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO   = 1   '一覧(6行明細×4伝票)

'伝票
Const P_CON_DENPYO_FILTER_ALL              = 0   '全伝票
Const P_CON_DENPYO_FILTER_ORDER_INPUT      = 1   '発注入力分
Const P_CON_DENPYO_FILTER_NEW              = 2   '新規伝票(追加伝票+返品伝票)
Const P_CON_DENPYO_FILTER_ADD              = 3   '追加伝票
Const P_CON_DENPYO_FILTER_RETURNS          = 4   '返品伝票

'出力区分
Const P_CON_OUTPUT_KUBUN_FIXED = 0  '確定分のみ
Const P_CON_OUTPUT_KUBUN_ALL   = 1  '全て

'出力順
Const P_CON_OUTPUT_ORDER_DENPYO     = 0  '伝票毎
Const P_CON_OUTPUT_ORDER_MAIN_SUB   = 1  '納品明細書・納品明細書(控)ごと

'伝票発行
Const P_CON_DENPYO_PUBLISH_NOTYET    = 0    '未発行
Const P_CON_DENPYO_PUBLISH_PUBLISHED = 1    '発行済
Const P_CON_DENPYO_PUBLISH_ALL       = 2    '全て

'発注区分
Const P_CON_HACCHU_KUBUN_WEB_DAT            = 0     'WEB(DAT)
Const P_CON_HACCHU_KUBUN_FTP                = 1     'FTP
Const P_CON_HACCHU_KUBUN_WEB                = 2     'WEB
Const P_CON_HACCHU_KUBUN_FAX                = 3     'FAX
Const P_CON_HACCHU_KUBUN_NOT_PARTICIPATE    = 4     '未参加

'伝票区分
Const P_CON_DENPYO_KUBUN_SHIIRE             = 0     '仕入
Const P_CON_DENPYO_KUBUN_HENPIN             = 1     '返品
Const P_CON_DENPYO_KUBUN_TAX_ADJUST         = 2     '消費税調整

'更新ﾌﾗｸﾞ
Const P_CON_KOUSHIN_FLG_SHIIRESAKI          = 0     '仕入先
Const P_CON_KOUSHIN_FLG_KIGYO               = 9     '企業

'ラベル種別
Const P_CON_LABEL_TYPE_URIAGEBI             = 0     '売上日
Const P_CON_LABEL_TYPE_NOHINBI              = 1     '納品日

'表示順
Const P_CON_ORDER_KIGYO_TENPO_BUMON_DENPYO  = 0     '企業CD、企業伝票番号順 (企業CD、店舗CD(部門CD)、企業伝票番号順)
Const P_CON_ORDER_HAISOUROUTE_DENPYO        = 1     '配送ルート、企業伝票番号順

'【SVJ_納品明細書・表示ﾌﾗｸﾞ】
Const P_CON_WK_NOHINMEISAI_DISPFLG_DENPYOSUM                    = 0     '伝票計
Const P_CON_WK_NOHINMEISAI_DISPFLG_MEISAI                       = 1     '明細
Const P_CON_WK_NOHINMEISAI_DISPFLG_BIKOU                        = 2     '備考
Const P_CON_WK_NOHINMEISAI_DISPFLG_EMPTYLINE_KAMOKUSUM          = 3     '科目計前の空行
Const P_CON_WK_NOHINMEISAI_DISPFLG_KAMOKUSUM                    = 4     '科目計
Const P_CON_WK_NOHINMEISAI_DISPFLG_EMPTYLINE_ALLSUM             = 5     '総合計前の空行
Const P_CON_WK_NOHINMEISAI_DISPFLG_SUM_1                        = 6     '合計行1
Const P_CON_WK_NOHINMEISAI_DISPFLG_SUM_2                        = 7     '合計行2
Const P_CON_WK_NOHINMEISAI_DISPFLG_ALLSUM                       = 8     '総合計


'【Ajax処理モード】
Const P_CON_AJAX_MEISAI_MODE                = 1     '明細表示
Const P_CON_AJAX_PUBLISH_MODE               = 2     '帳票発行（未発行全件）
Const P_CON_AJAX_PAGEMOVE_MODE              = 3     'ページ遷移
Const P_CON_AJAX_SELECT_PUBLISH_MODE        = 4     '選択データ発行
Const P_CON_AJAX_PUBLISH_FROM_URIAGEDENPYO  = 5     '売上伝票にて作成分の発行
Const P_CON_AJAX_ALL_SELECTED_ON            = 6     '全選択
Const P_CON_AJAX_ALL_SELECTED_OFF           = 7     '全選択解除

'【明細項目】
Dim P_CON_COL_KIGYO_CD                         '企業CD
Dim P_CON_COL_KIGYO_NAME                       '企業名
Dim P_CON_COL_DENPYO_NUMBER                    '伝票番号
Dim P_CON_COL_TENPO_CD                         '店舗CD
Dim P_CON_COL_TENPO_NAME                       '店舗名
Dim P_CON_COL_BUMON_CD                         '部門CD
Dim P_CON_COL_BUMON_NAME                       '部門名称
Dim P_CON_COL_DENPYO_SUM                       '合計金額
Dim P_CON_COL_URIAGE_DATE                      '売上日
Dim P_CON_COL_HACCHU_DATE                      '発注日
Dim P_CON_COL_NOHIN_DATE                       '納品日
Dim P_CON_COL_DENPYO_KUBUN                     '伝票区分
Dim P_CON_COL_FC_OWNER_FLG                     'FCオーナー企業優先ﾌﾗｸﾞ
Dim P_CON_COL_FC_OWNER_KIGYO_CD                'FCオーナー企業CD
Dim P_CON_COL_FC_OWNER_KIGYO_NAME              'FCオーナー企業名
Dim P_CON_COL_SELECT_FLG                       '選択ﾌﾗｸﾞ
Dim P_CON_COL_SHIIRESAKI_NAME                  '仕入先名
Dim P_CON_COL_TENPO_SHIIRE_TANKA_KUBUN        '店舗仕入単価設定区分
Dim P_CON_COL_NOHINSAKI_NAME                   '納品先名称
Dim P_CON_COL_DENPYO_PUBLISH_KUBUN             '伝票発行区分
Dim P_CON_COL_KOUSHIN_FLG                      '更新ﾌﾗｸﾞ
Dim P_CON_COL_HAISOUPATTERN_CD                 '配送ﾊﾟﾀｰﾝCD
Dim P_CON_COL_HAISOUPATTERN_NAME               '配送ﾊﾟﾀｰﾝ名称
Dim P_CON_COL_TARGET_TABLE_KUBUN               '対象テーブル区分(1:[SVJ_納品明細書]など 2:[SVJ_納品明細書k]など)
    
'売上日検索モード(aplngUriagebiSearchMode)
Const P_CON_URIAGEBI_SEARCH_MODE_NONE          = 0 '対象なし
Const P_CON_URIAGEBI_SEARCH_MODE_BEFORE_REDUCE = 1 '軽減税率より前
Const P_CON_URIAGEBI_SEARCH_MODE_AFTER_REDUCE  = 2 '軽減税率以降
Const P_CON_URIAGEBI_SEARCH_MODE_BOTH          = 3 '軽減税率を跨ぐ
    
Const P_CON_KIGYO_CODE                              = 0  '企業CD
Const P_CON_SUM_MONEY                               = 1  '合計金額
Const P_CON_SUM_COLUMN_EXCLUDETAX_SUM               = 2  '合計欄_税抜合計
Const P_CON_SUM_COLUMN_TAX_MONEY                    = 3  '合計欄_消費税
Const P_CON_SUM_COLUMN_INCLUDETAX_SUM               = 4  '合計欄_税込合計
Const P_CON_SUM_COLUMN_EXCLUDETAX_SUM_OLD           = 5  '合計欄_旧税率_税抜合計
Const P_CON_SUM_COLUMN_TAX_MONEY_OLD                = 6  '合計欄_旧税率_消費税
Const P_CON_SUM_COLUMN_INCLUDETAX_SUM_OLD           = 7  '合計欄_旧税率_税込合計
Const P_CON_SUM_COLUMN_UCHIZEI_SUM_OLD              = 8  '合計欄_旧税率_内税込合計
Const P_CON_SUM_COLUMN_REDUCED_TAX_RATE             = 9  '合計欄_軽減税率_税率値
Const P_CON_SUM_COLUMN_EXCLUDETAX_REDUCED           = 10 '合計欄_軽減税率_税抜合計"
Const P_CON_SUM_COLUMN_TAX_MONEY_REDUCED            = 11 '合計欄_軽減税率_消費税
Const P_CON_SUM_COLUMN_INCLUDETAX_REDUCED           = 12 '合計欄_軽減税率_税込合計"
Const P_CON_SUM_COLUMN_UCHIZEI_REDUCED              = 13 '合計欄_軽減税率_内税込合計"
Const P_CON_SUM_COLUMN_STANDARD_TAX_RATE            = 14 '合計欄_標準税率_税率値
Const P_CON_SUM_COLUMN_EXCLUDETAX_STANDARD          = 15 '合計欄_標準税率_税抜合計"
Const P_CON_SUM_COLUMN_TAX_MONEY_STANDARD           = 16 '合計欄_標準税率_消費税
Const P_CON_SUM_COLUMN_INCLUDETAX_STANDARD          = 17 '合計欄_標準税率_税込合計"
Const P_CON_SUM_COLUMN_UCHIZEI_STANDARD             = 18 '合計欄_標準税率_内税込合計"
Const P_CON_SUM_COLUMN_HIKAZEI                      = 19 '合計欄_非課税合計
Const P_CON_TAX_RATE_CALCULATE_METHOD_KUBUN         = 20 '消費税計算方法区分
Const P_CON_TAX_RATE_CALCULATE_METHOD_CHANGE_DATE   = 21 '消費税計算方法切替日
Const P_CON_URIAGEBI                                = 22 '売上日

'単票
Const P_CON_DENPYO_NUMBER                           = 23 '伝票番号
Const P_CON_TAX_OUTPUT_KUBUN                        = 24 '税出力区分

'4伝票
Const P_CON_TAX_CALCULATE_KUBUN                     = 23 '消費税計算区分
Const P_CON_NOUHINBI                                = 24 '納品日
Const P_CON_TENPO_CODE                              = 25 '店舗CD
Const P_CON_BUMON_CODE                              = 26 '部門CD
Const P_CON_SHIIRESAKI_CODE                         = 27 '仕入先CD
Const P_CON_EIGYOSHO_CODE                           = 28 '営業所CD
Const P_CON_HAISOU_CODE                             = 29 '配送ﾊﾟﾀｰﾝCD
        
'処理対象テーブル区分
Const P_CON_SHORI_TARGET_TABLE_BEFORE_REDUCE = 1 '[SVJ_納品明細書]など
Const P_CON_SHORI_TARGET_TABLE_AFTER_REDUCE  = 2 '[SVJ_納品明細書k]など


'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 5

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100
    
'【テーブル登録件数】
Dim apintCntDenshiChobo          '電子帳簿保存伝票登録件数


%>
