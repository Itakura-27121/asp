<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.11.21 新規作成 by 内田
'*              : Rev 14.05.22  追加配送機能追加 by 内田
'*              : Rev 19.4.2   No.19_005 配送確認カレンダの祝日表示改修(s-928) by 末永
'************************************************************************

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
Const P_CON_TITLE_BROWSER = "配送確認カレンダ"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle_Title

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13006	'サブタイトルID
Const P_CON_SUB_TITLE_NO = 0	    'サブタイトル枝番
Dim apstrTitle_SubTitle

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
apstrComType        = Trim(Session("ComType"))
apstrWkComType		= Trim(Session("wk_ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【ログオン企業CDor仕入先CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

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

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION（M_企業選択を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI（M_企業仕入先を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO（M_仕入先営業所設定を参照）
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION（M_店舗仕入先選択を参照）
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 180000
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

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = False

'【処理モード】
Const P_CON_SHORI_MODE_MEISAI	    = 1	'明細検索・表示画面表示

Const P_CON_MEISAI_RESULT_SUCCESS	= 1	'処理成功
Const P_CON_MEISAI_RESULT_DATA_NONE	= 2	'データ無し
Const P_CON_MEISAI_RESULT_ERROR		= 3	'処理エラー
Const P_CON_MEISAI_RESULT_TIME_OUT	= 4	'タイムアウト

'表示パターン
Const P_CON_KENSAKU_HAISO           = 0	'配送情報
Const P_CON_KENSAKU_SHIME           = 1	'締情報
Const P_CON_KENSAKU_HAISOSHIME      = 2 '配送・締情報

'表示単位
Const P_CON_KENSAKU_TENPO_TANI      = 1 '店舗単位
Const P_CON_KENSAKU_SHIIRESAKI_TANI = 2 '仕入先単位

'仕入先・配送部門区分
Const P_CON_SHIIREHAISO_KBN_SHIIRE  = 0 '仕入先
Const P_CON_SHIIREHAISO_KBN_HAISO   = 1 '配送部門


'【列INDEX】
'-- 対象店舗データ
Const P_CON_COL_TARGET_KIGYO_NM 	= 0		    '-- 企業略称
Const P_CON_COL_TARGET_TENPO_CD		= 1		    '-- 店舗CD
Const P_CON_COL_TARGET_TENPO_NM	    = 2		    '-- 店舗名称
Const P_CON_COL_TARGET_CHIKU_CD		= 3		    '-- 地区CD
Const P_CON_COL_TARGET_KIGYO_CD  	= 4		    '-- 企業CD
Const P_CON_COL_TARGET_KIGYO_CDL	= 5		    '-- 企業CDL
Const P_CON_COL_TARGET_KIGYO_NML	= 6		    '-- 企業名称L
Const P_CON_COL_TARGET_KIGYO_NMR    = 7		    '-- 企業名称R

'-- 配送ﾊﾟﾀｰﾝデータ
Const P_CON_COL_PATTERN_SHIIRE_CD 	= 0		    '-- 仕入先CD or 配送部門CD
Const P_CON_COL_PATTERN_HAISO_CD	= 1		    '-- 配送ﾊﾟﾀｰﾝCD
Const P_CON_COL_PATTERN_EIGYO_CD    = 2		    '-- 営業所CD or 地区CD
Const P_CON_COL_PATTERN_TENPO_CD	= 3		    '-- 店舗CD
Const P_CON_COL_PATTERN_HOLIDAY_SP  = 4		    '-- 祝祭日休業設定
Const P_CON_COL_PATTERN_SHIIRE_NM	= 5		    '-- 仕入先名称 or 配送部門名称
Const P_CON_COL_PATTERN_T_EIGYO_CD	= 6		    '-- 店舗営業所CD or 店舗地区CD
Const P_CON_COL_PATTERN_YUSEN	    = 7		    '-- 優先順位

'-- SVM_配送確認カレンダ2014
Const P_CON_COL_SVM_SESSION_ID 	  = 0		    '-- SESSIONID
Const P_CON_COL_SVM_SYSDATE 	  = 1		    '-- 作成日時
Const P_CON_COL_SVM_KIGYO_CD 	  = 2		    '-- 企業CD
Const P_CON_COL_SVM_KIGYO_CDL 	  = 3		    '-- 企業CDL
Const P_CON_COL_SVM_KIGYO_NML 	  = 4		    '-- 企業名称L
Const P_CON_COL_SVM_SHIIRE_CD 	  = 5		    '-- 仕入先CD
Const P_CON_COL_SVM_SHIIRE_NM 	  = 6		    '-- 仕入先名称
Const P_CON_COL_SVM_TENPO_CD 	  = 7		    '-- 店舗CD
Const P_CON_COL_SVM_TENPO_NM 	  = 8		    '-- 店舗名称
Const P_CON_COL_SVM_KIGYO_NMR 	  = 9		    '-- 企業名称R
Const P_CON_COL_SVM_HAISO_CD 	  = 10		    '-- 配送ﾊﾟﾀｰﾝCD
Const P_CON_COL_SVM_HAISO_NM 	  = 11		    '-- 配送ﾊﾟﾀｰﾝ名称
Const P_CON_COL_SVM_HACCHUBI_1 	  = 12		    '-- 発注日1
Const P_CON_COL_SVM_DISP_DAY_1 	  = 43		    '-- 表示日01
Const P_CON_COL_SVM_DISP_MON_1 	  = 74		    '-- 表示月01
Const P_CON_COL_SVM_SENTAKU_FLG   = 105		    '-- 選択判定ﾌﾗｸﾞ
Const P_CON_COL_SVM_KOUMOKU_FLG   = 106		    '-- 項目判定ﾌﾗｸﾞ
Const P_CON_COL_SVM_START_DATE 	  = 107		    '-- 納品日開始日付
Const P_CON_COL_SVM_NOHIN_KBN 	  = 108		    '-- 当日納品区分
Const P_CON_COL_SVM_PRIORITY  	  = 109		    '-- 優先順位
Const P_CON_COL_SVM_HOLIDAY_1 	  = 110		    '-- 祝日1
Const P_CON_COL_SVM_HOLIDAY_2 	  = 111		    '-- 祝日2
Const P_CON_COL_SVM_HOLIDAY_3 	  = 112		    '-- 祝日3
Const P_CON_COL_SVM_HOLIDAY_4 	  = 113		    '-- 祝日4
Const P_CON_COL_SVM_HOLIDAY_5 	  = 114		    '-- 祝日5
Const P_CON_COL_SVM_GROUP_KEY 	  = 115		    '-- ｸﾞﾙｰﾌﾟ判定ｷｰ
Const P_CON_COL_SVM_OUTPUT_FLG 	  = 116		    '-- 出力帳票ﾌﾗｸﾞ
Const P_CON_COL_SVM_ADD_HAISO_FLG = 118		    '-- 追加配送ﾌﾗｸﾞ
Const P_CON_COL_SVM_HOLIDAY_6 	  = 119		    '-- 祝日6
Const P_CON_COL_SVM_HOLIDAY_7 	  = 120		    '-- 祝日7
Const P_CON_COL_SVM_HOLIDAY_8 	  = 121		    '-- 祝日8
Const P_CON_COL_SVM_HOLIDAY_9 	  = 122		    '-- 祝日9
Const P_CON_COL_SVM_HOLIDAY_10 	  = 123		    '-- 祝日10

%>
