<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        :
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'************************************************************************

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TA_CSS '画面に合わせて'
    apstrProgramCss = "../tafb30/default.css?20140324b"
    apstrProgramJs  = "../tafb30/default.js?20140324a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "営業コメント入力"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 1001
Const P_CON_SUB_TITLE_NO = 0

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
Dim apblnIsTenpo    '店舗ユーザログインの場合True
apstrComType    = Trim(Session("ComType"))
apstrWkComType  = Trim(Session("wk_ComType"))
apblnIsAspit    = (apstrComType = CON_ASPIT)
apblnIsTenpo    = (apstrWkComType = CON_TENPO)

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン店舗CD】
Dim apintLogonTenpoCd
apintLogonTenpoCd   = cfTryCInt(Trim(Session("wk_BrcCd")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId    = Trim(Session("LogonId"))

'【ログオン企業CD(管理者ログオン含)】
Dim aplngAllLogonKigyoCd
aplngAllLogonKigyoCd   = cfTryCLng(Trim(Session("ComCd")), 0)

'【サーバー名】
Dim apstrServerName
apstrServerName     = cfGetServerName()

'【店舗区分】
'0:G_CON_TENPO_KBN_TENPO（店舗）
'1:G_CON_TENPO_KBN_TENPO_HONBU（店舗+本部）
'2:G_CON_TENPO_KBN_TENPO_HAISOU（店舗+配送）
'3:G_CON_TENPO_KBN_HONBU_HAISOU（本部+配送）
'4:G_CON_TENPO_KBN_HAISOU（配送）
'9:G_CON_TENPO_KBN_ALL（全て）
'※店舗関連共通部品の未使用時は不要
Dim apintTenpoKbn
apintTenpoKbn = G_CON_TENPO_KBN_TENPO

'【処理モード】
Const P_CON_SHORI_MODE_KENSAKU    = 1    '検索画面


'【区分値】
'権限項目設定区分
Const P_CON_KENGENSET_NIPO           = 1 '営業日報権限
Const P_CON_KENGENSET_KAITO_KAKUNIN  = 2 '回答/登録権限
'権限項目設定明細区分(回答/確認設定)
Const P_CON_KENGENMEISAI_KAITO_KAKUNIN_YOUKAITO    = 1 '要回答
Const P_CON_KENGENMEISAI_KAITO_KAKUNIN_YOUKAKUNIN  = 2 '要確認
Const P_CON_KENGENMEISAI_KAITO_KAKUNIN_KAKUNINHUYO = 3 '確認不要
'ﾌﾟﾛｸﾞﾗﾑ権限項目設定(回答/確認設定)
Const P_CON_KAITO_KAKUNIN_KBN_YOUKAITO     = 0
Const P_CON_KAITO_KAKUNIN_KBN_YOUKAKUNIN   = 1
Const P_CON_KAITO_KAKUNIN_KBN_KAKUNINHUYO  = 2
'売上コメント：列区分
Const P_CON_COLKBN_DAY   = 1
Const P_CON_COLKBN_WEEK  = 2
Const P_CON_COLKBN_MONTH = 3
'コメント情報部：絞り込みセレクトボックス
Const P_CON_JOTAI_SHIBORIKOMI_ALL             = 0 '全て
Const P_CON_JOTAI_SHIBORIKOMI_KAITOZUMI_ONLY  = 1 '回答済のみ
Const P_CON_JOTAI_SHIBORIKOMI_MIKAITO_ONLY    = 2 '未回答のみ(確認済)
Const P_CON_JOTAI_SHIBORIKOMI_MIKAKUNIN_ONLY  = 3 '未確認のみ
'コメント情報部表示項目
Const P_CON_KAITO_KIGYOCD  = 0 '回答者企業CD
Const P_CON_KAITO_USERID   = 1 '回答者ﾕｰｻﾞID
Const P_CON_KAITO_NAME     = 2 '回答者名
Const P_CON_NIPO_KIGYOCD   = 3 '日報入力者企業CD
Const P_CON_NIPO_USERID    = 4 '日報入力者ﾕｰｻﾞID
Const P_CON_NIPO_NAME      = 5 '日報入力者名
Const P_CON_HOUKO          = 6 '回答方向
Const P_CON_KAKUNIN        = 7 '確認状態
Const P_CON_KAKUNINDATE    = 8 '確認日時
Const P_CON_KAITO          = 9 '回答状態
Const P_CON_KAITODATE      = 10 '回答日時
Const P_CON_YOKYU          = 11 '要求日時
Const P_CON_COMMENT        = 12'ｺﾒﾝﾄ
Const P_CON_TOUROKUDATE    = 13'登録日時
Const P_CON_H_HOUKO        = 14'(ヘッダー)回答方向
Const P_CON_H_NIPO_KIGYOCD = 15'(ヘッダー)日報入力者企業CD
Const P_CON_H_NIPO_USERID  = 16'(ヘッダー)日報入力者ﾕｰｻﾞID
Const P_CON_H_NIPO_NAME    = 17'(ヘッダー)日報入力者名
Const P_CON_H_KAKUNIN      = 18'(ヘッダー)確認状態
Const P_CON_H_KAKUNINDATE  = 19'(ヘッダー)確認日時
Const P_CON_H_KAITO        = 20'(ヘッダー)回答状態
Const P_CON_H_KAITODATE    = 21'(ヘッダー)回答日時
Const P_CON_H_YOKYUDATE    = 22'(ヘッダー)要求日時
Const P_CON_H_TOUROKUDATE  = 23'(ヘッダー)登録日時
'回答者指定表示項目
Const P_CON_ANSWERER_KAITO_KIGYOCD       = 0 '回答者企業CD
Const P_CON_ANSWERER_KAITO_USERID        = 1 '回答者ﾕｰｻﾞID
Const P_CON_ANSWERER_KAITO_NAME          = 2 '回答者名
Const P_CON_ANSWERER_KENGEN_MEISAIKBN    = 3'権限項目設定明細区分
Const P_CON_ANSWERER_KAITOCOMMENT_EXIST  = 4'回答ｺﾒﾝﾄ状況
'集計区分
Const P_CON_SYUKEI_DAY   = 1   '日別
Const P_CON_SYUKEI_WEEK  = 2   '週別
Const P_CON_SYUKEI_MONTH = 3   '月別
'実績項目事前取得項目配列インデックス----
'配列行
Const P_CON_SYUKEI_DAY_THISYEAR   = 0   '日別・当年
Const P_CON_SYUKEI_DAY_SAMEDAY    = 1   '日別・前年同日
Const P_CON_SYUKEI_DAY_SAMEWEEK   = 2   '日別・前年同曜日
Const P_CON_SYUKEI_WEEK_THISYEAR  = 3   '週別・当年
Const P_CON_SYUKEI_WEEK_SAMEDAY   = 4   '週別・前年同日
Const P_CON_SYUKEI_WEEK_SAMEWEEK  = 5   '週別・前年同曜日
Const P_CON_SYUKEI_MONTH_THISYEAR = 6   '月別・当年
Const P_CON_SYUKEI_MONTH_SAMEDAY  = 7   '月別・前年同日
Const P_CON_SYUKEI_MONTH_SAMEWEEK = 8   '月別・前年同曜日
Const P_CON_SYUKEI_MAX            = 8   '配列行の最大値
'配列列
Const P_CON_DENPYOKINGAKU    = 0  '伝票合計金額_店舗
Const P_CON_JINKENHI_KINTAI  = 1  '人件費_勤怠
Const P_CON_JINKENHI_JISSEKI = 2  '人件費_経費実績
Const P_CON_JINKENHI_YOSAN   = 3  '人件費_経費予算
Const P_CON_KEIHIDAY_JISSEKI = 4  '経費日単位_経費実績
Const P_CON_KEIHIDAILYRATE_JISSEKI = 5  '経費日割_経費実績
Const P_CON_KEIHIDAY_YOSAN         = 6  '経費日単位_経費予算
Const P_CON_URIAGE_JISSEKI         = 7  '売上実績
Const P_CON_KOMOKU_MAX             = 7   '配列列の最大値
'----
'遷移用URL
Const P_CON_MOVEFROM_URL   = "../TAF110/default.asp"

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
P_CON_MAX_YEAR = (Year(Now)+1)

'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA

'ボタン
Const P_CON_IMG_STATUS_NEW             		= "../tafb30/images/status_New.gif"             '新着
Const P_CON_IMG_STATUS_WAIT_RESPONSE   		= "../tafb30/images/status_Wait_Response.gif"   '回答待ち
Const P_CON_IMG_STATUS_UNANSWERED      		= "../tafb30/images/status_Unanswered.gif"      '未回答
Const P_CON_IMG_STATUS_UNCONFIRMED     		= "../tafb30/images/status_Unconfirmed.gif"     '未確認
Const P_CON_IMG_STATUS_CONFIRMED       		= "../tafb30/images/status_Confirmed.gif"       '確認済
Const P_CON_IMG_STATUS_ANSEWERED       		= "../tafb30/images/status_Ansewered.gif"       '回答済
Const P_CON_IMG_BTN_CHECK                   = "../tafb30/images/btn_Check.gif"              '確認したら押してください
Const P_CON_IMG_BTN_SHITEI_ANSWERER			= "../tafb30/images/btn_ShiteiAnswerer.gif"     '回答者指定ボタン
Const P_CON_IMG_BTN_DESCRIPTION_OF_IMAGEI	= "../tafb30/images/btn_DescriptionOfImage.gif" '画像説明
Const P_CON_IMG_BTN_INPUT_COMMENT     		= "../tafb30/images/btn_InputComment.gif"       'コメント入力
Const P_CON_IMG_BTN_MODIFY_COMMENT  		= "../tafb30/images/btn_ModifyComment.gif"      'コメント修正
Const P_CON_IMG_BTN_COPY_FROM_MASTER		= "../tafb30/images/btn_CopyFromMaster.gif"     'マスタ内容に反映ボタン
Const P_CON_IMG_BTN_COPY_FROM_NEWEST		= "../tafb30/images/btn_CopyFromNewest.gif"     '最新実績反映ボタン
Const P_CON_IMG_BTN_ALL_ANSWER				= "../tafb30/images/btn_All_Answer.gif"         '要回答一括設定ボタン
Const P_CON_IMG_BTN_ALL_CONFIRM				= "../tafb30/images/btn_All_Confirm.gif"        '要確認一括設定ボタン
Const P_CON_IMG_BTN_ALL_CONFIRM_NONE		= "../tafb30/images/btn_All_Confirm_None.gif"     '確認不要一括設定ボタン
Const P_CON_IMG_ICON_COMMENT_EDIT      		= "../tafb30/images/icon_Comment.gif"           'ポータルコメント編集
Const P_CON_IMG_ICON_TRANSITION  			= "../tafb30/images/icon_Transition.gif"        '遷移
Const P_CON_IMG_BTN_SUB_UPDATE_COMMENT  	= "../tafb30/images/SubUpdateComment.gif"       'コメント更新ボタン
Const P_CON_IMG_CMD_DESIGNATE_ANSWERER		= "../tafb30/images/DesignateAnswerer.gif"      '回答者編集ボタン


'【メッセージ】
'VBScript
Const P_CON_MSG_URIAGEMEISAI  = "マスタ内容で表示できる項目がありません。"
Const P_CON_MSG_KAITOSHA      = "回答者を少なくとも1人は選択してください。"
'JavaScript
Const P_CON_MSG_MOVE          = "処理途中の場合、\n入力データは破棄されます。\nよろしいですか？"
Const P_CON_MSG_ERR052        = "他ユーザからの更新があったため更新できませんでした。\nコメント情報部を最新情報で反映します。"
Const P_CON_MSG_CLEAR         = "回答者指定レイヤの内容をリセットして\nよろしいですか？"
'【結果コード】
Const P_CON_RESULT_CODE_NO_DATA_URIAGE = 100
%>
