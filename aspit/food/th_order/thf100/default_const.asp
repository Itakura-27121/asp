<!-- default_const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 旧：const.asp
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 処理を整理 by 吉村
'*              : Rev 16.11.2  共通関数の引数変更対応 by 吉村
'*              : Rev 21.12.1  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No20 by 吉村
'*              : Rev 24.06.17 V2A9-856 iOS17・Android13対応 by メーダーヴィ
'************************************************************************

'【画面別固有情報のSpecificInfoオブジェクト】
Dim apSpec
    Set apSpec = New SpecificInfo
    apSpec.strId             = "thf100"                             '固有ID
    apSpec.lngSystemPortalId = SYS_PORTAL_ID_ORDER                  'ポータルシステムID
    apSpec.strTitleBrowser   = "発注状況一覧"                       'ブラウザのタイトルバーに表示されるタイトル
    apSpec.strSystemCss      = TH_CSS '画面に合わせて'              '機能別スタイルCSS'
    apSpec.strProgramCss     = "../thf100/program.css?20240617a"    'プログラム固有CSS'
    apSpec.strProgramJs      = ""                                   'プログラム固有JS'


'【共通スタイル】
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 8005
Const P_CON_SUB_TITLE_NO = 0
Const P_CON_SUB_TITLE_NO_COMMENT = 1

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType         = Trim(Session("ComType"))                 '※非ajaxではセッションチェック後に再設定

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)   '※非ajaxではセッションチェック後に再設定

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId    = Trim(Session("LogonId"))                  '※非ajaxではセッションチェック後に再設定

'【サーバー名】
Dim apstrServerName
apstrServerName    = cfGetServerName()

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
Const P_CON_SHORI_MODE_MEISAI	 					= 1	'検索画面表示


'【処理モード(発注コメント入力)】
Const P_CON_SHORI_MODE_COMMENT_INITIAL	 			= 6	'初期表示処理
Const P_CON_SHORI_MODE_COMMENT_UPDATE	 			= 7	'更新処理


'【区分値】
'結果コード値（参考：vbs_const.aspの定義値）
'   Const G_CON_RESULT_CODE_SUCCESSFUL          = 0     '成功
'   Const G_CON_RESULT_CODE_NO_DATA             = 1     'データ無し
'   Const G_CON_RESULT_CODE_DUPLICATE           = 2     '重複あり
'   Const G_CON_RESULT_CODE_UPDATED_OTHER       = 3     '他ユーザ更新済
'   Const G_CON_RESULT_CODE_REPORT_SERVER_ERROR = 4     'レポートサーバーエラー
'   Const G_CON_RESULT_CODE_NG_RETRY_POSSIBLE   = 8888  'エラー（リトライ可能）
'   Const G_CON_RESULT_CODE_NG                  = 9999  'エラー
Const P_CON_MEISAI_KENSAKU_SENTAKU_NONE         = 11    '選択なし（発注入力ボタン押下時使用）

'・AJAX処理結果(comment_ajax.aspの結果)
Const P_CON_AJAX_RESULT_HIMATAGI                =  1    '締跨ぎエラー
Const P_CON_AJAX_RESULT_OTHERCOMMENTUPDATE      =  2    '他ユーザ更新エラー
Const P_CON_AJAX_RESULT_OTHERMASTERUPDATE       =  3    'マスタ変更エラー
Const P_CON_AJAX_RESULT_ERROR                   = 99    '処理エラー

'明細初期表示モード
Const P_CON_INITIAL_SEARCH_MODE_DEFAULT     = 0 'デフォルト値（Cookie設定に従う）
Const P_CON_INITIAL_SEARCH_MODE_DISABLED    = 1 '初期検索しない（Cookie無効）
Const P_CON_INITIAL_SEARCH_MODE_FROM_THF020 = 2 '発注入力からの戻り遷移時（前回ページ表示）

'仕入先 or 配送部門
Const P_CON_SHIIRESAKI_TYPE_ALL         = 0 '全仕入先
Const P_CON_SHIIRESAKI_TYPE_SHIIRESAKI  = 1 '仕入先
Const P_CON_SHIIRESAKI_TYPE_HAISOUBUMON = 2 '配送部門

'追加配送区分
Const P_CON_TUIKAHAISO_KUBUN_NORMAL     = 0 '通常配送
Const P_CON_TUIKAHAISO_KUBUN_ADDITIONAL = 1 '追加配送


'明細情報IDの値
Const CON_SHIIRESAKICD          = 0
Const CON_SHIIRESAKIMEI         = 1
Const CON_SENTAKU               = 2
Const CON_SHIMEJIKAN            = 3
Const CON_KENSU                 = 4
Const CON_KINGAKU               = 5
Const CON_NOHINBI_0             = 6
Const CON_NOHINBI_1             = 7
Const CON_NOHINBI_2             = 8
Const CON_NOHINBI_3             = 9
Const CON_NOHINBI_4             = 10
Const CON_NOHINBI_5             = 11
Const CON_NOHINBI_6             = 12
Const CON_NOHINBI_7             = 13
Const CON_HAISOBUMONCD          = 14
Const CON_HAISOPATTERNCD        = 15
Const CON_HAISOKENSU            = 16
Const CON_HAISOPATTERNMEI       = 17
Const CON_HACHUCOMMENT_0        = 18
Const CON_HACHUCOMMENT_1        = 19
Const CON_HACHUCOMMENT_2        = 20
Const CON_HACHUCOMMENT_3        = 21
Const CON_HACHUCOMMENT_4        = 22
Const CON_HACHUCOMMENT_5        = 23
Const CON_HACHUCOMMENT_6        = 24
Const CON_HACHUCOMMENT_7        = 25
Const CON_HACHUCOMMENTUSEFLG    = 26
Const CON_TUIKAHAISOKUBUN       = 27
Const CON_TUIKAHAISO_CNT        = 28
Const CON_HAISOPATTERNMEI_NORMAL= 29
Const CON_NOHINBI_NORMAL_0      = 30
Const CON_NOHINBI_NORMAL_1      = 31
Const CON_NOHINBI_NORMAL_2      = 32
Const CON_NOHINBI_NORMAL_3      = 33
Const CON_NOHINBI_NORMAL_4      = 34
Const CON_NOHINBI_NORMAL_5      = 35
Const CON_NOHINBI_NORMAL_6      = 36
Const CON_NOHINBI_NORMAL_7      = 37


'【数値設定】
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 5

'【表示件数リスト】
Dim aparrMaxCount(5)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50


'【メッセージ画面幅調整用】
Dim apMessageMarginBottomWidth
Dim apMessageTableWidth
Dim apMessageTableHeight
select case cfGetDeviceTypeWithoutOS
case G_CON_DEVICE_PC
	apMessageMarginBottomWidth = "80px"
	apMessageTableWidth        = "900px"
	apMessageTableHeight       = "200px"
case G_CON_DEVICE_TABLET
	apMessageMarginBottomWidth = "140px"
	apMessageTableWidth        = "100%"
	apMessageTableHeight       = "200px"
case G_CON_DEVICE_SMARTPHONE
	apMessageMarginBottomWidth = "80px"
	apMessageTableWidth        = "100%"
	apMessageTableHeight       = "200px"
end select

%>
