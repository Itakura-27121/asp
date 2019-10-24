<!-- default_const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 17.9.29 新規作成 by 矢俣
'************************************************************************

'【画面別固有情報のSpecificInfoオブジェクト】
Dim apSpec
    Set apSpec = New SpecificInfo
    apSpec.strId             = "tzf900"                             '固有ID
    apSpec.lngSystemPortalId = SYS_PORTAL_ID_URIAGE                 'ポータルシステムID
    apSpec.strTitleBrowser   = "案件管理マスタ"                     'ブラウザのタイトルバーに表示されるタイトル
    apSpec.strSystemCss      = TM_CSS '画面に合わせて'              '機能別スタイルCSS'
    apSpec.strProgramCss     = "../tzf900/default.css?20141211aa"   'プログラム固有CSS'
    apSpec.strProgramJs      = "../tzf900/default.js?20141211a"     'プログラム固有JS'

'【共通スタイル】
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 90000
Const P_CON_SUB_TITLE_NO = 0

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
Dim apblnIsTenpo    '店舗ユーザログインの場合True
apstrComType    = Trim(Session("ComType"))                      '※非ajaxではセッションチェック後に再設定
apstrWkComType  = Trim(Session("wk_ComType"))                   '※非ajaxではセッションチェック後に再設定
apblnIsAspit    = (apstrComType = CON_ASPIT)                    '※非ajaxではセッションチェック後に再設定
apblnIsTenpo    = (apstrWkComType = CON_TENPO)                  '※非ajaxではセッションチェック後に再設定

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)   '※非ajaxではセッションチェック後に再設定

'【ログオン店舗CD】
Dim aplngLogonTenpoCd
aplngLogonTenpoCd   = cfTryCLng(Trim(Session("wk_BrcCd")), 0)   '※非ajaxではセッションチェック後に再設定

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId    = Trim(Session("LogonId"))                  '※非ajaxではセッションチェック後に再設定

'【サーバー名】
Dim apstrServerName
apstrServerName     = cfGetServerName()

'【店舗区分】※定数はfood/common_t/vbs_const.aspで定義
'0:G_CON_TENPO_KBN_TENPO（店舗）
'1:G_CON_TENPO_KBN_TENPO_HONBU（店舗+本部）
'2:G_CON_TENPO_KBN_TENPO_HAISOU（店舗+配送）
'3:G_CON_TENPO_KBN_HONBU_HAISOU（本部+配送）
'4:G_CON_TENPO_KBN_HAISOU（配送）
'9:G_CON_TENPO_KBN_ALL（全て）
'※店舗関連共通部品の未使用時は不要
Dim aplngTenpoKbn
aplngTenpoKbn = G_CON_TENPO_KBN_ALL

'【処理モード】
Const P_CON_SHORI_MODE_KENSAKU      = 1    '検索画面
Const P_CON_SHORI_MODE_INSERT       = 1
Const P_CON_SHORI_MODE_UPDATE       = 2
Const P_CON_SHORI_MODE_DELETE       = 3
Const P_CON_SHORI_MODE_SETTEI       = 5
Const P_CON_REGIST_MODE_RESETINSERT = 9

'【結果コード】※G_CON_…はfood/common_t/vbs_const.aspで定義
Const P_CON_RESULT_CODE_ANKEN_MASTER_NONE           = 5         '案件マスタデータの存在がありません。
Const P_CON_RESULT_CODE_ANKEN_MASTER_ALLREADY       = 6         '既に登録されています。

'【処理フラグ】
Const P_CON_INSERT_FLG = 1      '登録判定フラグ

'【区分値】
Const P_CON_ANKENHOSHU_ANKEN            = 0
Const P_CON_ANKENHOSHU_HOSHU            = 1
Const P_CON_ANKENHOSHU_ALL              = 9
Const P_CON_HYOUJYUNKOBETU_HYOUJYUN     = 0
Const P_CON_HYOUJYUNKOBETU_KOBETU       = 1
Const P_CON_HYOUJYUNKOBETU_ALL          = 9

'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'リリースフェーズ初期値
Const P_CON_RELEASE_PHASE_DEFAULT = ""
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = 2011
P_CON_MAX_YEAR = (Year(Now)+1)

'年最小値・最大値(最大案件No)
Dim P_CON_MAX_ANKEN_NUM
     P_CON_MAX_ANKEN_NUM = right(Year(Now),2)

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

'【リリースフェーズリスト(検索画面)】
Dim aparrReleasePhase(9)
aparrReleasePhase(0) = ""
aparrReleasePhase(1) = 1
aparrReleasePhase(2) = 2
aparrReleasePhase(3) = 3
aparrReleasePhase(4) = 4
aparrReleasePhase(5) = 5
aparrReleasePhase(6) = 6
aparrReleasePhase(7) = 7
aparrReleasePhase(8) = 8
aparrReleasePhase(9) = 9

'【リリースフェーズリスト(案件管理情報画面)】
Dim aparrReleasePhaseLayer(8)
aparrReleasePhaseLayer(0) = 1
aparrReleasePhaseLayer(1) = 2
aparrReleasePhaseLayer(2) = 3
aparrReleasePhaseLayer(3) = 4
aparrReleasePhaseLayer(4) = 5
aparrReleasePhaseLayer(5) = 6
aparrReleasePhaseLayer(6) = 7
aparrReleasePhaseLayer(7) = 8
aparrReleasePhaseLayer(8) = 9 

'【オブジェクトリスト(案件オブジェクト情報画面)】
Dim aparrObjKubun(6)
aparrObjKubun(0) = ""
aparrObjKubun(1) = "TABLE"
aparrObjKubun(2) = "INDEX"
aparrObjKubun(3) = "VIEW"
aparrObjKubun(4) = "PROCEDURE"
aparrObjKubun(5) = "TRIGGER"
aparrObjKubun(6) = "FUNCTION"

'--------------------------------------------------
'行追加レコード分のセレクターのリストを作成
'--------------------------------------------------
Dim xIdx
    For xIdx = 1 To UBound(aparrObjKubun)
        aparrObjKubunSelectHtml = aparrObjKubunSelectHtml & "<option value=" & Chr(34) & xIdx & Chr(34) & ">" & aparrObjKubun(xIdx) & "</option>"
    Next

'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA

Const P_CON_INS_UPD_DEL = 1                        'InsLog用処理区分(登録・更新・削除)
%>
