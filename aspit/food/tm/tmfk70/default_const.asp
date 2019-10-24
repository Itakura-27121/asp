<!-- default_const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.9.14  新規作成 by 力久
'*              : Rev 16.11.2  共通関数の引数変更対応 by 吉村
'************************************************************************

'【画面別固有情報のSpecificInfoオブジェクト】
Dim apSpec
    Set apSpec = New SpecificInfo
    apSpec.strId             = "tmfk70"                             '固有ID
    apSpec.lngSystemPortalId = SYS_PORTAL_ID_URIAGE                 'ポータルシステムID
    apSpec.strTitleBrowser   = "簡単ログオン設定"                   'ブラウザのタイトルバーに表示されるタイトル
    apSpec.strSystemCss      = TM_CSS '画面に合わせて'              '機能別スタイルCSS'

    If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then 'スマートフォンのサブタイトル文字サイズ変更用
        apSpec.strProgramCss     = "../tmfk70/default.css?20141211sa"               'プログラム固有CSS'
    Else
        apSpec.strProgramCss     = "../tmfk70/default_smartphone.css?20141211sa"    'プログラム固有CSS'
    End If

    apSpec.strProgramJs      = "../tmfk70/default.js?20141211a"     'プログラム固有JS'


'【共通スタイル】
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13047
Const P_CON_SUB_TITLE_NO = 0

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
apstrComType    = Trim(Session("ComType"))
apblnIsAspit    = (apstrComType = CON_ASPIT)

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("ComCd")), 0)                      '※管理者利用不可画面かつ「wk_ComCd」に値が入ってないので、「ComCd」で代用する

'【ログオン店舗CD】
Dim aplngLogonTenpoCd
aplngLogonTenpoCd   = cfTryCLng(Trim(Session("BrcCd")), 0)                      '※管理者利用不可画面かつ「wk_BrcCd」に値が入ってないので、「BrcCd」で代用する

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId    = Trim(Session("LogonId"))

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
Dim aplngTenpoKbn
aplngTenpoKbn = G_CON_TENPO_KBN_ALL

'【処理モード】
Const P_CON_SHORI_MODE_KENSAKU    = 1    '検索画面


'【結果コード】
Const P_CON_RESULT_CODE_KIGYO_MASTER_NONE           = 101       '企業マスタが登録されていません。
Const P_CON_RESULT_CODE_TENPO_MASTER_NONE           = 102       '店舗マスタが登録されていません。
    
Const P_CON_EASY_LOGON_POSSIBLE_PAGE_NONE           = 201       '簡単ログオンマスタが登録されていません。

'【区分値】


%>
