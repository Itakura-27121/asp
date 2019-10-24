<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.8.31  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 17.9.27  No.17_055 シフト休憩対応（s-759） 休憩時間入力対応 by 吉村
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
' デバッグ情報コレクション
Dim apDebugInformation

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_SHIFT

'【タイトル】
Const P_CON_TITLE_BROWSER = "期間シフト入力"    'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 0
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit
Dim apblnIsTenpo
apstrComType    = Trim(Session("ComType"))
apstrWkComType  = Trim(Session("wk_ComType"))
apblnIsAspit    = (apstrComType = CON_ASPIT)
apblnIsTenpo    = (apstrWkComType = CON_TENPO)


'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン店舗CD】
Dim apintLogonTenpoCd
apintLogonTenpoCd   = cfTryCLng(Trim(Session("wk_BrcCd")), 0)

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
Dim apintTenpoKbn
apintTenpoKbn = G_CON_TENPO_KBN_ALL

'【処理モード】
Const P_CON_SHORI_MODE_MEISAI    = 1    '明細検索・表示画面表示


'【区分値】
'処理区分'
Const P_CON_INITIALIZE_MODE_NORMAL      = 0     '通常(メニューからの画面遷移)'
Const P_CON_INITIALIZE_MODE_TEF060      = 1     'tef060(シフト入力からの画面遷移(Rev 14.9.17では実装なし))'
'処理区分'
Const P_CON_EXEC_KUBUN_NORMAL           = 1     'シフトを作成する'
Const P_CON_EXEC_KUBUN_REFER            = 2     'シフトを作成する（申請/予定をセット）'
Const P_CON_EXEC_KUBUN_COPY             = 3     'シフトを作成する（複写）'
'期間区分'
Const P_CON_KIKAN_KUBUN_GATSUDO         = 1     '月度指定'
Const P_CON_KIKAN_KUBUN_RANGE_7DAY      = 2     '期間指定（１週間）'
Const P_CON_KIKAN_KUBUN_RANGE_14DAY     = 3     '期間指定（２週間）'
Const P_CON_KIKAN_KUBUN_RANGE           = 4     '範囲指定'
'従業員区分'
Const P_CON_JUGYOIN_KUBUN_SHAIN         = 1     '社員'
Const P_CON_JUGYOIN_KUBUN_PA            = 2     'ＰＡ'
Const P_CON_JUGYOIN_KUBUN_ALL           = 9     '全員'
'年齢区分'
Const P_CON_AGE_KUBUN_UNDER_18          = 1     '18歳未満'
Const P_CON_AGE_KUBUN_18_OR_OLDER       = 2     '18歳以上'
Const P_CON_AGE_KUBUN_ALL               = 9     '全員(不明含む)'
'入力方法区分'
Const P_CON_INPUT_METHOD_SHIFT_PATTERN  = 1     'シフトパターン'
Const P_CON_INPUT_METHOD_TIME_HHMM      = 2     '時間入力'
'入力方向切換区分'
Const P_CON_INPUT_DIRECTION_VERTICAL    = 1     '日毎(垂直方向)'
Const P_CON_INPUT_DIRECTION_HORIZONTAL  = 2     '従業員毎(水平方向)'
'休憩入力区分'
Const P_CON_INPUT_REST_TIME_NONE        = 0     '休憩入力しない'
Const P_CON_INPUT_REST_TIME_1TO1        = 1     '休憩１まで'
Const P_CON_INPUT_REST_TIME_1TO2        = 2     '休憩２まで'
Const P_CON_INPUT_REST_TIME_1TO3        = 3     '休憩３まで'
'表示順'
Const P_CON_SORT_ORDER_PATTERN          = 1     'シフトパターン順'
Const P_CON_SORT_ORDER_INPUT            = 2     '入力順'
Const P_CON_SORT_ORDER_BUSHO            = 3     '部署順'
'複写先表示内容'
Const P_CON_DISP_TYPE_COPYTO_MOTO       = 1     '複写元情報で表示する'
Const P_CON_DISP_TYPE_COPYTO_SAKI       = 2     '複写先情報を優先して表示する'
Const P_CON_DISP_TYPE_COPYTO_APPLY_REST = 3     '複写先申請情報（休暇のみ）を優先して表示する'
Const P_CON_DISP_TYPE_COPYTO_APPLY      = 4     '複写先申請情報を優先して表示する'

'画面表示'
Const P_CON_EDITABLE_TYPE_CHECK         = 1     'チェックのみ'
Const P_CON_EDITABLE_TYPE_LINK          = 2     'リンクのみ'
Const P_CON_EDITABLE_TYPE_CHECK_LINK    = 3     'チェック＋リンク'
'申請区分'
Const P_CON_APPLY_KUBUN_NONE            = 0
Const P_CON_APPLY_KUBUN_WORK            = 1
Const P_CON_APPLY_KUBUN_REST            = 2
Const P_CON_APPLY_KUBUN_DELEGATED       = 3
'申請区分(シンボル)'
Const P_CON_APPLY_SYMBOL_NONE           = ""
Const P_CON_APPLY_SYMBOL_WORK           = "○"
Const P_CON_APPLY_SYMBOL_REST           = "×"
Const P_CON_APPLY_SYMBOL_DELEGATED      = "任"
'オマカセ(ラベル)'
Const P_CON_APPLY_TEXT_DELEGATED        = "オマカセ"
'設定区分'
Const P_CON_SETTING_KUBUN_REFER         = 1
Const P_CON_SETTING_KUBUN_INPUT         = 2
Const P_CON_SETTING_KUBUN_MODIFIED      = 3
Const P_CON_SETTING_KUBUN_OUEN          = 4
Const P_CON_SETTING_KUBUN_DISABLED      = 9
'設定区分(class)'
Const P_CON_SETTING_CLASS_REFER         = "cell_refer"
Const P_CON_SETTING_CLASS_INPUT         = "cell_field"
Const P_CON_SETTING_CLASS_MODIFIED      = "cell_modified"
Const P_CON_SETTING_CLASS_OUEN          = "cell_ouen"
Const P_CON_SETTING_CLASS_DISABLED      = "cell_disabled"

'勤務区分'
Const P_CON_WORK_KUBUN_PUBLIC_HOLIDAY   = 2     '公休'
'勤務区分HTML'
Const P_CON_WORK_SYMBOL_FREELY_INPUT    = "<img src='../tef210/images/FreelyInput.gif'>"   '自由入力'
Const P_CON_WORK_SYMBOL_PUBLIC_HOLIDAY  = "<img src='../tef210/images/PublicHoliday.gif'>"   '公休'
Const P_CON_WORK_SYMBOL_HOLIDAY         = "休"  '休暇（公休以外）'
Const P_CON_WORK_SYMBOL_OUEN            = "応"  '応援（出）'

'同期種別'
Const P_CON_SYNC_TYPE_DAY               = 1     '日単位'
Const P_CON_SYNC_TYPE_JYUGYOIN          = 2     '従業員単位'
Const P_CON_SYNC_TYPE_REST_APPLY        = 3     '休暇申請反映'

'M_勤怠基本・時間表示方法
Const P_CON_TIMEDISP_10 = 1             '10進表示

'M_勤怠基本・部署管理単位
Const P_CON_BUSHO_MANAGE_FLAG_KIGYO = 0	'企業単位で管理
Const P_CON_BUSHO_MANAGE_FLAG_TENPO = 1	'店舗単位で管理


'【数値設定】
'更新時同期待ち合わせ間隔(msec)
Const P_CON_UPDATE_SYNC_INTERVAL = 5000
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
'その他ボタン
Const P_CON_IMG_BTN_PREVIEW_TERM_SHIFT_REPORT       = "../tef210/images/PreviewTermShiftReport.gif"    '月間シフト表を出力'
Const P_CON_IMG_BTN_PREVIEW_APPLY_SHIFT_LIST        = "../tef210/images/PreviewApplyShiftList.gif"      'シフト申請一覧を出力'
Const P_CON_IMG_BTN_SHOW_MEISAI_DESCRIPTION         = "../tef210/images/ShowMeisaiDescription.gif"      '明細表示内容説明'
Const P_CON_IMG_BTN_REFLECT_ALL_APPLY               = "../tef210/images/ReflectAllApply.gif"            '申請（休暇）一括反映'
Const P_CON_IMG_BTN_INITIALIZE_SHIFT_OF_DAY         = "../tef210/images/Initialize_ShiftOfDay.gif"      '初期表示の情報に戻す'

%>
