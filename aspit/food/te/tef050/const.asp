<!-- const.asp -->
<%
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 共通定数変数の設定
'*  備考        : 
'*  更新履歴    : Rev 12.8.17 新規作成 by 神田
'*              : Rev 14.10.29 勤怠シフト改善３次対応：期間シフト入力帳票出力機能を追加 by森川
'*              : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*              : Rev 21.10.13 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
%>

<%
'◆◆定数宣言◆◆
Const P_CON_TITLE = "シフト変更申請入力"
Const P_CON_PROCID = "TEF050"

'画像の定数
Const P_CON_IMG_BTN_SHINSEINONE = "images/SubSelectShinseiNone.gif"	'申請無しを選択
Const P_CON_IMG_BTN_SUB_SETTEI  = "images/SubSettei.gif"			'設定

'Phaseの定数
Const P_CON_PHASE_SEARCH    = "1"	'検索実行(条件枠の表示)
Const P_CON_PHASE_MEISAI    = "2"	'明細画面表示
Const P_CON_PHASE_TO_MEISAI = "3"	'確認画面から明細画面へ遷移
Const P_CON_PHASE_PDFALL    = "4"	'全データ出力
Const P_CON_PHASE_PDFSELECT = "5"	'選択データ出力
Const P_CON_PHASE_MAILSEND  = "6"	'メール送信者表示
Const P_CON_PHASE_TEF06     = "7"	'シフト入力からの遷移
'申請画面Phaseの定数
Const P_CON_SHINSEI_NEW         = "10"	'【申請画面】新規作成
Const P_CON_SHINSEI_UPDATE      = "11"	'【申請画面】更新処理
Const P_CON_SHINSEI_PHASE_DATA  = "12"	'【コメント明細】"有"クリック時
Const P_CON_SHINSEI_PHASE_SHAIN = "13"	'【コメント明細】社員クリック時
Const P_CON_SHINSEI_PHASE_DATE  = "14"	'【コメント明細】日付クリック時
Const P_CON_SHINSEI_CHECK       = "15"	'【申請画面】【コメント明細】チェック処理
Const P_CON_SHINSEI_TOUROKU     = "16"	'【申請画面】【コメント明細】登録処理
Const P_CON_SHINSEI_KOUSHIN     = "17"	'【申請画面】【コメント明細】更新処理
Const P_CON_SHINSEI_SAKUJO      = "18"	'【申請画面】【コメント明細】削除処理
'メール送信Phaseの定数
Const P_CON_MAIL_SEND_INPUT = "21"	'【メール送信】入力画面
Const P_CON_MAIL_SEND       = "22"	'【メール送信】送信処理
Const P_CON_MAIL_SAVE_INPUT = "23"	'【定期メール】入力画面
Const P_CON_MAIL_SAVE       = "24"	'【定期メール】保存処理

'エラーコード定数
Const P_CON_ERR_KESSAN_NONE        = "1"	'M_企業が無し
Const P_CON_ERR_M_TENPO_NONE       = "2"	'M_店舗が無し
Const P_CON_ERR_M_BUSHO_NONE       = "3"	'M_部署が無し
Const P_CON_ERR_M_SHAIN_NONE       = "4"	'M_社員が無し
Const P_CON_ERR_M_KINTAI           = "5"	'M_勤怠基本・M_ｼﾌﾄ基本が無し
Const P_CON_ERR_DATA_NONE          = "6"	'検索データ無し

Const P_CON_ERR_TOUROKU            = "10"   '登録完了
Const P_CON_ERR_KOUSHIN            = "11"   '更新完了
Const P_CON_ERR_SAKUJO             = "12"   '削除完了
Const P_CON_ERR_MAIL_SUCCESS       = "13"   '送信完了
Const P_CON_ERR_START_TIME         = "21"   'ｼﾌﾄ開始時間跨ぎエラー
Const P_CON_ERR_JUFUKU             = "22"   '重複エラー
Const P_CON_ERR_KINMU_REST         = "23"   '勤務区分エラー【種別が異なる(既に休暇データが存在)】
Const P_CON_ERR_KINMU_SHUKKIN      = "24"   '勤務区分エラー【種別が異なる(既に出勤データが存在)】
Const P_CON_ERR_KINMU_KUBUN        = "25"   '勤務区分エラー【区分が異なる】
Const P_CON_ERR_TENPO_BUSHO_NONE   = "26"   '店舗部署設定マスタが無し
Const P_CON_ERR_DB_ERROR           = "99"   'DBエラー

'勤怠基本マスタ取得関数呼び出し元区分
Const P_CON_FROM_FILENAME_KENSAKU           = "1"
Const P_CON_FROM_FILENAME_CREATE_PREVIEW    = "2"

'部署管理単位定数
Const P_CON_BUSHO_KANNRI_KIGYO = "0" '企業単位
Const P_CON_BUSHO_KANNRI_TENPO = "1" '店舗単位

'部署セレクト連動単位
Const P_CON_BUSHO_RENDO_TENPO_BUSHO = "0"  '店舗部署連動
Const P_CON_BUSHO_RENDO_KIGYO_BUSHO = "1"  '企業部署連動

'SESSION情報
Dim aplngLogonKigyoCd	'ログイン企業CD
Dim aplngTenpoCd		'ログイン店舗CD
Dim apstrLogonUserId	'ログインユーザID
Dim apintFcMode			'FCモード[0:本部・店舗 / 1:ジー / 2:ザー / 3:SVR]
Dim apintTenpoKbn		'0:店舗
'検索・明細共通
Dim apintErrCd			'エラーコード

'DebugLog用変数(create_preview_ajax.aspで使用)
Dim apstrLogName
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
Dim apDBResult
'agblnDebugMode = True

'検索部変数
Dim apblnBackFlag_tef06	'シフト入力からの遷移(PDFを表示させる)
Dim apstrKitenbi		'基点日(閉店店舗用)
Dim apstrKigyoGatsudo	'月度[yyyy/mm]
Dim apstrSystemDate		'システム日付[yyyy/mm/dd]
Dim apstrCommentTypeData()	'コメント入力方法データ

Dim apblnOnlyKigyoBusho         '全ての店舗で部署管理単位が企業単位で管理の場合にTrue

Dim apblnUseAppApply            'アプリ申請機能の利用企業の場合にTrue

'明細部変数
Dim apstrPhase			'フェーズ
Dim apstrOutputType		'出力条件[1:申請状況を確認/2:申請内容を確認/3:コメント]
Dim apstrKensakuJouken	'検索条件[1:年月日/2:月度]
Dim apstrSelGatsudo		'月度[yyyy/mm]
Dim apstrSelDateFrom	'年月日From[yyyy/mm/dd]
Dim apstrSelDateTo		'年月日To[yyyy/mm/dd]
Dim apstrKensakuTenpoIdx'検索店舗INDEX
Dim apstrKensakuTenpoCD	'検索店舗CD
Dim apstrSelBushoCode	'部署CD
Dim apstrJugyouinKubun	'従業員区分[1:社員/2:PA/3:全員]
Dim apstrShainCode		'従業員CD
Dim apstrShinseiData	'申請データ[1:有/2:無/3:全て]
Dim apstrKinmuKeitai	'勤務形態[1:出勤/2:休暇/3:全て]
Dim apstrCommentInput	'コメント入力[1:有/2:無/3:全て]
Dim apstrDisplayOrder	'出力単位ラジオ[1:従業員/2:年月日]
Dim apstrDisplayPage	'出力単位チェック[1:選択した出力単位で改頁する]

Dim apstrDateFrom		'対象日付From
Dim apstrDateTo			'対象日付To
Dim apstrShinseiType	'コメント入力方法[0:単日ｺﾒﾝﾄ/1:範囲ｺﾒﾝﾄ]

Dim apstrCreateDate		'作成日時
Dim apstrSelMeisaiJouken'選択明細条件
Dim apstrClickShainCD	'選択社員CD

Dim aplngSelKigyoCD     '選択企業CD（ｼﾞｰﾛｸﾞｲﾝでtef210から帳票出力時に使用）

Dim apstrMeisaiJoukenData()	'明細条件データ
Dim aplngMeisaiJoukenCnt	'明細条件データ総数
Dim apstrMeisaiData()	'表示データ
Dim aplngMeisaiCnt		'表示データ総数
Dim apstrSelTenpoName	'選択店舗名称
Dim apstrSelBushoName	'選択部署名称
Dim apstrSelShainName	'選択従業員名称
Dim apstrNaibuShainCD	'M_社員.表示用社員CDからM_社員.社員CDに変換した値

%>