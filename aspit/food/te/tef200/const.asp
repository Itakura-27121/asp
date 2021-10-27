<!-- const.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->		        <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	    <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->			        <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名　　: const.asp
'*  機能概要　　　: 共通定数変数の設定
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.9.5 新規作成 by 神田
'*  　　　　　　  : Rev 14.11.18 HTTP500エラー対応(include見直し) by 江崎
'*                : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
%>

<%

	SESSION("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	SESSION("PROCID") = "TEF200"
	SESSION("wk_ComType") = CON_TENPO	'ヘルプ表示のため

'◆◆定数宣言◆◆
Const P_CON_TITLE = "シフト変更申請入力"

'●Images定数
Const P_CON_IMG_NINNI       = "images/SubNinni.gif"
Const P_CON_IMG_NINNI_DIS   = "images/SubNinniDisabled.gif"
Const P_CON_IMG_SHUKKIN     = "images/SubShukkin.gif"
Const P_CON_IMG_SHUKKIN_DIS = "images/SubShukkinDisabled.gif"
Const P_CON_IMG_HENKOU      = "images/SubHenkou.gif"
Const P_CON_IMG_HENKOU_DIS  = "images/SubHenkouDisabled.gif"
Const P_CON_IMG_REST        = "images/SubRest.gif"
Const P_CON_IMG_REST_DIS    = "images/SubRestDisabled.gif"

'●Phaseの定数
Const P_CON_PHASE_SEARCH     = "1"	'検索実行(条件枠の表示)
Const P_CON_PHASE_MEISAI     = "2"	'明細画面表示(携帯の場合はページ遷移)
Const P_CON_PHASE_PAGEMOVE   = "3"	'画面遷移時
Const P_CON_PHASE_TO_SHINSEI = "4"	'申請設定画面へ遷移する
Const P_CON_PHASE_UPDATE     = "5"	'更新処理
Const P_CON_PHASE_START      = "6"	'初期表示時(携帯用)
'☆申請画面
Const P_CON_PHASE_SHINSEI_INPUT  = "10"	'申請設定画面を表示
Const P_CON_PHASE_COMMENT_INPUT  = "11"	'コメント設定画面を表示
Const P_CON_PHASE_SHINSEI_UPDATE = "12"	'申請設定画面を更新
Const P_CON_PHASE_COMMENT_UPDATE = "13"	'コメント設定画面を更新

'●エラーコード定数
Const P_CON_ERR_URL_WRONG = "1"	'Request値が不正
Const P_CON_ERR_DATA_NONE = "6"	'検索データ無し
Const P_CON_ERR_KOUSHIN   = "11"'更新完了
Const P_CON_ERR_DB_ERROR  = "99"'DBエラー

'●URL引継変数
Dim aplngKigyoCd	'企業CD
Dim aplngShainCd	'社員CD
Dim apstrShainName	'氏名
Dim apstrDateFrom	'年月日FROM
Dim apstrDateTo		'年月日To

'●エラーコード
Dim apintErrCd

'●明細画面変数
Dim apstrPhase			'フェーズ
Dim apstrSessionId		'SESSIONID
Dim apstrCreateDate		'作成日時
'マスタ情報
Dim apstrMStartTime			'シフト開始時間
Dim apstrMEndTime			'シフト終了時間
Dim apstrMShinseiKikanKbn	'申請期間区分[0:設定無し / 1:1週間 / 2:2週間 / 3:1ヶ月] ※1週間・2週間の設定の場合、週初曜日を使用
Dim apstrMWeekdayStart		'週初曜日[0:日 / 1:月 / 2:火 / 3:水 / 4:木 / 5:金 / 6:土]
Dim apstrMCommentType		'ｺﾒﾝﾄ入力方法[0:単日ｺﾒﾝﾄ / 1:範囲ｺﾒﾝﾄ]
Dim apstrMShinseiKigenDay	'申請期限(日にち)
Dim apstrMShinseiKigenKubun	'申請期限(区分)[0:日単位 / 1:週単位]
'明細ﾃﾞｰﾀ配列
Dim aplngMeisaiCnt		'明細データ総数
Dim apstrMeisaiData()	'明細データ
Const P_CON_DATA_DATE            = 0
Const P_CON_DATA_WEEKDAY         = 1
Const P_CON_DATA_SHINSEI_FLG     = 2
Const P_CON_DATA_SHINSEI_KINMU   = 3
Const P_CON_DATA_SHINSEI_SHUBETU = 4
Const P_CON_DATA_SHINSEI_SHUKKIN = 5
Const P_CON_DATA_SHINSEI_TAIKIN  = 6
Const P_CON_DATA_SHINSEI_DATA    = 7
Const P_CON_DATA_SHINSEI_RIYUU   = 8
Const P_CON_DATA_MASTER_SHUKKIN  = 9
Const P_CON_DATA_MASTER_TAIKIN   = 10
Const P_CON_DATA_MASTER_REST_S   = 11
Const P_CON_DATA_MASTER_REST_E   = 12
Const P_CON_DATA_MASTER_DATA     = 13
Const P_CON_DATA_SHIFT_FLG       = 14
Const P_CON_DATA_SHIFT_KINMU     = 15
Const P_CON_DATA_SHIFT_SHUBETU   = 16
Const P_CON_DATA_SHIFT_SHUKKIN   = 17
Const P_CON_DATA_SHIFT_TAIKIN    = 18
Const P_CON_DATA_SHIFT_REST1_S   = 19
Const P_CON_DATA_SHIFT_REST1_E   = 20
Const P_CON_DATA_SHIFT_REST2_S   = 21
Const P_CON_DATA_SHIFT_REST2_E   = 22
Const P_CON_DATA_SHIFT_REST3_S   = 23
Const P_CON_DATA_SHIFT_REST3_E   = 24
Const P_CON_DATA_SHIFT_DATA      = 25
Const P_CON_DATA_SHUKKIN_OK      = 26
Const P_CON_DATA_CHANGE_ENABLE   = 27
Const P_CON_DATA_MAX             = 27
'ボタンフラグ種類情報
Const P_CON_BTN_REST    = "0"
Const P_CON_BTN_SHUKKIN = "1"
Const P_CON_BTN_NINNI   = "2"
Const P_CON_BTN_HENKOU  = "3"
'週情報
Dim aplngWeekCnt
Dim apstrWeekData()
Const P_CON_WEEK_DATEFROM = 0
Const P_CON_WEEK_DATETO   = 1
Const P_CON_WEEK_MAX      = 1
Dim apstrWeekDateFrom	'そのページに表示する日付(From)
Dim apstrWeekDateTo		'そのページに表示する日付(To)

'●申請画面(入力)
Dim apstrClickDate	'明細で選択した日付
Dim apstrKinmuKubunData()
Dim aplngKinmuKubunCnt
Dim apstrUpdateData()
Const P_CON_UPDATE_KINMU   = 0
Const P_CON_UPDATE_SHUKKIN = 1
Const P_CON_UPDATE_TAIKIN  = 2
Const P_CON_UPDATE_COMMENT = 3
Const P_CON_UPDATE_FLAG    = 4
Const P_CON_UPDATE_MAX     = 4
'●申請画面(ｺﾒﾝﾄ)
Dim apstrInputComment
Dim apstrCommentData()
Dim aplngCommentCnt
Const P_CON_COMMENT_FROM = 0
Const P_CON_COMMENT_TO   = 1
Const P_CON_COMMENT_TEXT = 2
'●M_社員.表示用社員CDからM_社員.社員CDに変換した値
Dim apstrNaibuShainCD
%>
