<!-- const.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../tfr180/command_js.asp"-->
<!--#INCLUDE FILE="../tfr180/common_js.asp"-->
<!--#INCLUDE FILE="../tfr180/kensaku.asp"-->
<!--#INCLUDE FILE="../tfr180/kensaku_js.asp"-->
<!--#INCLUDE FILE="../tfr180/title_js.asp"-->
<!--#INCLUDE FILE="../tfr180/error.asp"-->
<%
'************************************************************************
'*  ファイル名　　: const.asp
'*  機能概要　　　: 共通定数変数の設定
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.12.3 新規作成 by 福岡
'************************************************************************
%>

<%
'◆◆定数宣言◆◆
Const P_CON_TITLE = "小口現金支出比較表"

Const P_CON_HONBU = "TFR180" 'プログラムID(本部、店舗)
Const P_CON_SEE   = "TFR181" 'プログラムID(ジー)
Const P_CON_SOR   = "TFR182" 'プログラムID(ザー)
Const P_CON_SVR   = "TFR183" 'プログラムID(SVR)

'Phaseの定数
Const P_CON_PHASE_PREVIEW    = "1"	'プレビュー
Const P_CON_PHASE_SEARCH     = "3"	'検索実行
Const P_CON_PHASE_CHANGEPAGE = "4"	'ページ遷移
Const P_CON_PHASE_PDFALL     = "5"	'全店舗PDF出力
Const P_CON_PHASE_PDFSELECT  = "6"	'選択店舗PDF出力

'エラーコード定数
Const P_CON_ERR_M_KIHON_NONE   = "1"'M_小口現金基本が無し
Const P_CON_ERR_M_TENPO_NONE  = "2"	'M_店舗が無し
Const P_CON_ERR_M_KAMOKU_NONE  = "3"'M_小口現金科目が無し
Const P_CON_ERR_DATA_NONE     = "4"	'検索データ無し
Const P_CON_ERR_DB_ERROR     = "99"	'DBエラー

'検索条件定数
Const P_CON_SEARCH_TARGET_DAY  = "0"	'対象期間：単日指定
Const P_CON_SEARCH_ORDER_TENPO  = "1"	'出力順：店舗
Const P_CON_SEARCH_ORDER_CHIKU  = "2"	'出力順：地区
Const P_CON_SEARCH_ORDER_GYOTA  = "3"	'出力順：業態
Const P_CON_SEARCH_ORDER_KIGYO  = "4"	'出力順：企業

'SESSION情報
Dim aplngLogonKigyoCd	'ログイン企業CD
Dim aplngTenpoCd		'ログイン店舗CD
Dim apstrLogonUserId	'ログインユーザID
Dim apintFcMode			'FCモード[0:本部・店舗 / 1:ジー / 2:ザー / 3:SVR]
Dim apintTenpoKbn		'9:全て(全店舗を表示させる)

'検索・明細共通
Dim apintErrCd				'エラーコード

'検索部変数
Dim apstrKitenbi			'基点日(閉店店舗用)
Dim apstrKigyoGatsudo		'当月度(M_企業)
Dim apstrKigyoGatsudoStart	'当月度開始日(M_企業)
Dim apstrKigyoGatsudoEnd	'当月度終了日(M_企業)

Dim apstrKigyo				'企業CD
Dim apKamokuListCnt			'科目データ数
Dim apKamokuListTbl()		'科目データリスト
Dim apstrKamoku				'科目CD(カンマ区切り)

'明細部変数
Dim apstrPhase				'フェーズ
Dim apstrSystemDate			'システム日付
Dim apstrMeisaiHeaderData()	'明細表示ヘッダー
Dim apstrMeisaiHeaderCnt	'明細表示ヘッダー数
Dim apstrMeisaiDetailData()	'明細表示データ
Dim apstrMeisaiDetailCnt	'明細表示データ数
'明細部検索から引継
Dim apstrTargetDateKubun	'対象期間[0:単日指定/1:範囲指定]

Dim apstrTargetDateFrom	'対象期間(年月日From)[yyyy/mm/dd]
Dim apstrTargetDateTo	'対象期間(年月日To)[yyyy/mm/dd]
Dim apstrKensakuKigyoCD	'検索企業CD
Dim apstrKensakuTenpoIdx'検索店舗CDのINDEX
Dim apstrKensakuTenpoCD	'検索店舗CD
Dim apstrTaishoType		'表示対象データ[0:所属/1:実績]
Dim apstrOutputOrder	'出力順[1:店舗/2:地区/3:業態/4:企業]
Dim apstrTotalOnly		'合計のみ
'明細部引継項目
Dim apstrSessionId			'SESSIONID
Dim apstrCreateDate			'作成日時
%>