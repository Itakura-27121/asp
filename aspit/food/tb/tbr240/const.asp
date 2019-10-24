<!-- const.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->		                                <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	                            <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect.asp"-->					<%' 企業セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect_js.asp"-->				<%' 企業セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->					<%' 店舗セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect_js.asp"-->				<%' 店舗セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch.asp"-->					<%' 店舗検索レイヤー%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch_js.asp"-->				<%' 店舗検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/timerecorder/include.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->			                                <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common/javascript.asp"-->		                                <% 'JavaScript標準関数ファイル %>

<!--#INCLUDE FILE="../tbr240/command_js.asp"-->
<!--#INCLUDE FILE="../tbr240/common_js.asp"-->
<!--#INCLUDE FILE="../tbr240/kensaku.asp"-->
<!--#INCLUDE FILE="../tbr240/kensaku_js.asp"-->
<!--#INCLUDE FILE="../tbr240/meisai_common.asp"-->
<!--#INCLUDE FILE="../tbr240/meisai_js.asp"-->
<!--#INCLUDE FILE="../tbr240/title_js.asp"-->
<!--#INCLUDE FILE="../tbr240/error.asp"-->
<%
'************************************************************************
'*  ファイル名　　: const.asp
'*  機能概要　　　: 共通定数変数の設定
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.7.25 新規作成 by 神田
'*  　　　　　　  : Rev 14.11.18 HTTP500エラー対応(include見直し) by 江崎
'*  　　          : Rev 17.3.22 No.17_004 勤務中従業員照会(s-683) by 力久
'************************************************************************
%>

<%
'◆◆定数宣言◆◆
Const P_CON_TITLE = "勤務中従業員照会"

Const P_CON_HONBU = "TBR240" 'プログラムID(本部、店舗)
Const P_CON_SEE   = "TBR241" 'プログラムID(ジー)
Const P_CON_SOR   = "TBR242" 'プログラムID(ザー)
Const P_CON_SVR   = "TBR243" 'プログラムID(SVR)

'table幅
Const P_CON_TABLE_WIDTH = "600px"

'Phaseの定数
Const P_CON_PHASE_SEARCH     = "1"	'検索実行
Const P_CON_PHASE_CHANGEPAGE = "2"	'ページ遷移

'エラーコード定数
Const P_CON_ERR_KESSAN_NONE   = "1"	'決算月・決算日が無し
Const P_CON_ERR_M_KIGYO_NONE  = "2"	'M_企業が無し
Const P_CON_ERR_M_TENPO_NONE  = "3"	'M_店舗が無し
Const P_CON_ERR_M_KINTAI_NONE = "5"	'M_勤怠基本が無し
Const P_CON_ERR_DATA_NONE     = "6"	'検索データ無し
Const P_CON_ERR_DB_ERROR     = "99"	'DBエラー

'Const値は../../common_t/timerecorder/vbs_shukkinList.aspに記載済み
'Const G_CON_SHUKKIN_LIST_SHAIN_CODE  = 0	'社員CD
'Const G_CON_SHUKKIN_LIST_SHAIN_NAME  = 1	'氏名
'Const G_CON_SHUKKIN_LIST_INPUT_TENPO = 2	'入力店舗CD
'Const G_CON_SHUKKIN_LIST_OUEN_KUBUN  = 3	'応援区分(0:自店舗 1:他店舗で応援者)
'Const G_CON_SHUKKIN_LIST_NYUTEN = 4	'入店時間
'Const G_CON_SHUKKIN_LIST_TAITEN = 5	'退店時間
'Const G_CON_SHUKKIN_LIST_STATUS = 6	'ステータス
'Const G_CON_SHUKKIN_LIST_ERROR  = 7	'エラー(0:エラー無し 1:エラー有り)
'Const G_CON_SHUKKIN_LIST_KUBUN  = 8	'区分(0:通常 1:休憩中 2:退勤orエラー(背景グレー))
'Const G_CON_SHUKKIN_LIST_MAXCOL = 8	'最大列数
'★Const値を追加★
Const P_CON_SHUKKIN_LIST_SHUTTAIKIN_KUBUN = 9	'出退勤区分[0:出退勤管理/1:出勤管理]
Const P_CON_SHUKKIN_LIST_NEW_MAXCOL       = 9	'最大列数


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

'明細部変数
Dim apstrPhase			'フェーズ
Dim apstrServerDate		'サーバー日付[yyyy/mm/dd hh:nn:ss]
Dim apstrTodayDate		'本日日付[yyyy/mm/dd]
Dim apstrMeisaiData()	'明細表示データ
Dim apstrMeisaiCnt		'明細表示データ総数
Dim apstrMeisaiJugyouinCSV	'明細表示データ従業員CD(カンマ区切り)
Dim apblnShukkinExistFlg'出勤管理者の存在フラグ[True:存在する/False:存在しない]
Dim apstrTableWidth		'テーブル幅
'明細部 引継項目
Dim aplngKensuu			'表示件数
Dim apstrKensakuKigyoCD	'検索企業CD
Dim apstrKensakuTenpoIdx'検索店舗CDのINDEX
Dim apstrKensakuTenpoCD	'検索店舗CD
Dim apstrJugyouinKubun	'従業員区分
Dim apstrKensakuKigyoNm	'検索企業名称(M_企業.企業略称)
Dim apstrKensakuTenpoNm	'検索店舗名称
Dim aplngPageNo			'現在のページ数

'明細部Info変数
Dim apstrMeisaiJugyouinCd	'指定従業員CD
Dim apstrMeisaiInfoData()
Dim aplngMeisaiInfoCnt
Const P_CON_INFO_SHAINCD  = 0	'社員CD
Const P_CON_INFO_TENPOCD  = 1	'入力店舗CD
Const P_CON_INFO_TENPONM  = 2	'入力店舗名称
Const P_CON_INFO_TIME     = 3	'打刻日時
Const P_CON_INFO_KUBUN    = 4	'打刻区分
Const P_CON_INFO_KBN_NAME = 5	'打刻区分名称
Const P_CON_INFO_RECORD   = 6	'各社員の件数

'処理ｽﾃｰﾀｽ
Const P_CON_SHORI_STATUS_NOT_SHORI    = 0   '未処理
Const P_CON_SHORI_STATUS_ERROR        = 1   'エラー
Const P_CON_SHORI_STATUS_FINISH_SHORI = 9   '処理済み

%>