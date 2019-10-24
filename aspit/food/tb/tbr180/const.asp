<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 共通定数変数の設定
'*  備考        : 
'*  更新履歴    : Rev 12.7.20  新規作成 by 神田
'*              : Rev 14.11.17 HTTP500エラー対応(include見直し) by 江崎
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正
'*              :              従業員検索レイヤ自体を差し替え・ついでにINCLUDE順整理 by 吉村
'*	            : Rev 15.10.14 【№15_035】店舗ごとに部署作成(部署セレクト対応) by 西野
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->			                                <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->		                                <% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->	                                    <% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->		                                <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	                            <% 'VBScript標準関数ファイル（HTML用機能） %>

<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->					<%' 企業セレクトボックス%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->				<%' 企業セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->					<%' 店舗セレクトボックス%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->				<%' 店舗セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->					<%' 店舗検索レイヤー%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->				<%' 店舗検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/busho2/Busho2Select.asp"-->					<%' 部署(企業識別なし版)セレクトボックス%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/busho2/Busho2Select_js.asp"-->				<%' 部署(企業識別なし版)セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kanrikubun2/KanriKubun2Select_js.asp"-->	<%' 管理区分(企業識別なし版)セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/busho/BushoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/busho/BushoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch_js.asp"-->

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../tbr180/command_js.asp"-->
<!--#INCLUDE FILE="../tbr180/common_js.asp"-->
<!--#INCLUDE FILE="../tbr180/kensaku.asp"-->
<!--#INCLUDE FILE="../tbr180/kensaku_js.asp"-->
<!--#INCLUDE FILE="../tbr180/meisai_js.asp"-->
<!--#INCLUDE FILE="../tbr180/title_js.asp"-->
<!--#INCLUDE FILE="../tbr180/error.asp"-->

<%
'◆◆定数宣言◆◆
Const P_CON_TITLE = "タイムカード"

Const P_CON_HONBU = "TBR180" 'プログラムID(本部、店舗)
Const P_CON_SEE   = "TBR181" 'プログラムID(ジー)
Const P_CON_SOR   = "TBR182" 'プログラムID(ザー)
Const P_CON_SVR   = "TBR183" 'プログラムID(SVR)

'Phaseの定数
Const P_CON_PHASE_PREVIEW    = "1"	'プレビュー
Const P_CON_PHASE_SEARCH     = "3"	'検索実行
Const P_CON_PHASE_CHANGEPAGE = "4"	'ページ遷移
Const P_CON_PHASE_PDFALL     = "5"	'全店舗PDF出力
Const P_CON_PHASE_PDFSELECT  = "6"	'選択店舗PDF出力

'エラーコード定数
Const P_CON_ERR_KESSAN_NONE   = "1"	'決算月・決算日が無し
Const P_CON_ERR_M_KIGYO_NONE  = "2"	'M_企業が無し
Const P_CON_ERR_M_TENPO_NONE  = "3"	'M_店舗が無し
Const P_CON_ERR_M_BUSHO_NONE  = "4"	'M_部署が無し
Const P_CON_ERR_M_KINTAI_NONE = "5"	'M_勤怠基本が無し
Const P_CON_ERR_DATA_NONE     = "6"	'検索データ無し
Const P_CON_ERR_SHAIN_NONE    = "7"	'指定社員が存在しない
Const P_CON_ERR_M_TENPOBUSHO_NONE = "8"	'M_店舗部署設定が無し
Const P_CON_ERR_DB_ERROR     = "99"	'DBエラー


'SESSION情報
Dim aplngLogonKigyoCd	'ログイン企業CD
Dim aplngTenpoCd		'ログイン店舗CD
Dim apstrLogonUserId	'ログインユーザID
Dim apintFcMode			'FCモード[0:本部・店舗 / 1:ジー / 2:ザー / 3:SVR]
Dim apintTenpoKbn		'9:全て(全店舗を表示させる)

'検索・明細共通
Dim apintErrCd				'エラーコード
Dim apstrKintaiShuseiKbn	'勤怠修正区分

'検索部変数
Dim apstrKitenbi			'基点日(閉店店舗用)
Dim apstrKigyoGatsudo		'当月度(M_企業)
Dim apstrKigyoGatsudoStart	'当月度開始日(M_企業)
Dim apstrKigyoGatsudoEnd	'当月度終了日(M_企業)
Dim apstrTodayDate			'当日度(M_勤怠基本)
Dim apstrGatsudo			'当月度(M_勤怠基本)
Dim apstrGatsudoStart		'当月度開始日(M_勤怠基本)
Dim apstrGatsudoEnd			'当月度終了日(M_勤怠基本)

Dim apblnOnlyKigyoBusho         '全ての店舗で部署管理単位が企業単位で管理の場合にTrue

'明細部変数
Dim apstrPhase					'フェーズ
Dim apstrSystemDate				'システム日付
Dim apstrJugyouinName			'従業員氏名
Dim apstrMeisaiTenpoList()		'明細店舗リストデータ
Dim aplngMeisaiTenpoCnt			'明細店舗リスト総数
Dim apstrMeisaiJugyouinList()	'明細従業員リストデータ
Dim aplngMeisaiJugyouinCnt		'明細従業員リスト総数
Dim apstrMeisaiData()			'明細表示データ
Dim apstrMeisaiCnt				'明細表示データ数
'明細部検索から引継
Dim apstrKensakuJouken	'検索条件[1:実績/2:打刻詳細]
Dim apstrHidukeShitei	'日付指定[1:月度指定/2:日付範囲指定]
Dim apstrTaishoGatsudo	'対象期間(月度)[yyyy/mm]
Dim apstrTaishoDateFrom	'対象期間(年月日From)[yyyy/mm/dd]
Dim apstrTaishoDateTo	'対象期間(年月日To)[yyyy/mm/dd]
Dim apstrKensakuKigyoCD	'検索企業CD
Dim apstrKensakuTenpoIdx'検索店舗CDのINDEX
Dim apstrKensakuTenpoCD	'検索店舗CD
Dim apstrKensakuBushoCd	'検索部署CD
Dim apstrJugyouinKubun	'従業員区分
Dim apstrJugyouinCode	'従業員CD
Dim apstrKanriKubunType	'管理区分条件[0:OR/1:AND]
Dim apstrKanriKubunCSV	'管理区分(カンマ編集)
Dim apstrKanriKubun1	'管理区分1
Dim apstrKanriKubun2	'管理区分2
Dim apstrKanriKubun3	'管理区分3
Dim apstrKanriKubunName	'管理区分名称(カンマ編集)
Dim apstrTaishoType		'表示対象データ[0:所属/1:実績]
'明細部引継項目
Dim apstrSessionId			'SESSIONID
Dim apstrCreateDate			'作成日時
Dim apstrMeisaiTenpoCd		'選択した明細店舗CD[企業CD + 店舗CD]
Dim apstrMeisaiJugyouinCd	'選択した明細従業員CD[企業CD + 社員CD]
%>