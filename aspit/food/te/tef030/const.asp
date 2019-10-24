<!-- const.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->		                                <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	                            <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->					<%' 店舗セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect_js.asp"-->				<%' 店舗セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch.asp"-->					<%' 店舗検索レイヤー%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch_js.asp"-->				<%' 店舗検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->		                                <% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../common/format.asp"-->			                                <% 'format関数ファイル(スクリプト作成) %>

<!--#INCLUDE FILE="command_js.asp"-->
<!--#INCLUDE FILE="common_js.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="title_js.asp"-->
<!--#INCLUDE FILE="meisai_js.asp"-->
<%
'************************************************************************
'*  ファイル名　　: const.asp
'*  機能概要　　　: 共通定数変数の設定
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.8.3 新規作成 by 神田
'*  　　　　　　  : Rev 14.11.20 HTTP500エラー対応(include見直し) by 江崎
'************************************************************************
%>

<%
'◆◆定数宣言◆◆
Const P_CON_TITLE = "シフト作成"


'Phaseの定数
Const P_CON_PHASE_SEARCH  = "1"	'検索実行
Const P_CON_PHASE_CHECK   = "2"	'日付範囲データチェック
Const P_CON_PHASE_EXECUTE = "3"	'人員配置実行
Const P_CON_PHASE_RETRY   = "4"	'再読込

'エラーコード定数
Const P_CON_ERR_M_TENPO_NONE = "1"	'M_店舗が無し
Const P_CON_ERR_DB_ERROR     = "99"	'DBエラー


'SESSION情報
Dim aplngLogonKigyoCd	'ログイン企業CD
Dim aplngTenpoCd		'ログイン店舗CD
Dim apstrLogonUserId	'ログインユーザID
Dim apintFcMode			'FCモード[0:本部・店舗 / 1:ジー / 2:ザー / 3:SVR]
Dim apintTenpoKbn		'9:全て

'検索・明細共通
Dim apintErrCd		'エラーコード

'検索部変数
Dim apstrKitenbi	'基点日(閉店店舗用)

'明細部変数
Dim apstrPhase			'フェーズ
Dim apstrKensakuTenpoIdx'検索店舗INDEX
Dim apstrKensakuTenpoCD	'検索店舗CD
Dim apstrDateFrom		'対象日付From
Dim apstrDateTo			'対象日付To
'取得データ
Dim apstrZenkaiDate		'前回作成日付
Dim apstrZenkaiFrom		'前回作成FROM
Dim apstrZenkaiTo		'前回作成To
Dim apstrZenkaiResult	'前回実行結果
Dim apstrZenkaiBusho	'前回実行最終部署
Dim apstrZenkaiLast		'前回実行最終日付
Dim apstrZenkaiComment	'ｺﾒﾝﾄ
Dim apblnExecuteFlg		'実行ﾃﾞｰﾀが存在するか[True:存在/False:存在しない]
Dim apblnDataCheckFlg	'E_人員配置Fが存在するか[True:存在/False:存在しない]
%>