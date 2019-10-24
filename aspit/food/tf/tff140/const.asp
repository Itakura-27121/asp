<!-- const.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../tff140/error.asp"-->
<%
'************************************************************************
'*  ファイル名　　: const.asp
'*  機能概要　　　: 共通定数変数の設定
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.12.17 新規作成 by 神田
'************************************************************************
%>

<%
'◆◆定数宣言◆◆
Const P_CON_TITLE = "小口現金締"
'Phaseの定数
Const P_CON_PHASE_SEARCH      = "1"	'検索実行
Const P_CON_PHASE_SHIME_EXE   = "2"	'締実行
Const P_CON_PHASE_EXE_RUNNING = "3"	'実行中


'エラーコード定数
Const P_CON_ERR_M_KOGUCHI_NONE = "1"	'M_小口現金基本が無し
Const P_CON_ERR_M_TENPO_NONE   = "2"	'M_店舗が無し
Const P_CON_ERR_DATA_NONE      = "10"	'データ無し
Const P_CON_ERR_DB_ERROR       = "99"	'DBエラー

'SESSION情報
Dim aplngLogonKigyoCd	'ログイン企業CD
Dim aplngTenpoCd		'ログイン店舗CD
Dim apstrLogonUserId	'ログインユーザID
Dim apintFcMode			'FCモード[0:本部・店舗 / 1:ジー / 2:ザー / 3:SVR]
Dim apintTenpoKbn		'9:全て

'検索・明細共通
Dim apstrPhase		'フェーズ
Dim apintErrCd		'エラーコード
Dim apstrErrMsg		'エラーメッセージ(個別に設定したい場合)
Dim apstrShimebi	'締日
Dim apstrGatsudoFlag'月度フラグ
%>
