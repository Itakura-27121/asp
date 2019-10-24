<!-- const.asp -->
<%
'************************************************************************
'*	ファイル名　: const.asp
'*  機能概要　　: 共通定数の設定
'*  備考　　　　:
'*  更新履歴　　: Rev 12.7.12 新規作成 by 神田
'************************************************************************
%>

<%
'●●定数●●
Const P_CON_TITLE = "シフトパターンマスタ"
'エラー定数
Const P_CON_ERR_DATA_NONE       = "1"	'データ無し
Const P_CON_ERR_DATA_DELETED    = "2"	'他のユーザに削除されている
Const P_CON_ERR_DATA_REGISTERED = "3"	'既に登録済み
Const P_CON_ERR_DATA_INSERT     = "10"	'登録完了
Const P_CON_ERR_DATA_UPDATE     = "11"	'更新完了
Const P_CON_ERR_DATA_DELETE     = "12"	'削除完了
Const P_CON_ERR_DB_ERROR        = "99"	'DBエラー
'フェーズ定数
Const P_CON_PHASE_SELECT = "1"	'シフトパターン選択
Const P_CON_PHASE_NEW    = "2"	'新規登録画面表示
Const P_CON_PHASE_COPY   = "3"	'複写登録画面表示
Const P_CON_PHASE_INSERT = "4"	'新規登録処理
Const P_CON_PHASE_UPDATE = "5"	'更新処理
Const P_CON_PHASE_DELETE = "6"	'削除処理
%>

<%
'●●変数●●
'共通
Dim aplngErrorCd	'エラーCD
Dim apstrPhase		'フェーズ
Dim aplngKigyoCode	'企業CD
'コマンド部
Dim apblnBtnNew
Dim apblnBtnSearchAgain
Dim apblnBtnCopy
Dim apblnBtnDelete
Dim apblnBtnUpdate
'検索部
Dim apstrSearchDispMaxCnt	'表示件数
Dim apstrSearchCdFrom		'パターンCD(From)
Dim apstrSearchCdTo			'パターンCD(To)
Dim apstrSearchCdType		'0:値指定/1:範囲指定
Dim apstrSearchPatternNm	'パターン名称
Dim apstrSearchNmType		'0:曖昧/1:完全一致/2:前方一致/3:後方一致
Dim apstrSearchTime			'時間[hh:mm]
Dim apstrSearchHoukou		'検索方向
Dim apstrSearchRcdNumber	'レコードナンバー
Dim apstrSearchResultFlg	'検索結果
Dim aplngSearchResultCnt	'検索結果件数
Dim apstrSearchResultData()	'検索結果データ
'明細部
Dim apstrMeisaiMessage	'明細画面表示用メッセージ
Dim apintPatternCode	'ﾊﾟﾀｰﾝCD
Dim apstrPatternName	'ﾊﾟﾀｰﾝ名称
Dim apstrPatternTimeFrom'ﾊﾟﾀｰﾝ時刻(From)
Dim apstrPatternTimeTo	'ﾊﾟﾀｰﾝ時刻(To)
%>
