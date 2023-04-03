<!-- kihon_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'セレクトボックス要素用配列
	Dim aparrHatyuControlList()		'発注基本リスト配列
	Dim aparrHatyuControlListCnt	'発注基本リスト配列件数
	Dim apstrHatyuKihonFlug 		'発注基本設定フラグ
	Dim apstrStartDate 				'使用開始日

Sub asInitialize_Kihon()
'************************************************************************
'*  関数名      : Function asInitialize_Kihon()
'*  機能概要    : 発注基本マスタデータ取得(存在チェック)
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'*              : Rev 15.05.08 No.15_001 カクヤス対応 by 安田
'*              : Rev 16.05.12 No.16_007 ホンダ開発対応 by 佐藤
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 21.8.27  No.261 発注支援機能の強化（s-1122）By 川上
'*              : Rev 23.3.2   V2A9-447 発注支援システムにおける発注入力自動更新機能（s-1204） by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	'--------------------------------------------------
	'【tmfj20】検索条件表示用データを取得
	'--------------------------------------------------
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & "   企業CD"
	xSql = xSql & " , 食材中分類表示"
	xSql = xSql & " , 発注分類表示内容_選択なし"
	xSql = xSql & " , 発注分類表示内容_未登録"
	xSql = xSql & " , 発注分類表示内容_全食材"
	xSql = xSql & " , ｵｰﾀﾞｰﾌﾞｯｸ設定有無"
	xSql = xSql & " , 合計金額表示内容_合算金額"
	xSql = xSql & " , 合計金額表示内容_発注締済"
	xSql = xSql & " , 合計金額表示内容_未締"
	xSql = xSql & " , 発注分類表示制御使用ﾌﾗｸﾞ_仕入先"
	xSql = xSql & " , 発注分類表示制御使用ﾌﾗｸﾞ_部門"
	xSql = xSql & " , 発注入力制限機能"
	xSql = xSql & " , 発注入力ﾃﾞｰﾀの締時機"
	xSql = xSql & " , 科目指定"
	xSql = xSql & " , 複数部門発注機能"
	xSql = xSql & " , 店舗設定許可"
	xSql = xSql & " , 週間発注での切替曜日"
	xSql = xSql & " , 週間発注での基点曜日"
	xSql = xSql & " , 明細自動表示"
	xSql = xSql & " , 前週実績表示"
	xSql = xSql & " , 表示検索項目_発注分類"
	xSql = xSql & " , 表示検索項目_仕入先"
	xSql = xSql & " , 表示検索項目_配送ﾊﾟﾀｰﾝ"
	xSql = xSql & " , 表示検索項目_食材大分類"
	xSql = xSql & " , 表示検索項目_食材中分類"
	xSql = xSql & " , 表示検索項目_食材ｺｰﾄﾞ"
	xSql = xSql & " , 表示検索項目_食材名称"
	xSql = xSql & " , 使用開始日"
	xSql = xSql & " , 発注支援区分"
	xSql = xSql & " , 発注支援方式_発注点発注方式"
    xSql = xSql & " , 発注支援方式_発注点発注方式_小数以下切上フラグ"
	xSql = xSql & " , 発注支援方式_週間必要数量発注方式"
	xSql = xSql & " , 発注UL_自動連携フラグ"
	xSql = xSql & " , 発注UL_自動連携フォルダ"
	xSql = xSql & " , 発注UL_メール送信設定"
	xSql = xSql & " , 発注UL_更新結果ファイル作成設定"
	xSql = xSql & " , ｿﾌﾒﾘ使用ﾌﾗｸﾞ"
	xSql = xSql & " , 未検品一覧機能制御_本部ユーザ自動検索フラグ"
	xSql = xSql & " , 発注支援売上出庫未処理加味有無"
	xSql = xSql & " , 発注支援計算区分"
	xSql = xSql & " FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
	xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)

	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aparrHatyuControlListCnt, aparrHatyuControlList, "asInitialize_Kihon(kihon_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		apstrHatyuKihonFlug = False
	Case Else
		'SQL_SUCCESS
	apstrHatyuKihonFlug = True
	End Select
	Set xParameterList = Nothing
	
End Sub
%>
