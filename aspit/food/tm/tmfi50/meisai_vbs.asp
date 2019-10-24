<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apstrCodeFrom		        '食材コード(From)
	Dim apstrCodeTo		            '食材コード(To)
	Dim apintCodeMethod	            'コード(指定条件)
	Dim apstrName			        '食材名称
	
	Dim apintDisplayCount			'表示件数
	Dim apstrShiiresakiCd			'仕入先CD
	'■変数宣言(ajax処理用)
	Dim apintResultCode				'結果コード
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim apstrUpdateDate				'更新日付
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apintCurrentPage			'現在ページ
	Dim apstrSourceId				'イベント起動元ID
	Dim apRequestDataMap

'--TMFI50用	
	Dim aplngSelTenpoCd			'--- 店舗選択
	Dim apstrSelHacchuBunrui	'--- 発注分類選択
	Dim aplngSelDaiBunrui		'--- 大分類選択	
	
	Dim apintSettei             '--- 設定

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
'************************************************************************
	
	'--------------------------------------------------
	'【prototype】変数初期化処理
	'--------------------------------------------------
	apstrCodeFrom		= ""
	apstrCodeTo		= ""
	apintCodeMethod	= G_CON_SHITEI_METHOD_VALUE
	apstrName			= ""
	apintDisplayCount			= P_CON_MAX_COUNT_DEFAULT
	apstrShiiresakiCd			= ""
	apintSettei = 1
	
	
	'--------------------------------------------------
	'【prototype】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	
	'仕入先リストの存在チェック
	If Not cfIsExistShiiresakiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 4
		Exit Sub
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If	

	'食材大分類リストの存在チェック
	If Not cfIsExistShokuzaiDaiBunruiList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		'Call csOutputLogDebug("asInitialize_Sample(sample_vbs.asp)", "食材大分類リスト", apblnConst_DebugMode)
		apintDefault_ErrCd = 3
		Exit Sub
	End If
	
	
		
End Sub
%>
