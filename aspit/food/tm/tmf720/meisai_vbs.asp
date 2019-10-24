<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apstrShokuzaiCodeFrom		'食材コード(From)
	Dim apstrShokuzaiCodeTo			'食材コード(To)
	Dim apstrShokuzaiCode			'食材コード(複数)
	Dim apintShokuzaiCodeMethod		'食材コード(指定条件)
	Dim apstrShokuzaiName			'食材名
	Dim apstrKikaku					'規格
	Dim apintDaiBunrui				'大分類
	Dim apintChuBunrui				'中分類
	Dim apintShoBunrui				'小分類
	Dim apstrShiiresakiCodeFrom		'仕入先コード(From)
	Dim apstrShiiresakiCodeTo		'仕入先コード(To)
	Dim apstrShiiresakiCode			'仕入先コード(複数)
	Dim apintShiiresakiCodeMethod	'仕入先コード(指定条件)
	Dim apstrShiiresakiName			'仕入先名
	Dim apintChokuKuraKubun			'直倉区分
	Dim apblnIncludeDiscon			'取扱終了食材を含むか否か
	Dim apstrKijunDate				'基準日
	Dim apintDisplayCount			'表示件数
	Dim apintSortOrder				'表示順
	Dim aplngHacchuShiireStringKbn	'発注先仕入先紐付項目区分
	Dim apstrKaikeiTani				'会計単位
	Dim aplngShiiresakiCode			'仕入先CD

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	'--------------------------------------------------
	'【tmf720】変数初期化処理
	'--------------------------------------------------
	apstrShokuzaiCodeFrom		 = ""
	apstrShokuzaiCodeTo			 = ""
	apstrShokuzaiCode			 = ""
	apintShokuzaiCodeMethod		 = P_CON_SHITEI_METHOD_VALUE
	apstrShokuzaiName			 = ""
	apstrKikaku					 = ""
	apintDaiBunrui				 = 0
	apintChuBunrui				 = 0
	apintShoBunrui				 = 0
	apstrShiiresakiCodeFrom		 = ""
	apstrShiiresakiCodeTo		 = ""
	apstrShiiresakiCode			 = ""
	apintShiiresakiCodeMethod	 = P_CON_SHITEI_METHOD_VALUE
	apstrShiiresakiName			 = ""
	apintChokuKuraKubun			 = P_CON_CHOKU_KURA_KUBUN_ALL
	apblnIncludeDiscon			 = False
	apstrKijunDate				 = cfSetDatetime()
	apintDisplayCount			 = P_CON_MAX_COUNT_DEFAULT
	apintSortOrder				 = P_CON_SORT_ORDER_SHOKUZAI
	aplngHacchuShiireStringKbn	 = P_CON_HACCHU_SIIRE_KUBUN_MAKER
	
	
	'--------------------------------------------------
	'【tmf720】発注先営業所の存在チェック
	'--------------------------------------------------
	Set xParameterList = New ParameterList
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " *"
	xSql = xSql & " FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
	xSql = xSql & " WHERE [発注元仕入先CD] = ?"
	'xSql = xSql & " AND [発注元営業所CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'発注元仕入先CD:Numeric(8, 0)
	'Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)		'発注元営業所CD:Numeric(3, 0)
	
	Select Case cfIsExistData_Param(xSql, xParameterList, "asInitialize_Meisai(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Sub
	Case SQL_DATA_NONE
		apintDefault_ErrCd = 1
		Set xParameterList = Nothing
		Exit Sub
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	'--------------------------------------------------------
	'【tmf720】仕入先CD・会計単位取得処理
	'--------------------------------------------------------
	If Not afGetShiiresakiInfo(aplngShiiresakiCode, aplngHacchuShiireStringKbn, apstrKaikeiTani) Then
		Exit Sub
	End If
	
	'--------------------------------------------------
	'【tmf720】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'起点日を取得
	If Not(cfGetKitenDay_Shiiresaki(aplngLogonShiiresakiCd, cfSetDatetime, apstrKitenDay, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
End Sub
%>
