<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf720/const.asp"-->
<!--#INCLUDE FILE="../tmf720/default_html.asp"-->
<!--#INCLUDE FILE="../tmf720/default_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 14.7.24  商品情報データ存在チェック時に会計単位による絞り込みを実施 by 鈴木
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'*              : Rev 17.3.8   No.16_073 国分直送システム利用部署追加対応 検索条件「仕入先名」入力後検索実行するとエラーとなる障害対応 by 江崎
'*              : Rev 20.7.9   No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	'■変数宣言
	Dim apintSearchMode				'検索モード
	Dim apintChokuKuraKubun			'直倉区分
	Dim apintDisplayCount			'表示件数
	Dim apintSortOrder				'表示順
	Dim apintRecordStatus			'表示対象ステータス
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim aplngShiiresakiCode			'仕入先CD
	Dim apstrKaikeiTani				'会計単位
	Dim apstrSysDate				'システム日付
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'仕入先リスト配列
	Dim aplngShiiresakiCnt			'仕入先リスト件数
	Dim aparrShiiresakiTbl()		'表示レコード配列
	Dim aplngShiiresakiCnt_New		'仕入先リスト件数_新
	Dim aparrShiiresakiTbl_New()	'表示レコード配列_新
	Dim apintCurrentPage			'現在ページ
	Dim aplngRecordStatusCnt		'表示対象件数
	Dim aparrRecordStatusTbl()		'表示対象配列
	Dim apblnShowCmdUpdate			'更新ボタン表示フラグ
	Dim apblnExistDownloadLink		'ダウンロードリンク存在フラグ
	Dim aplngHacchuShiireStringKbn	'発注先仕入先紐付項目区分
	Dim apstrKijunDate	            '基準日
	
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	apstrLogName		= cfRequestToCStr("strLogName")
	apintSearchMode		= cfRequestToCInt("hidSearchMode", P_CON_SEARCH_MODE_UPDATE)
	apintChokuKuraKubun	= cfRequestToCInt("intChokuKuraKubun", P_CON_CHOKU_KURA_KUBUN_CHOKUSOU)
	apintDisplayCount	= cfRequestToCInt("intDisplayCount", P_CON_MAX_COUNT_DEFAULT)
	apintSortOrder		= cfRequestToCInt("intSortOrder", P_CON_SORT_ORDER_SHOKUZAI)
	apintRecordStatus	= cfRequestToCInt("intRecordStatus", P_CON_RECORD_STATUS_ALL)
	apstrWorkCreateDate	= cfNullToDefault(cfRequestToCStr("strWorkCreateDate"), cfSetDatetime())
	apintCurrentPage	= cfRequestToCInt("intCurrentPage", 1)
	apstrSysDate        = Left(apstrWorkCreateDate, 10)
	apstrKijunDate		= cfRequestToCStr("strKijunDate")
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Select Case apintSearchMode
	Case P_CON_SEARCH_MODE_NEW
		Call asMain_Meisai_Search_New()
	Case P_CON_SEARCH_MODE_UPDATE
		Call asMain_Meisai_Search_Update()
	End Select
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	If apintDefault_ErrCd = 0 Then
		Call asCreateHtml_Meisai_Search()
	Else
		%>
		<!--#INCLUDE FILE="./error.asp"-->
		<%
	End If
	
Sub asMain_Meisai_Search_New()
'************************************************************************
'*  関数名      : Sub asMain_Meisai_Search_New()
'*  機能概要    : 新規登録時のメイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	Dim xstrShokuzaiCode			'食材コード(複数)
	Dim xArrayShokuzaiCode			'食材コード(複数)
	Dim xlngShiiresakiCode			'発注先仕入先CD
	Dim xlngShiiresakiCode_New		'発注先仕入先CD(新)
	Dim xstrSourceId				'起点ID
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	xstrShokuzaiCode	    = Replace(Replace(cfRequestToCStr("strShokuzaiCode"), vbCrLf, vbLf), vbCr, vbLf)
	xArrayShokuzaiCode	    = Split(xstrShokuzaiCode, vbLf)
	xlngShiiresakiCode	    = cfRequestToCLng("lngShiiresakiCode", 0)
	xlngShiiresakiCode_New	= cfRequestToCLng("lngShiiresakiCode_New", 0)
	xstrSourceId		    = cfRequestToCStr("strSourceId")
	
	If xstrSourceId = "" Then
		'--------------------------------------------------------
		' 仕入先CD・会計単位取得処理
		'--------------------------------------------------------
		If Not afGetShiiresakiInfo(aplngShiiresakiCode, aplngHacchuShiireStringKbn, apstrKaikeiTani) Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' ワークテーブル内のデータ事前削除
		'--------------------------------------------------------
		If Not afDeleteWork() Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' 入力食材コードを全てワークテーブルに登録
		'--------------------------------------------------------
		If Not afInsertWork_New(xArrayShokuzaiCode) Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' 既に食材マスタに登録されている食材について、登録対象区分：2⇒1
		'--------------------------------------------------------
		If Not afUpdateWork_Registerd() Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' 商品情報が存在する食材について、登録対象区分：2⇒3
		'--------------------------------------------------------
		If Not afUpdateWork_ExistShohin() Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' 商品情報が存在する食材の仕入先情報を登録
		'--------------------------------------------------------
		If Not afInsertShiiresakiWork_ExistShohin() Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' 必要なASPIT上のマスタが存在する食材について、登録対象区分：3⇒7,8,9
		'--------------------------------------------------------
		If Not afUpdateWork_ExistMaster(xlngShiiresakiCode, xlngShiiresakiCode_New) Then
			Exit Sub
		End If
	Else
        If xstrSourceId = "updateWorkTable" Then
            '一時保存時
	        '--------------------------------------------------------
	        ' 明細表示用データを取得
	        '--------------------------------------------------------
	        Call afGetWorkDataList()
		    Exit Sub
        Else
		    '--------------------------------------------------------
		    ' 画面の内容をワークテーブルに反映
		    '--------------------------------------------------------
		    If Not afUpdateWork_Input() Then
			    Exit Sub
		    End If
        End If
	End If
	
	'--------------------------------------------------------
	' 表示順に応じて行番号を更新
	'--------------------------------------------------------
	If xstrSourceId = "" Or xstrSourceId = "selRecordStatus_Search" Then
		If Not afUpdateWork_RowNumber() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkDataList() Then
		Exit Sub
	End If
	
End Sub


Sub asMain_Meisai_Search_Update()
'************************************************************************
'*  関数名      : Sub asMain_Meisai_Search_Update()
'*  機能概要    : 更新時のメイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xstrSourceId				'起点ID
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
	xstrSourceId		= cfRequestToCStr("strSourceId")
	
	If xstrSourceId = "" Then
		'--------------------------------------------------------
		' ワークテーブル内のデータ事前削除
		'--------------------------------------------------------
		If Not afDeleteWork() Then
			Exit Sub
		End If
		
		'--------------------------------------------------------
		' 検索結果をワークテーブルに登録
		'--------------------------------------------------------
		If Not afInsertWork_Update() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	' 表示順に応じて行番号を更新
	'--------------------------------------------------------
	If xstrSourceId = "" Or xstrSourceId = "updateWorkTable" Then
		If Not afUpdateWork_RowNumber() Then
			Exit Sub
		End If
	End If
	
	'--------------------------------------------------------
	' 明細表示用データを取得
	'--------------------------------------------------------
	If Not afGetWorkDataList() Then
		Exit Sub
	End If
	
End Sub


Function afDeleteWork()
'************************************************************************
'*  関数名      : Function afDeleteWork
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xFlg
	Dim xRcdCount
	
	afDeleteWork = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "DELETE FROM [WTM_業者食材] "
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	'DELETE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteWork(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afDeleteWork = True
	
End Function


Function afInsertWork_New(ByVal vArrayShokuzaiCode())
'************************************************************************
'*  関数名      : Function afInsertWork_New
'*  機能概要    : 入力食材コードを全てワークテーブルに登録
'*  引数        : ByVal vArrayShokuzaiCode：食材コード(複数)(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : INSERT１回で、パラメータをn*7+1＝個使う。SQLServerの上限は2100個。
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xCount
	Dim xInsertFlg
	Dim xIdx
	Dim xRcdCount
	
	afInsertWork_New = False
	
	Set xParameterList = New ParameterList
	xCount = 0
	xInsertFlg = True
	For xIdx = 0 To UBound(vArrayShokuzaiCode)
		'SQL文
		If xInsertFlg Then
			xSql = ""
			xSql = xSql & "INSERT INTO [WTM_業者食材] "
			xSql = xSql & "([SESSIONID]"
			xSql = xSql & ",[作成日時]"
			xSql = xSql & ",[仕入先CD]"
			xSql = xSql & ",[仕入先食材CD]"
			xSql = xSql & ",[直倉区分]"
			xSql = xSql & ",[検索用キーワード]"
			xSql = xSql & ",[発注入力時表示備考]"
			xSql = xSql & ",[取扱終了日]"
			xSql = xSql & ",[登録対象区分]"
			xSql = xSql & ") "
			xSql = xSql & "SELECT"
			xSql = xSql & " ? AS [SESSIONID]"
			Call xParameterList.AddVarchar(Session.SessionID, 20)				'SESSIONID, varchar(20)
			xSql = xSql & ",? AS [作成日時]"
			Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)				'作成日時, varchar(19)
			xSql = xSql & ",? AS [仕入先CD]"
			Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'仕入先CD, numeric(8,0)
			xSql = xSql & ",TMP.[仕入先食材CD]"
			xSql = xSql & ",? AS [直倉区分]"
			Call xParameterList.AddNumeric(apintChokuKuraKubun, 1, 0)			'直倉区分, numeric(1,0)
			xSql = xSql & ",? AS [検索用キーワード]"
			Call xParameterList.AddVarchar("", 100)								'検索用キーワード, varchar(100)
			xSql = xSql & ",? AS [発注入力時表示備考]"
			Call xParameterList.AddVarchar("", 100)								'発注入力時表示備考, varchar(100)
			xSql = xSql & ",? AS [取扱終了日]"
			Call xParameterList.AddVarchar("9999/99/99", 10)					'取扱終了日, varchar(10)
			xSql = xSql & ",? AS [登録対象区分]"
			Call xParameterList.AddNumeric(P_CON_RECORD_STATUS_NO_SHOHIN, 1, 0)	'登録対象区分, numeric(1,0)
			xSql = xSql & " FROM "
			xSql = xSql & "("
			xInsertFlg = False
		End If
		If Trim(vArrayShokuzaiCode(xIdx)) <> "" Then
			If xCount = 0 Then
				xSql = xSql & " SELECT"
			Else
				xSql = xSql & " UNION SELECT"
			End If
			xSql = xSql & " ? AS [仕入先食材CD]"
			Call xParameterList.AddVarchar(Trim(vArrayShokuzaiCode(xIdx)), 20)	'仕入先食材CD, varchar(20)
			xCount = xCount + 1
		End If
		If xCount >= 100 Or (xIdx = UBound(vArrayShokuzaiCode) And xCount > 0) Then
			xSql = xSql & ") AS TMP"
			xSql = xSql & " WHERE NOT EXISTS"
			xSql = xSql & "(SELECT * FROM [WTM_業者食材] AS 登録済 "
			xSql = xSql & " WHERE 登録済.[SESSIONID] = ?"
			Call xParameterList.AddVarchar(Session.SessionID, 20)				'SESSIONID, varchar(20)
			xSql = xSql & " AND 登録済.[作成日時] = ?"
			Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)				'作成日時, varchar(19)
			xSql = xSql & " AND 登録済.[仕入先CD] = ?"
			Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)		'仕入先CD, numeric(8,0)
			xSql = xSql & " AND 登録済.[仕入先食材CD] = TMP.[仕入先食材CD]"
			xSql = xSql & ")"
			
			'INSERT実行
			If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_New(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
				apintDefault_ErrCd = 9999
				Set xParameterList = Nothing
				Exit Function
			End If
			xCount = 0
			xInsertFlg = True
			xParameterList.Clear
		End If
	Next
	
	Set xParameterList = Nothing
	
	afInsertWork_New = True
	
End Function

Function afUpdateWork_Registerd()
'************************************************************************
'*  関数名      : Function afUpdateWork_Registerd
'*  機能概要    : 既に食材マスタに登録されている食材について、登録対象区分：2⇒1
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Registerd = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTM_業者食材] SET"
	xSql = xSql & " [食材名] = TMP.[食材名]"
	xSql = xSql & ",[食材ｶﾅ名] = TMP.[食材ｶﾅ名]"
	xSql = xSql & ",[規格] = TMP.[規格]"
	xSql = xSql & ",[入数] = TMP.[入数]"
	xSql = xSql & ",[大分類CD] = TMP.[大分類CD]"
	xSql = xSql & ",[大分類名] = TMP.[大分類名称]"
	xSql = xSql & ",[中分類CD] = TMP.[中分類CD]"
	xSql = xSql & ",[中分類名] = TMP.[中分類名称]"
	xSql = xSql & ",[小分類CD] = TMP.[小分類CD]"
	xSql = xSql & ",[小分類名] = TMP.[小分類名称]"
	xSql = xSql & ",[旧発注先仕入先CD]     = TMP.[旧発注先仕入先CD]"
	xSql = xSql & ",[旧発注先仕入先表示CD] = TMP.旧発注先仕入先表示CD"
	xSql = xSql & ",[旧発注先仕入先名]     = TMP.旧発注先仕入先名"
	xSql = xSql & ",[新発注先仕入先CD]     = TMP.[新発注先仕入先CD]"
	xSql = xSql & ",[新発注先仕入先表示CD] = TMP.新発注先仕入先表示CD"
	xSql = xSql & ",[新発注先仕入先名]     = TMP.新発注先仕入先名"
	xSql = xSql & ",[新発注先仕入先開始日] = TMP.[新発注先仕入先開始日]"
	xSql = xSql & ",[直倉区分] = TMP.[直倉区分]"
	xSql = xSql & ",[検索用キーワード] = TMP.[検索用キーワード]"
	xSql = xSql & ",[発注入力時表示備考] = TMP.[発注入力時表示備考]"
	xSql = xSql & ",[登録対象区分] = " & P_CON_RECORD_STATUS_REGISTERED '1:食材登録済み
	xSql = xSql & " FROM "
	xSql = xSql & "(SELECT"
	xSql = xSql & " [WTM_業者食材].[SESSIONID]"
	xSql = xSql & ",[WTM_業者食材].[作成日時]"
	xSql = xSql & ",[WTM_業者食材].[仕入先CD]"
	xSql = xSql & ",[WTM_業者食材].[仕入先食材CD]"
	xSql = xSql & ",[M_業者食材].[食材名]"
	xSql = xSql & ",[M_業者食材].[食材ｶﾅ名]"
	xSql = xSql & ",[M_業者食材].[規格]"
	xSql = xSql & ",[M_業者食材].[入数]"
	xSql = xSql & ",[M_業者食材].[大分類CD]"
	xSql = xSql & ",[M_業者食材_大分類].[大分類名称]"
	xSql = xSql & ",[M_業者食材].[中分類CD]"
	xSql = xSql & ",[M_業者食材_中分類].[中分類名称]"
	xSql = xSql & ",[M_業者食材].[小分類CD]"
	xSql = xSql & ",[M_業者食材_小分類].[小分類名称]"
	xSql = xSql & ",[M_業者食材].[旧発注先仕入先CD]"
	xSql = xSql & ",ISNULL(旧発注先仕入先_自社管理情報.[取引仕入先自社管理CD], [M_業者食材].[旧発注先仕入先CD]) AS 旧発注先仕入先表示CD"
	xSql = xSql & ",旧発注先仕入先.[仕入先名称] AS 旧発注先仕入先名"
	xSql = xSql & ",[M_業者食材].[新発注先仕入先CD]"
	xSql = xSql & ",ISNULL(新発注先仕入先_自社管理情報.[取引仕入先自社管理CD], [M_業者食材].[新発注先仕入先CD]) AS 新発注先仕入先表示CD"
	xSql = xSql & ",新発注先仕入先.[仕入先名称] AS 新発注先仕入先名"
	xSql = xSql & ",[M_業者食材].[新発注先仕入先開始日]"
	xSql = xSql & ",[M_業者食材].[直倉区分]"
	xSql = xSql & ",[M_業者食材].[検索用キーワード]"
	xSql = xSql & ",[M_業者食材].[発注入力時表示備考]"
	xSql = xSql & " FROM [WTM_業者食材]"
	xSql = xSql & " INNER JOIN [M_業者食材]"
	xSql = xSql & " ON [M_業者食材].[仕入先CD] = [WTM_業者食材].[仕入先CD]"
	xSql = xSql & " AND [M_業者食材].[仕入先食材CD] = [WTM_業者食材].[仕入先食材CD]"
	xSql = xSql & " LEFT JOIN [M_業者食材_大分類]"
	xSql = xSql & " ON [M_業者食材_大分類].[仕入先CD] = [M_業者食材].[仕入先CD]"
	xSql = xSql & " AND [M_業者食材_大分類].[大分類CD] = [M_業者食材].[大分類CD]"
	xSql = xSql & " LEFT JOIN [M_業者食材_中分類]"
	xSql = xSql & " ON [M_業者食材_中分類].[仕入先CD] = [M_業者食材].[仕入先CD]"
	xSql = xSql & " AND [M_業者食材_中分類].[大分類CD] = [M_業者食材].[大分類CD]"
	xSql = xSql & " AND [M_業者食材_中分類].[中分類CD] = [M_業者食材].[中分類CD]"
	xSql = xSql & " LEFT JOIN [M_業者食材_小分類]"
	xSql = xSql & " ON [M_業者食材_小分類].[仕入先CD] = [M_業者食材].[仕入先CD]"
	xSql = xSql & " AND [M_業者食材_小分類].[大分類CD] = [M_業者食材].[大分類CD]"
	xSql = xSql & " AND [M_業者食材_小分類].[中分類CD] = [M_業者食材].[中分類CD]"
	xSql = xSql & " AND [M_業者食材_小分類].[小分類CD] = [M_業者食材].[小分類CD]"
	xSql = xSql & " LEFT JOIN [M_仕入先]"
	xSql = xSql & " AS 旧発注先仕入先"
	xSql = xSql & " ON 旧発注先仕入先.[仕入先CD] = [WTM_業者食材].[旧発注先仕入先CD]"
	xSql = xSql & " LEFT JOIN [M_仕入先]"
	xSql = xSql & " AS 新発注先仕入先"
	xSql = xSql & " ON 新発注先仕入先.[仕入先CD] = [WTM_業者食材].[新発注先仕入先CD]"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先]"
	xSql = xSql & " AS 旧発注先仕入先_自社管理情報"
	xSql = xSql & " ON 旧発注先仕入先_自社管理情報.[仕入先CD] = [M_業者食材].[仕入先CD]"
	xSql = xSql & " AND 旧発注先仕入先_自社管理情報.[取引仕入先CD] = [M_業者食材].[旧発注先仕入先CD]"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先]"
	xSql = xSql & " AS 新発注先仕入先_自社管理情報"
	xSql = xSql & " ON 新発注先仕入先_自社管理情報.[仕入先CD] = [M_業者食材].[仕入先CD]"
	xSql = xSql & " AND 新発注先仕入先_自社管理情報.[取引仕入先CD] = [M_業者食材].[新発注先仕入先CD]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE TMP.[SESSIONID] = [WTM_業者食材].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [WTM_業者食材].[作成日時]"
	xSql = xSql & " AND TMP.[仕入先CD] = [WTM_業者食材].[仕入先CD]"
	xSql = xSql & " AND TMP.[仕入先食材CD] = [WTM_業者食材].[仕入先食材CD]"
	xSql = xSql & ""
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Registerd(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_Registerd = True
	
End Function

Function afUpdateWork_ExistShohin()
'************************************************************************
'*  関数名      : Function afUpdateWork_ExistShohin
'*  機能概要    : 商品情報が存在する食材について、登録対象区分：2⇒3
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 14.7.24  商品情報データ存在チェック時に会計単位による絞り込みを実施 by 鈴木
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'*              : Rev 20.7.9   No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_ExistShohin = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTM_業者食材]"
	xSql = xSql & "   SET [食材名] = TMP.[商品名漢字]"
	xSql = xSql & "     , [食材ｶﾅ名] = TMP.[正式商品名カナ]"
	xSql = xSql & "     , [規格] = TMP.[規格漢字]"
	xSql = xSql & "     , [入数] = TMP.[入数]"
	xSql = xSql & "     , [大分類CD] = TMP.[カテゴリーコード大]"
	xSql = xSql & "     , [中分類CD] = TMP.[カテゴリーコード中]"
	xSql = xSql & "     , [小分類CD] = TMP.[カテゴリーコード小]"

    If aplngHacchuShiireStringKbn = P_CON_HACCHU_SIIRE_KUBUN_MAKER Then
	    xSql = xSql & "     , [旧発注先仕入先表示CD] = TMP.[メーカーコード]"
    Else
	    xSql = xSql & "     , [旧発注先仕入先表示CD] = CASE WHEN (TMP.[旧_仕入先コード] IS NULL) OR (TMP.[旧_仕入先コード] = '') THEN TMP.[新_仕入先コード]"
	    xSql = xSql & "                                ELSE TMP.[旧_仕入先コード]"
	    xSql = xSql & "                                END"
	    xSql = xSql & "     , [新発注先仕入先表示CD] = CASE WHEN (TMP.[旧_仕入先コード] IS NULL) OR (TMP.[旧_仕入先コード] = '') THEN ''"
	    xSql = xSql & "                                ELSE TMP.[新_仕入先コード]"
	    xSql = xSql & "                                END"
	    xSql = xSql & "     , [新発注先仕入先開始日] = CASE WHEN (TMP.[旧_仕入先コード] IS NULL) OR (TMP.[旧_仕入先コード] = '') THEN '9999/99/99'"
	    xSql = xSql & "                                ELSE "
	    xSql = xSql & "                                     CASE WHEN TMP.[新_適用開始日] IS NULL OR TMP.[新_適用開始日] = '' THEN '9999/99/99'"
	    xSql = xSql & "                                     ELSE CONVERT(varchar(10), CONVERT(datetime, TMP.[新_適用開始日]), 111)"
	    xSql = xSql & "                                     END"
	    xSql = xSql & "                                END"
    End If

	xSql = xSql & "     , [登録対象区分] = " & P_CON_RECORD_STATUS_NO_MASTER '3:マスタ無し
	xSql = xSql & "  FROM (SELECT [WTM_業者食材].[SESSIONID]"
	xSql = xSql & "             , [WTM_業者食材].[作成日時]"
	xSql = xSql & "             , [WTM_業者食材].[仕入先CD]"
	xSql = xSql & "             , [WTM_業者食材].[仕入先食材CD]"
	xSql = xSql & "             , 商品マスタ基本属性部.[商品名漢字]"
	xSql = xSql & "             , 商品マスタ基本属性部.[正式商品名カナ]"
	xSql = xSql & "             , 商品マスタ基本属性部.[規格漢字]"
	xSql = xSql & "             , 商品マスタ基本属性部.[入数]"
	xSql = xSql & "             , 商品マスタ基本属性部.[カテゴリーコード大]"
	xSql = xSql & "             , 商品マスタ基本属性部.[カテゴリーコード中]"
	xSql = xSql & "             , 商品マスタ基本属性部.[カテゴリーコード小]"
	xSql = xSql & "             , 商品マスタ基本属性部.[メーカーコード]"

    If aplngHacchuShiireStringKbn = P_CON_HACCHU_SIIRE_KUBUN_SIIRESAKI Then
	    xSql = xSql & "             , 商品マスタ仕入先属性部.[旧_仕入先コード]"
	    xSql = xSql & "             , 商品マスタ仕入先属性部.[新_仕入先コード]"
	    xSql = xSql & "             , 商品マスタ仕入先属性部.[新_適用開始日]"
    End If

	xSql = xSql & "          FROM [WTM_業者食材]"
	
	xSql = xSql & "         INNER JOIN" & LINK_SERVER_PREFIX_2ND & "[UM_K商品マスタ会計単位別属性部] AS 商品マスタ会計単位別属性部"
	xSql = xSql & "            ON 商品マスタ会計単位別属性部.[国分商品コード] = [WTM_業者食材].[仕入先食材CD]"
	xSql = xSql & "           AND 商品マスタ会計単位別属性部.[仕入先CD]       = ?"
	Call xParameterList.AddNumeric(aplngShiiresakiCode, 8, 0)	'仕入先CD, Numeric(8, 0)
	xSql = xSql & "           AND 商品マスタ会計単位別属性部.[会計単位]       = ?"
	Call xParameterList.AddVarchar(apstrKaikeiTani, 2)	        '会計単位, varchar(2)
	
	xSql = xSql & "         INNER JOIN" & LINK_SERVER_PREFIX_2ND & "[UM_K会計単位マスタ] AS 会計単位マスタ"
	xSql = xSql & "            ON 会計単位マスタ.[仕入先CD] = 商品マスタ会計単位別属性部.[仕入先CD]"
	xSql = xSql & "           AND 会計単位マスタ.[会計単位] = 商品マスタ会計単位別属性部.[会計単位]"
	
	xSql = xSql & "         INNER JOIN" & LINK_SERVER_PREFIX_2ND & "[UM_K商品マスタ基本属性部] AS 商品マスタ基本属性部"
	xSql = xSql & "            ON 商品マスタ基本属性部.[仕入先CD]       = 商品マスタ会計単位別属性部.[仕入先CD]"
	xSql = xSql & "           AND 商品マスタ基本属性部.[グループコード] = 会計単位マスタ.[グループコード]"
	xSql = xSql & "           AND 商品マスタ基本属性部.[国分商品コード] = 商品マスタ会計単位別属性部.[国分商品コード]"

    If aplngHacchuShiireStringKbn = P_CON_HACCHU_SIIRE_KUBUN_SIIRESAKI Then
	    xSql = xSql & "         INNER JOIN" & LINK_SERVER_PREFIX_2ND & "[UM_K商品マスタ仕入先別属性部] AS 商品マスタ仕入先属性部"
	    xSql = xSql & "         ON 商品マスタ仕入先属性部.[仕入先CD]        = 商品マスタ会計単位別属性部.[仕入先CD]"
	    xSql = xSql & "         AND 商品マスタ仕入先属性部.[国分商品コード] = 商品マスタ会計単位別属性部.[国分商品コード]"
	    xSql = xSql & "         AND 商品マスタ仕入先属性部.[会計単位]       = ?"
	    Call xParameterList.AddVarchar(apstrKaikeiTani, 2)	'会計単位, varchar(2)
    End If

	xSql = xSql & "         WHERE [WTM_業者食材].[SESSIONID] = ?"
	xSql = xSql & "           AND [WTM_業者食材].[作成日時] = ?"
	xSql = xSql & "           AND [WTM_業者食材].[登録対象区分] = " & P_CON_RECORD_STATUS_NO_SHOHIN '2:商品情報無し
	xSql = xSql & "       ) AS TMP"
	xSql = xSql & " WHERE TMP.[SESSIONID] = [WTM_業者食材].[SESSIONID]"
	xSql = xSql & "   AND TMP.[作成日時] = [WTM_業者食材].[作成日時]"
	xSql = xSql & "   AND TMP.[仕入先CD] = [WTM_業者食材].[仕入先CD]"
	xSql = xSql & "   AND TMP.[仕入先食材CD] = [WTM_業者食材].[仕入先食材CD]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_ExistShohin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_ExistShohin = True
	
End Function

Function afInsertShiiresakiWork_ExistShohin()
'************************************************************************
'*  関数名      : Function afInsertShiiresakiWork_ExistShohin
'*  機能概要    : 商品情報が存在する食材の仕入先情報を登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertShiiresakiWork_ExistShohin = False
	
	Set xParameterList = New ParameterList

    '旧仕入先を登録
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WTM_業者食材_発注先仕入先] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[仕入先食材CD]"
	xSql = xSql & ",[新旧区分]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注先仕入先名]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " [WTM_業者食材].[SESSIONID]"
	xSql = xSql & ",[WTM_業者食材].[作成日時]"
	xSql = xSql & ",[WTM_業者食材].[仕入先CD]"
	xSql = xSql & ",[WTM_業者食材].[仕入先食材CD]"
	xSql = xSql & ",0"
	xSql = xSql & ",[M_仕入先].[仕入先CD]"
	xSql = xSql & ",[M_仕入先].[仕入先名称]"
	xSql = xSql & " FROM [WTM_業者食材] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] AS 発注先仕入先_自社管理情報"
	xSql = xSql & " ON 発注先仕入先_自社管理情報.[仕入先CD] = [WTM_業者食材].[仕入先CD]"
	xSql = xSql & " AND 発注先仕入先_自社管理情報.[取引仕入先自社管理CD] = [WTM_業者食材].旧発注先仕入先表示CD"
	xSql = xSql & " LEFT JOIN [M_仕入先]"
	xSql = xSql & " ON CONVERT(VARCHAR, [M_仕入先].[仕入先CD]) = ISNULL(CONVERT(VARCHAR, 発注先仕入先_自社管理情報.[取引仕入先CD]), [WTM_業者食材].旧発注先仕入先表示CD)"
	xSql = xSql & " AND EXISTS"
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_仕入先発注_発注先選択].[発注先仕入先CD] = [M_仕入先].[仕入先CD]"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD, numeric(8,0)
	'If apintLogonEigyoshoCd > 0 Then
	'	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注元営業所CD] = ?"
	'	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)	'営業所CD…Numeric(3, 0)
	'End If
	xSql = xSql & ")"
	xSql = xSql & " WHERE [WTM_業者食材].[SESSIONID] = ?"
	xSql = xSql & " AND [WTM_業者食材].[作成日時] = ?"
	xSql = xSql & " AND [WTM_業者食材].[登録対象区分] = " & P_CON_RECORD_STATUS_NO_MASTER '3:マスタ無し
	xSql = xSql & " AND [M_仕入先].[仕入先CD] IS NOT NULL"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertShiiresakiWork_ExistShohin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	End If
	
    xParameterList.Clear()

    '新仕入先を登録
	xSql = ""
	xSql = xSql & "INSERT INTO [WTM_業者食材_発注先仕入先] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[仕入先食材CD]"
	xSql = xSql & ",[新旧区分]"
	xSql = xSql & ",[発注先仕入先CD]"
	xSql = xSql & ",[発注先仕入先名]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " [WTM_業者食材].[SESSIONID]"
	xSql = xSql & ",[WTM_業者食材].[作成日時]"
	xSql = xSql & ",[WTM_業者食材].[仕入先CD]"
	xSql = xSql & ",[WTM_業者食材].[仕入先食材CD]"
	xSql = xSql & ",1"
	xSql = xSql & ",[M_仕入先].[仕入先CD]"
	xSql = xSql & ",[M_仕入先].[仕入先名称]"
	xSql = xSql & " FROM [WTM_業者食材] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先] AS 発注先仕入先_自社管理情報"
	xSql = xSql & " ON 発注先仕入先_自社管理情報.[仕入先CD] = [WTM_業者食材].[仕入先CD]"
	xSql = xSql & " AND 発注先仕入先_自社管理情報.[取引仕入先自社管理CD] = [WTM_業者食材].新発注先仕入先表示CD"
	xSql = xSql & " LEFT JOIN [M_仕入先]"
	xSql = xSql & " ON CONVERT(VARCHAR, [M_仕入先].[仕入先CD]) = ISNULL(CONVERT(VARCHAR, 発注先仕入先_自社管理情報.[取引仕入先CD]), [WTM_業者食材].新発注先仕入先表示CD)"
	xSql = xSql & " AND EXISTS"
	xSql = xSql & "(SELECT * FROM [M_仕入先発注_発注先選択] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_仕入先発注_発注先選択].[発注先仕入先CD] = [M_仕入先].[仕入先CD]"
	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注元仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD, numeric(8,0)
	'If apintLogonEigyoshoCd > 0 Then
	'	xSql = xSql & " AND [M_仕入先発注_発注先選択].[発注元営業所CD] = ?"
	'	Call xParameterList.AddNumeric(apintLogonEigyoshoCd, 3, 0)	'営業所CD…Numeric(3, 0)
	'End If
	xSql = xSql & ")"
	xSql = xSql & " WHERE [WTM_業者食材].[SESSIONID] = ?"
	xSql = xSql & " AND [WTM_業者食材].[作成日時] = ?"
	xSql = xSql & " AND [WTM_業者食材].[登録対象区分] = " & P_CON_RECORD_STATUS_NO_MASTER '3:マスタ無し
	xSql = xSql & " AND [M_仕入先].[仕入先CD] IS NOT NULL"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertShiiresakiWork_ExistShohin(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	End If

	Set xParameterList = Nothing
	
	afInsertShiiresakiWork_ExistShohin = True
	
End Function

Function afUpdateWork_ExistMaster(ByVal vlngShiiresakiCode, vlngShiiresakiCode_New)
'************************************************************************
'*  関数名      : Function afUpdateWork_ExistMaster
'*  機能概要    : 必要なASPIT上のマスタが存在する食材について、登録対象区分：3⇒7,8,9
'*  引数        : ByVal vlngShiiresakiCode     : 指定仕入先CD
'*  引数        : ByVal vlngShiiresakiCode_New : 指定仕入先CD(新)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_ExistMaster = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTM_業者食材] SET"
	xSql = xSql & " [大分類名] = TMP.[大分類名称]"
	xSql = xSql & ",[中分類名] = TMP.[中分類名称]"
	xSql = xSql & ",[小分類名] = TMP.[小分類名称]"
	If vlngShiiresakiCode > 0 Then
		xSql = xSql & ",[旧発注先仕入先CD] = TMP.旧指定仕入先CD"
		xSql = xSql & ",[旧発注先仕入先名] = TMP.旧指定仕入先名"
	Else
		xSql = xSql & ",[旧発注先仕入先CD] = CASE WHEN TMP.旧発注先仕入先数 = 1 THEN MIN旧発注先仕入先CD ELSE NULL END"
		xSql = xSql & ",[旧発注先仕入先名] = "
		xSql = xSql & " CASE WHEN (TMP.旧発注先仕入先数 > 1)"
		xSql = xSql & " THEN NULL"
		xSql = xSql & " ELSE TMP.MIN旧発注先仕入先名"
		xSql = xSql & " END"
	End If
    If aplngHacchuShiireStringKbn = P_CON_HACCHU_SIIRE_KUBUN_MAKER Then
	    xSql = xSql & ",[新発注先仕入先CD] = NULL"
	    xSql = xSql & ",[新発注先仕入先開始日] = '9999/99/99'"
		xSql = xSql & ",[新発注先仕入先名] = NULL"
    Else
	    If vlngShiiresakiCode_New > 0 Then
		    xSql = xSql & ",[新発注先仕入先CD] = TMP.新指定仕入先CD"
		    xSql = xSql & ",[新発注先仕入先名] = TMP.新指定仕入先名"
	    Else
		    xSql = xSql & ",[新発注先仕入先CD] = CASE WHEN TMP.新発注先仕入先数 = 1 THEN MIN新発注先仕入先CD ELSE NULL END"
		    xSql = xSql & ",[新発注先仕入先名] = "
		    xSql = xSql & " CASE WHEN (TMP.新発注先仕入先数 > 1)"
		    xSql = xSql & " THEN NULL"
		    xSql = xSql & " ELSE TMP.MIN新発注先仕入先名"
		    xSql = xSql & " END"
	    End If
    End If
	xSql = xSql & ",[登録対象区分] = CASE"
	xSql = xSql & " WHEN TMP.[大分類名称] IS NULL"
	xSql = xSql & " OR TMP.[中分類名称] IS NULL"
	xSql = xSql & " OR TMP.[小分類名称] IS NULL"
	xSql = xSql & " OR ((ISNULL(TMP.旧発注先仕入先数,0) = 0 AND ISNULL(TMP.新発注先仕入先数,0) = 0)"
	xSql = xSql & "     OR (([WTM_業者食材].[新発注先仕入先開始日] <> '9999/99/99') AND (ISNULL(TMP.旧発注先仕入先数,0) = 0 OR ISNULL(TMP.新発注先仕入先数,0) = 0))"
	xSql = xSql & "    )"
	xSql = xSql & " THEN " & P_CON_RECORD_STATUS_NO_MASTER			'3:マスタ無し
    If vlngShiiresakiCode > 0 And vlngShiiresakiCode_New > 0 Then
        xSql = xSql & " WHEN (TMP.旧指定仕入先CD IS NULL) OR (TMP.新指定仕入先CD IS NULL)"
		xSql = xSql & " THEN " & P_CON_RECORD_STATUS_OTHER_SHIIRE	        '7:指定仕入先以外
    End If
    If vlngShiiresakiCode = 0 And vlngShiiresakiCode_New = 0 Then
		xSql = xSql & " WHEN (TMP.旧発注先仕入先数 > 1 OR TMP.新発注先仕入先数 > 1)"
		xSql = xSql & " THEN " & P_CON_RECORD_STATUS_CHOICE_SHIIRE	        '8:発注先仕入先未選択
    End If
    If vlngShiiresakiCode > 0 And vlngShiiresakiCode_New = 0 Then
        xSql = xSql & " WHEN (TMP.旧指定仕入先CD IS NULL) "
		xSql = xSql & " THEN " & P_CON_RECORD_STATUS_OTHER_SHIIRE	        '7:指定仕入先以外
		xSql = xSql & " WHEN (TMP.新発注先仕入先数 > 1)"
		xSql = xSql & " THEN " & P_CON_RECORD_STATUS_CHOICE_SHIIRE	        '8:発注先仕入先未選択
    End If
    If vlngShiiresakiCode = 0 And vlngShiiresakiCode_New > 0 Then
        xSql = xSql & " WHEN (TMP.新指定仕入先CD IS NULL) "
		xSql = xSql & " THEN " & P_CON_RECORD_STATUS_OTHER_SHIIRE	        '7:指定仕入先以外
		xSql = xSql & " WHEN (TMP.旧発注先仕入先数 > 1)"
		xSql = xSql & " THEN " & P_CON_RECORD_STATUS_CHOICE_SHIIRE	        '8:発注先仕入先未選択
    End If
    xSql = xSql & " ELSE " & P_CON_RECORD_STATUS_REGISTRABLE		        '9:登録対象
	xSql = xSql & " END"
	xSql = xSql & " FROM "
	xSql = xSql & "(SELECT"
	xSql = xSql & " [WTM_業者食材].[SESSIONID]"
	xSql = xSql & ",[WTM_業者食材].[作成日時]"
	xSql = xSql & ",[WTM_業者食材].[仕入先CD]"
	xSql = xSql & ",[WTM_業者食材].[仕入先食材CD]"
	xSql = xSql & ",[M_業者食材_大分類].[大分類名称]"
	xSql = xSql & ",[M_業者食材_中分類].[中分類名称]"
	xSql = xSql & ",[M_業者食材_小分類].[小分類名称]"
	xSql = xSql & ",[WTM_業者食材].[新発注先仕入先開始日]"
	If vlngShiiresakiCode > 0 Then
		xSql = xSql & ",旧指定仕入先.[発注先仕入先CD] AS 旧指定仕入先CD"
		xSql = xSql & ",旧指定仕入先.[発注先仕入先名] AS 旧指定仕入先名"
	End If
	If vlngShiiresakiCode_New > 0 Then
		xSql = xSql & ",新指定仕入先.[発注先仕入先CD] AS 新指定仕入先CD"
		xSql = xSql & ",新指定仕入先.[発注先仕入先名] AS 新指定仕入先名"
	End If
	xSql = xSql & ",MIN(旧発注先仕入先.[発注先仕入先CD]) AS MIN旧発注先仕入先CD"
	xSql = xSql & ",MIN(旧発注先仕入先.[発注先仕入先名]) AS MIN旧発注先仕入先名"
	xSql = xSql & ",MIN(新発注先仕入先.[発注先仕入先CD]) AS MIN新発注先仕入先CD"
	xSql = xSql & ",MIN(新発注先仕入先.[発注先仕入先名]) AS MIN新発注先仕入先名"
	xSql = xSql & ",CASE WHEN MIN(旧発注先仕入先.[発注先仕入先CD]) IS NULL THEN 0"
	xSql = xSql & "      WHEN MIN(旧発注先仕入先.[発注先仕入先CD]) = MAX(旧発注先仕入先.[発注先仕入先CD]) THEN 1"
	xSql = xSql & "      ELSE 2"
	xSql = xSql & " END"
	xSql = xSql & " AS 旧発注先仕入先数"
	xSql = xSql & ",CASE WHEN MIN(新発注先仕入先.[発注先仕入先CD]) IS NULL THEN 0"
	xSql = xSql & "      WHEN MIN(新発注先仕入先.[発注先仕入先CD]) = MAX(新発注先仕入先.[発注先仕入先CD]) THEN 1"
	xSql = xSql & "      ELSE 2"
	xSql = xSql & " END"
	xSql = xSql & " AS 新発注先仕入先数"
	xSql = xSql & " FROM [WTM_業者食材]"
	xSql = xSql & " LEFT JOIN [WTM_業者食材_発注先仕入先]"
	xSql = xSql & " AS 旧発注先仕入先"
	xSql = xSql & " ON 旧発注先仕入先.[SESSIONID] = [WTM_業者食材].[SESSIONID]"
	xSql = xSql & " AND 旧発注先仕入先.[作成日時] = [WTM_業者食材].[作成日時]"
	xSql = xSql & " AND 旧発注先仕入先.[仕入先CD] = [WTM_業者食材].[仕入先CD]"
	xSql = xSql & " AND 旧発注先仕入先.[仕入先食材CD] = [WTM_業者食材].[仕入先食材CD]"
	xSql = xSql & " AND 旧発注先仕入先.[新旧区分] = ?"
	Call xParameterList.AddNumeric(P_CON_SIIRE_OLD, 1, 0)		'新旧区分, numeric(1,0)
	xSql = xSql & " LEFT JOIN [WTM_業者食材_発注先仕入先]"
	xSql = xSql & " AS 新発注先仕入先"
	xSql = xSql & " ON 新発注先仕入先.[SESSIONID] = [WTM_業者食材].[SESSIONID]"
	xSql = xSql & " AND 新発注先仕入先.[作成日時] = [WTM_業者食材].[作成日時]"
	xSql = xSql & " AND 新発注先仕入先.[仕入先CD] = [WTM_業者食材].[仕入先CD]"
	xSql = xSql & " AND 新発注先仕入先.[仕入先食材CD] = [WTM_業者食材].[仕入先食材CD]"
	xSql = xSql & " AND 新発注先仕入先.[新旧区分] = ?"
	Call xParameterList.AddNumeric(P_CON_SIIRE_NEW, 1, 0)		'新旧区分, numeric(1,0)

	If vlngShiiresakiCode > 0 Then
		xSql = xSql & " LEFT JOIN [WTM_業者食材_発注先仕入先]"
		xSql = xSql & " AS 旧指定仕入先"
		xSql = xSql & " ON 旧指定仕入先.[SESSIONID] = [WTM_業者食材].[SESSIONID]"
		xSql = xSql & " AND 旧指定仕入先.[作成日時] = [WTM_業者食材].[作成日時]"
		xSql = xSql & " AND 旧指定仕入先.[仕入先CD] = [WTM_業者食材].[仕入先CD]"
		xSql = xSql & " AND 旧指定仕入先.[仕入先食材CD] = [WTM_業者食材].[仕入先食材CD]"
		xSql = xSql & " AND 旧指定仕入先.[発注先仕入先CD] = ?"
		Call xParameterList.AddNumeric(vlngShiiresakiCode, 8, 0)		'発注先仕入先CD, numeric(8,0)
	    xSql = xSql & " AND 旧指定仕入先.[新旧区分] = ?"
	    Call xParameterList.AddNumeric(P_CON_SIIRE_OLD, 1, 0)		    '新旧区分, numeric(1,0)
	End If
	If vlngShiiresakiCode_New > 0 Then
		xSql = xSql & " LEFT JOIN [WTM_業者食材_発注先仕入先]"
		xSql = xSql & " AS 新指定仕入先"
		xSql = xSql & " ON 新指定仕入先.[SESSIONID] = [WTM_業者食材].[SESSIONID]"
		xSql = xSql & " AND 新指定仕入先.[作成日時] = [WTM_業者食材].[作成日時]"
		xSql = xSql & " AND 新指定仕入先.[仕入先CD] = [WTM_業者食材].[仕入先CD]"
		xSql = xSql & " AND 新指定仕入先.[仕入先食材CD] = [WTM_業者食材].[仕入先食材CD]"
		xSql = xSql & " AND 新指定仕入先.[発注先仕入先CD] = ?"
		Call xParameterList.AddNumeric(vlngShiiresakiCode_New, 8, 0)    '発注先仕入先CD, numeric(8,0)
	    xSql = xSql & " AND 新指定仕入先.[新旧区分] = ?"
	    Call xParameterList.AddNumeric(P_CON_SIIRE_NEW, 1, 0)		    '新旧区分, numeric(1,0)
	End If

	xSql = xSql & " LEFT JOIN [M_業者食材_大分類]"
	xSql = xSql & " ON [M_業者食材_大分類].[仕入先CD] = [WTM_業者食材].[仕入先CD]"
	xSql = xSql & " AND [M_業者食材_大分類].[大分類CD] = [WTM_業者食材].[大分類CD]"
	xSql = xSql & " LEFT JOIN [M_業者食材_中分類]"
	xSql = xSql & " ON [M_業者食材_中分類].[仕入先CD] = [WTM_業者食材].[仕入先CD]"
	xSql = xSql & " AND [M_業者食材_中分類].[大分類CD] = [WTM_業者食材].[大分類CD]"
	xSql = xSql & " AND [M_業者食材_中分類].[中分類CD] = [WTM_業者食材].[中分類CD]"
	xSql = xSql & " LEFT JOIN [M_業者食材_小分類]"
	xSql = xSql & " ON [M_業者食材_小分類].[仕入先CD] = [WTM_業者食材].[仕入先CD]"
	xSql = xSql & " AND [M_業者食材_小分類].[大分類CD] = [WTM_業者食材].[大分類CD]"
	xSql = xSql & " AND [M_業者食材_小分類].[中分類CD] = [WTM_業者食材].[中分類CD]"
	xSql = xSql & " AND [M_業者食材_小分類].[小分類CD] = [WTM_業者食材].[小分類CD]"
	xSql = xSql & " WHERE [WTM_業者食材].[SESSIONID] = ?"
	xSql = xSql & " AND [WTM_業者食材].[作成日時] = ?"
	xSql = xSql & " AND [WTM_業者食材].[登録対象区分] = " & P_CON_RECORD_STATUS_NO_MASTER '3:マスタ無し
	xSql = xSql & " GROUP BY"
	xSql = xSql & " [WTM_業者食材].[SESSIONID]"
	xSql = xSql & ",[WTM_業者食材].[作成日時]"
	xSql = xSql & ",[WTM_業者食材].[仕入先CD]"
	xSql = xSql & ",[WTM_業者食材].[仕入先食材CD]"
	xSql = xSql & ",[M_業者食材_大分類].[大分類名称]"
	xSql = xSql & ",[M_業者食材_中分類].[中分類名称]"
	xSql = xSql & ",[M_業者食材_小分類].[小分類名称]"
	xSql = xSql & ",[WTM_業者食材].[新発注先仕入先開始日]"
	If vlngShiiresakiCode > 0 Then
		xSql = xSql & ",旧指定仕入先.[発注先仕入先CD]"
		xSql = xSql & ",旧指定仕入先.[発注先仕入先名]"
	End If
	If vlngShiiresakiCode_New > 0 Then
		xSql = xSql & ",新指定仕入先.[発注先仕入先CD]"
		xSql = xSql & ",新指定仕入先.[発注先仕入先名]"
	End If
	xSql = xSql & ") AS TMP"

	xSql = xSql & " WHERE TMP.[SESSIONID] = [WTM_業者食材].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [WTM_業者食材].[作成日時]"
	xSql = xSql & " AND TMP.[仕入先CD] = [WTM_業者食材].[仕入先CD]"
	xSql = xSql & " AND TMP.[仕入先食材CD] = [WTM_業者食材].[仕入先食材CD]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	'UPDATE実行
	xParameterList.CommandTimeout = 600
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_ExistMaster(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_ExistMaster = True
	
End Function


Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	Dim xintIndex					    'Index
	Dim xlngShiiresakiCd			    '仕入先CD
	Dim xstrShokuzaiCd				    '仕入先食材CD
	Dim xstrHacchusakiShiiresaki	    '発注先仕入先CD
	Dim xstrHacchusakiShiiresaki_New    '発注先仕入先CD(新)
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	afUpdateWork_Input = False
	
	xArray = Split(cfRequestToCStr("arrIndex"), ",")
	
	Set xParameterList = New ParameterList
	For xIdx = 0 To UBound(xArray)
		On Error Resume Next
		xintIndex					    = Trim(xArray(xIdx))
		xlngShiiresakiCd			    = cfRequestToCLng("lngShiiresakiCd_" & xintIndex, 0)
		xstrShokuzaiCd				    = cfRequestToCStr("strShokuzaiCd_" & xintIndex)
		xstrHacchusakiShiiresaki	    = cfRequestToCStr("lngHacchusakiShiiresaki_" & xintIndex)
		xstrHacchusakiShiiresaki_New	= cfRequestToCStr("lngHacchusakiShiiresaki_New_" & xintIndex)
		If xstrHacchusakiShiiresaki = "" Then
			xstrHacchusakiShiiresaki = Null
		End If
		If xstrHacchusakiShiiresaki_New = "" Then
			xstrHacchusakiShiiresaki_New = Null
		End If
		If err <> 0 Then
			Call csOutputLogTxt(Err.Number, "afUpdateWork_Input(meisai_ajax_search.asp):" & Err.Description, "Error", apstrLogName)
			apintDefault_ErrCd = 9999
			Set xParameterList = Nothing
			Exit Function
		End If
		On Error GoTo 0
		
		'SQL文
		xSql = ""
		xSql = xSql & "UPDATE [WTM_業者食材] SET"
		xSql = xSql & " [旧発注先仕入先CD] = ?"
		Call xParameterList.AddNumeric(xstrHacchusakiShiiresaki, 8, 0)	    '旧発注先仕入先CD, numeric(8, 0)
		xSql = xSql & ",[新発注先仕入先CD] = ?"
		Call xParameterList.AddNumeric(xstrHacchusakiShiiresaki_New, 8, 0)	'新発注先仕入先CD, numeric(8, 0)
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [仕入先CD] = ?"
		xSql = xSql & " AND [仕入先食材CD] = ?"
		Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
		Call xParameterList.AddNumeric(xlngShiiresakiCd, 8, 0)		'仕入先CD, numeric(8, 0)
		Call xParameterList.AddVarchar(xstrShokuzaiCd, 20)			'仕入先食材CD, varchar(20)
		
		'UPDATE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
			apintDefault_ErrCd = 9999
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
	Next
	
	Set xParameterList = Nothing
	
	afUpdateWork_Input = True
	
End Function


Function afUpdateWork_RowNumber()
'************************************************************************
'*  関数名      : Function afUpdateWork_RowNumber
'*  機能概要    : 表示順に応じて行番号を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_RowNumber = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [WTM_業者食材] SET"
	If apintRecordStatus = P_CON_RECORD_STATUS_ALL Then
		xSql = xSql & " [行番号] = TMP.行番号"
	Else
		xSql = xSql & " [行番号] = CASE WHEN [登録対象区分] = ? THEN TMP.行番号 ELSE 0 END"
		Call xParameterList.AddNumeric(apintRecordStatus, 1, 0)	'登録対象区分, numeric(1, 0)
	End If
	xSql = xSql & " FROM"
	xSql = xSql & "(SELECT"
	xSql = xSql & " [WTM_業者食材].[SESSIONID]"
	xSql = xSql & ",[WTM_業者食材].[作成日時]"
	xSql = xSql & ",[WTM_業者食材].[仕入先CD]"
	xSql = xSql & ",[WTM_業者食材].[仕入先食材CD]"
	If apintRecordStatus = P_CON_RECORD_STATUS_ALL Then
		xSql = xSql & ",ROW_NUMBER() OVER (ORDER BY"
	Else
		xSql = xSql & ",ROW_NUMBER() OVER (PARTITION BY [登録対象区分] ORDER BY"
	End If
	Select Case apintSortOrder
	Case P_CON_SORT_ORDER_SHOKUZAI
		xSql = xSql & " [WTM_業者食材].[仕入先食材CD]) AS 行番号"
	Case P_CON_SORT_ORDER_SHIIRESAKI
	    xSql = xSql & " CASE WHEN ? >= [WTM_業者食材].[新発注先仕入先開始日]"
	    xSql = xSql & " THEN [WTM_業者食材].[新発注先仕入先表示CD]"
	    xSql = xSql & " ELSE [WTM_業者食材].[旧発注先仕入先表示CD]"
	    xSql = xSql & " END"
	    Call xParameterList.AddVarchar(apstrKijunDate, 10)				'新発注先仕入先開始日, varchar(10)
	    xSql = xSql & " ,[WTM_業者食材].[仕入先食材CD]) AS 行番号"
	Case P_CON_SORT_ORDER_STATUS
		xSql = xSql & " [WTM_業者食材].[登録対象区分],[WTM_業者食材].[仕入先食材CD]) AS 行番号"
	End Select
	xSql = xSql & " FROM [WTM_業者食材]"
	xSql = xSql & " WHERE [WTM_業者食材].[SESSIONID] = ?"
	xSql = xSql & " AND [WTM_業者食材].[作成日時] = ?"
	xSql = xSql & ") AS TMP"
	xSql = xSql & " WHERE TMP.[SESSIONID] = [WTM_業者食材].[SESSIONID]"
	xSql = xSql & " AND TMP.[作成日時] = [WTM_業者食材].[作成日時]"
	xSql = xSql & " AND TMP.[仕入先CD] = [WTM_業者食材].[仕入先CD]"
	xSql = xSql & " AND TMP.[仕入先食材CD] = [WTM_業者食材].[仕入先食材CD]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_RowNumber(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_RowNumber = True
	
End Function


Function afInsertWork_Update()
'************************************************************************
'*  関数名      : Function afInsertWork_Update
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'*              : Rev 17.3.8   No.16_073 国分直送システム利用部署追加対応 検索条件「仕入先名」入力後検索実行するとエラーとなる障害対応 by 江崎
'************************************************************************
	Dim xstrShokuzaiCodeFrom		'食材コード(From)
	Dim xstrShokuzaiCodeTo			'食材コード(To)
	Dim xstrShokuzaiCode			'食材コード(複数)
	Dim xintShokuzaiCodeMethod		'食材コード(指定条件)
	Dim xstrShokuzaiName			'食材名
	Dim xstrKikaku					'規格
	Dim xintDaiBunrui				'大分類
	Dim xintChuBunrui				'中分類
	Dim xintShoBunrui				'小分類
	Dim xstrShiiresakiCodeFrom		'仕入先コード(From)
	Dim xstrShiiresakiCodeTo		'仕入先コード(To)
	Dim xstrShiiresakiCode			'仕入先コード(複数)
	Dim xintShiiresakiCodeMethod	'仕入先コード(指定条件)
	Dim xstrShiiresakiName			'仕入先名
	Dim xblnIncludeDiscon			'取扱終了食材を含むか否か
	Dim xstrKijunDate				'基準日
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx


	afInsertWork_Update = False
	
	'--------------------------------------------------------
	' POSTされた値を取得
	'--------------------------------------------------------
On Error Resume Next
	Set objBASP = Server.CreateObject("BASP21")
	xstrShokuzaiCodeFrom		= cfRequestToCStr("strShokuzaiCodeFrom")
	xstrShokuzaiCodeTo			= cfRequestToCStr("strShokuzaiCodeTo")
	xstrShokuzaiCode			= Replace(Replace(cfRequestToCStr("strShokuzaiCode"), vbCrLf, vbLf), vbCr, vbLf)
	xintShokuzaiCodeMethod		= cfRequestToCInt("intShokuzaiCodeMethod", P_CON_SHITEI_METHOD_VALUE)
	xstrShokuzaiName			= Trim(cfRequestToCStrWithBASP("strShokuzaiName", objBASP))
	xstrKikaku					= Trim(cfRequestToCStrWithBASP("strKikaku", objBASP))
	xintDaiBunrui				= cfRequestToCInt("intDaiBunrui", 0)
	xintChuBunrui				= cfRequestToCInt("intChuBunrui", 0)
	xintShoBunrui				= cfRequestToCInt("intShoBunrui", 0)
	xstrShiiresakiCodeFrom		= cfRequestToCStr("strShiiresakiCodeFrom")
	xstrShiiresakiCodeTo		= cfRequestToCStr("strShiiresakiCodeTo")
	xstrShiiresakiCode			= Replace(Replace(cfRequestToCStr("strShiiresakiCode"), vbCrLf, vbLf), vbCr, vbLf)
	xintShiiresakiCodeMethod	= cfRequestToCInt("intShiiresakiCodeMethod", P_CON_SHITEI_METHOD_VALUE)
	xstrShiiresakiName			= Trim(cfRequestToCStrWithBASP("strShiiresakiName", objBASP))
	xblnIncludeDiscon			= (cfRequestToCInt("intIncludeDiscon", 0) = 1)
	xstrKijunDate				= cfRequestToCStr("strKijunDate")
	Set objBASP = Nothing
	If apblnConst_DebugMode Then
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "xstrShokuzaiCodeFrom=" & xstrShokuzaiCodeFrom, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "xstrShokuzaiCodeTo=" & xstrShokuzaiCodeTo, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "xstrShokuzaiCode=" & xstrShokuzaiCode, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "xintShokuzaiCodeMethod=" & xintShokuzaiCodeMethod, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "xstrShokuzaiName=" & xstrShokuzaiName, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "xstrKikaku=" & xstrKikaku, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "xintDaiBunrui=" & xintDaiBunrui, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "xintChuBunrui=" & xintChuBunrui, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "xintShoBunrui=" & xintShoBunrui, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "xstrShiiresakiCodeFrom=" & xstrShiiresakiCodeFrom, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "xstrShiiresakiCodeTo=" & xstrShiiresakiCodeTo, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "xstrShiiresakiCode=" & xstrShiiresakiCode, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "xintShiiresakiCodeMethod=" & xintShiiresakiCodeMethod, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "xstrShiiresakiName=" & xstrShiiresakiName, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "xblnIncludeDiscon=" & xblnIncludeDiscon, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "xstrKijunDate=" & xstrKijunDate, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "apintChokuKuraKubun=" & apintChokuKuraKubun, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "apintDisplayCount=" & apintDisplayCount, apblnConst_DebugMode)
		Call csOutputLogDebug("afInsertWork_Update(meisai_ajax_search.asp)", "apintSortOrder=" & apintSortOrder, apblnConst_DebugMode)
	End If
On Error GoTo 0
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [WTM_業者食材] "
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[仕入先食材CD]"
	xSql = xSql & ",[食材名]"
	xSql = xSql & ",[食材ｶﾅ名]"
	xSql = xSql & ",[規格]"
	xSql = xSql & ",[入数]"
	xSql = xSql & ",[大分類CD]"
	xSql = xSql & ",[大分類名]"
	xSql = xSql & ",[中分類CD]"
	xSql = xSql & ",[中分類名]"
	xSql = xSql & ",[小分類CD]"
	xSql = xSql & ",[小分類名]"
	xSql = xSql & ",[旧発注先仕入先CD]"
	xSql = xSql & ",[新発注先仕入先CD]"
	xSql = xSql & ",[新発注先仕入先開始日]"
	xSql = xSql & ",[旧発注先仕入先表示CD]"
	xSql = xSql & ",[旧発注先仕入先名]"
	xSql = xSql & ",[新発注先仕入先表示CD]"
	xSql = xSql & ",[新発注先仕入先名]"
	xSql = xSql & ",[直倉区分]"
	xSql = xSql & ",[検索用キーワード]"
	xSql = xSql & ",[発注入力時表示備考]"
	xSql = xSql & ",[取扱終了日]"
	xSql = xSql & ",[登録対象区分]"
	xSql = xSql & ",[行番号]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS SESSIONID"
	xSql = xSql & ",? AS 作成日時"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	xSql = xSql & ",[M_業者食材].[仕入先CD]"
	xSql = xSql & ",[M_業者食材].[仕入先食材CD]"
	xSql = xSql & ",[M_業者食材].[食材名]"
	xSql = xSql & ",[M_業者食材].[食材ｶﾅ名]"
	xSql = xSql & ",[M_業者食材].[規格]"
	xSql = xSql & ",[M_業者食材].[入数]"
	xSql = xSql & ",[M_業者食材].[大分類CD]"
	xSql = xSql & ",[M_業者食材_大分類].[大分類名称] AS 大分類名"
	xSql = xSql & ",[M_業者食材].[中分類CD]"
	xSql = xSql & ",[M_業者食材_中分類].[中分類名称] AS 中分類名"
	xSql = xSql & ",[M_業者食材].[小分類CD]"
	xSql = xSql & ",[M_業者食材_小分類].[小分類名称] AS 小分類名"
	xSql = xSql & ",[M_業者食材].[旧発注先仕入先CD]"
	xSql = xSql & ",[M_業者食材].[新発注先仕入先CD]"
	xSql = xSql & ",[M_業者食材].[新発注先仕入先開始日]"
	xSql = xSql & ",ISNULL(発注先仕入先_自社管理情報.[取引仕入先自社管理CD],[M_業者食材].[旧発注先仕入先CD]) AS 旧発注先仕入先CD"
	xSql = xSql & ",[旧_仕入先].[仕入先名称] AS 旧発注先仕入先名"
	xSql = xSql & ",ISNULL(発注先仕入先_自社管理情報.[取引仕入先自社管理CD],[M_業者食材].[新発注先仕入先CD]) AS 新発注先仕入先CD"
	xSql = xSql & ",[新_仕入先].[仕入先名称] AS 新発注先仕入先名"
	xSql = xSql & ",[M_業者食材].[直倉区分]"
	xSql = xSql & ",[M_業者食材].[検索用キーワード]"
	xSql = xSql & ",[M_業者食材].[発注入力時表示備考]"
	xSql = xSql & ",ISNULL([M_業者食材].[取扱終了日], '9999/99/99') AS 取扱終了日"
	xSql = xSql & "," & P_CON_RECORD_STATUS_REGISTRABLE & " AS 登録対象区分"	'9:登録対象
	xSql = xSql & ",RANK() OVER (ORDER BY [M_業者食材].[仕入先食材CD]) AS 行番号"
	xSql = xSql & " FROM [M_業者食材] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [M_業者食材_大分類] WITH(NOLOCK)"
	xSql = xSql & " ON [M_業者食材_大分類].[仕入先CD] = [M_業者食材].[仕入先CD]"
	xSql = xSql & " AND [M_業者食材_大分類].[大分類CD] = [M_業者食材].[大分類CD]"
	xSql = xSql & " LEFT JOIN [M_業者食材_中分類] WITH(NOLOCK)"
	xSql = xSql & " ON [M_業者食材_中分類].[仕入先CD] = [M_業者食材].[仕入先CD]"
	xSql = xSql & " AND [M_業者食材_中分類].[大分類CD] = [M_業者食材].[大分類CD]"
	xSql = xSql & " AND [M_業者食材_中分類].[中分類CD] = [M_業者食材].[中分類CD]"
	xSql = xSql & " LEFT JOIN [M_業者食材_小分類] WITH(NOLOCK)"
	xSql = xSql & " ON [M_業者食材_小分類].[仕入先CD] = [M_業者食材].[仕入先CD]"
	xSql = xSql & " AND [M_業者食材_小分類].[大分類CD] = [M_業者食材].[大分類CD]"
	xSql = xSql & " AND [M_業者食材_小分類].[中分類CD] = [M_業者食材].[中分類CD]"
	xSql = xSql & " AND [M_業者食材_小分類].[小分類CD] = [M_業者食材].[小分類CD]"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先]"
	xSql = xSql & " AS 発注先仕入先_自社管理情報"
	xSql = xSql & " ON 発注先仕入先_自社管理情報.[仕入先CD] = [M_業者食材].[仕入先CD]"
	xSql = xSql & " AND 発注先仕入先_自社管理情報.[取引仕入先CD] = CASE"
	xSql = xSql & " WHEN ? >= [M_業者食材].[新発注先仕入先開始日]"
	xSql = xSql & " THEN [M_業者食材].[新発注先仕入先CD]"
	xSql = xSql & " ELSE [M_業者食材].[旧発注先仕入先CD]"
	xSql = xSql & " END"
	Call xParameterList.AddVarchar(xstrKijunDate, 10)				'新発注先仕入先開始日, varchar(10)
	xSql = xSql & " LEFT JOIN [M_仕入先] 旧_仕入先"
	xSql = xSql & " ON 旧_仕入先.[仕入先CD] = [M_業者食材].[旧発注先仕入先CD]"
	xSql = xSql & " LEFT JOIN [M_仕入先] 新_仕入先"
	xSql = xSql & " ON 新_仕入先.[仕入先CD] = [M_業者食材].[新発注先仕入先CD]"
	xSql = xSql & " WHERE [M_業者食材].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD, numeric(8,0)
	Select Case xintShokuzaiCodeMethod
	Case P_CON_SHITEI_METHOD_VALUE
		If xstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND [M_業者食材].[仕入先食材CD] = ?"
			Call xParameterList.AddVarchar(xstrShokuzaiCodeFrom, 20)	'仕入先食材CD, varchar(20)
		End If
	Case P_CON_SHITEI_METHOD_PREFIX_SEARCH
		If xstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND [M_業者食材].[仕入先食材CD] LIKE ?"
			Call xParameterList.AddVarchar(xstrShokuzaiCodeFrom & "%", 21)	'仕入先食材CD, varchar(20)
		End If
	Case P_CON_SHITEI_METHOD_RANGE
		If xstrShokuzaiCodeFrom <> "" Then
			xSql = xSql & " AND [M_業者食材].[仕入先食材CD] >= ?"
			Call xParameterList.AddVarchar(xstrShokuzaiCodeFrom, 20)	'仕入先食材CD, varchar(20)
		End If
		If xstrShokuzaiCodeTo <> "" Then
			xSql = xSql & " AND [M_業者食材].[仕入先食材CD] <= ?"
			Call xParameterList.AddVarchar(xstrShokuzaiCodeTo, 20)	'仕入先食材CD, varchar(20)
		End If
	Case P_CON_SHITEI_METHOD_MULTIPLE
		If xstrShokuzaiCode <> "" Then
			xArray = Split(xstrShokuzaiCode, vbLf)
			xSql = xSql & " AND [M_業者食材].[仕入先食材CD] IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx > 0 Then
					xSql = xSql & ", ?"
				Else
					xSql = xSql & "?"
				End If
				Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)	'仕入先食材CD, varchar(20)
			Next
			xSql = xSql & ")"
		End If
	End Select
	If xstrShokuzaiName <> "" Then
		xSql = xSql & " AND ([M_業者食材].[食材名] LIKE ? OR [M_業者食材].[食材ｶﾅ名] LIKE ?)"
		Call xParameterList.AddVarchar("%" & xstrShokuzaiName & "%", 52)	'食材名, varchar(50)
		Call xParameterList.AddVarchar("%" & xstrShokuzaiName & "%", 52)	'食材ｶﾅ名, varchar(50)
	End If
	If xstrKikaku <> "" Then
		xSql = xSql & " AND [M_業者食材].[規格] LIKE ?"
		Call xParameterList.AddVarchar("%" & xstrKikaku & "%", 22)	'規格, varchar(20)
	End If
	If xintDaiBunrui <> 0 Then
		xSql = xSql & " AND [M_業者食材].[大分類CD] = ?"
		Call xParameterList.AddNumeric(xintDaiBunrui, 4, 0)	'大分類CD, numeric(4, 0)
	End If
	If xintChuBunrui <> 0 Then
		xSql = xSql & " AND [M_業者食材].[中分類CD] = ?"
		Call xParameterList.AddNumeric(xintChuBunrui, 4, 0)	'中分類CD, numeric(4, 0)
	End If
	If xintShoBunrui <> 0 Then
		xSql = xSql & " AND [M_業者食材].[小分類CD] = ?"
		Call xParameterList.AddNumeric(xintShoBunrui, 4, 0)	'小分類CD, numeric(4, 0)
	End If
	Select Case xintShiiresakiCodeMethod
	Case P_CON_SHITEI_METHOD_VALUE
		If xstrShiiresakiCodeFrom <> "" Then
			xSql = xSql & " AND ISNULL(発注先仕入先_自社管理情報.[取引仕入先自社管理CD], CASE"
			xSql = xSql & " WHEN ? >= [M_業者食材].[新発注先仕入先開始日]"
			xSql = xSql & " THEN CONVERT(VARCHAR, [M_業者食材].[新発注先仕入先CD])"
			xSql = xSql & " ELSE CONVERT(VARCHAR, [M_業者食材].[旧発注先仕入先CD])"
			xSql = xSql & " END) = ?"
			Call xParameterList.AddVarchar(xstrKijunDate, 10)				'新発注先仕入先開始日, varchar(10)
			Call xParameterList.AddVarchar(xstrShiiresakiCodeFrom, 20)		'取引仕入先自社管理CD, varchar(20)
		End If
	Case P_CON_SHITEI_METHOD_PREFIX_SEARCH
		If xstrShiiresakiCodeFrom <> "" Then
			xSql = xSql & " AND ISNULL(発注先仕入先_自社管理情報.[取引仕入先自社管理CD], CASE"
			xSql = xSql & " WHEN ? >= [M_業者食材].[新発注先仕入先開始日]"
			xSql = xSql & " THEN CONVERT(VARCHAR, [M_業者食材].[新発注先仕入先CD])"
			xSql = xSql & " ELSE CONVERT(VARCHAR, [M_業者食材].[旧発注先仕入先CD])"
			xSql = xSql & " END) LIKE ?"
			Call xParameterList.AddVarchar(xstrKijunDate, 10)					'新発注先仕入先開始日, varchar(10)
			Call xParameterList.AddVarchar(xstrShiiresakiCodeFrom & "%", 21)	'取引仕入先自社管理CD, varchar(20)
		End If
	Case P_CON_SHITEI_METHOD_RANGE
		If xstrShiiresakiCodeFrom <> "" Then
			xSql = xSql & " AND ISNULL(発注先仕入先_自社管理情報.[取引仕入先自社管理CD], CASE"
			xSql = xSql & " WHEN ? >= [M_業者食材].[新発注先仕入先開始日]"
			xSql = xSql & " THEN CONVERT(VARCHAR, [M_業者食材].[新発注先仕入先CD])"
			xSql = xSql & " ELSE CONVERT(VARCHAR, [M_業者食材].[旧発注先仕入先CD])"
			xSql = xSql & " END) >= ?"
			Call xParameterList.AddVarchar(xstrKijunDate, 10)				'新発注先仕入先開始日, varchar(10)
			Call xParameterList.AddVarchar(xstrShiiresakiCodeFrom, 20)		'取引仕入先自社管理CD, varchar(20)
		End If
		If xstrShiiresakiCodeTo <> "" Then
			xSql = xSql & " AND ISNULL(発注先仕入先_自社管理情報.[取引仕入先自社管理CD], CASE"
			xSql = xSql & " WHEN ? >= [M_業者食材].[新発注先仕入先開始日]"
			xSql = xSql & " THEN CONVERT(VARCHAR, [M_業者食材].[新発注先仕入先CD])"
			xSql = xSql & " ELSE CONVERT(VARCHAR, [M_業者食材].[旧発注先仕入先CD])"
			xSql = xSql & " END) <= ?"
			Call xParameterList.AddVarchar(xstrKijunDate, 10)				'新発注先仕入先開始日, varchar(10)
			Call xParameterList.AddVarchar(xstrShiiresakiCodeTo, 20)		'取引仕入先自社管理CD, varchar(20)
		End If
	Case P_CON_SHITEI_METHOD_MULTIPLE
		If xstrShiiresakiCode <> "" Then
			xArray = Split(xstrShiiresakiCode, vbLf)
			xSql = xSql & " AND ISNULL(発注先仕入先_自社管理情報.[取引仕入先自社管理CD], CASE"
			xSql = xSql & " WHEN ? >= [M_業者食材].[新発注先仕入先開始日]"
			xSql = xSql & " THEN CONVERT(VARCHAR, [M_業者食材].[新発注先仕入先CD])"
			xSql = xSql & " ELSE CONVERT(VARCHAR, [M_業者食材].[旧発注先仕入先CD])"
			xSql = xSql & " END) IN ("
			Call xParameterList.AddVarchar(xstrKijunDate, 10)				'新発注先仕入先開始日, varchar(10)
			For xIdx = 0 To UBound(xArray)
				If xIdx > 0 Then
					xSql = xSql & ", ?"
				Else
					xSql = xSql & "?"
				End If
				Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)		'取引仕入先自社管理CD, varchar(20)
			Next
			xSql = xSql & ")"
		End If
	End Select
	If xstrShiiresakiName <> "" Then
		xSql = xSql & " AND ("

		xSql = xSql & "     ("
		xSql = xSql & "      CASE"
		xSql = xSql & "      WHEN ? >= [M_業者食材].[新発注先仕入先開始日]"
		xSql = xSql & "      THEN 新_仕入先.[仕入先名称]"
		xSql = xSql & "      ELSE 旧_仕入先.[仕入先名称]"
		xSql = xSql & "      END"
		xSql = xSql & "     ) LIKE ?"
		Call xParameterList.AddVarchar(xstrKijunDate, 10)				'新発注先仕入先開始日, varchar(10)
		Call xParameterList.AddVarchar("%" & xstrShiiresakiName & "%", 52)	'仕入先名称, varchar(50)
		xSql = xSql & "     OR"
		xSql = xSql & "     ("
		xSql = xSql & "      CASE"
		xSql = xSql & "      WHEN ? >= [M_業者食材].[新発注先仕入先開始日]"
		xSql = xSql & "      THEN 新_仕入先.[仕入先ｶﾅ名称]"
		xSql = xSql & "      ELSE 旧_仕入先.[仕入先ｶﾅ名称]"
		xSql = xSql & "      END"
		xSql = xSql & "     ) LIKE ?"
		Call xParameterList.AddVarchar(xstrKijunDate, 10)				'新発注先仕入先開始日, varchar(10)
		Call xParameterList.AddVarchar("%" & xstrShiiresakiName & "%", 52)	'仕入先ｶﾅ名称, varchar(50)
		xSql = xSql & "     OR"
		xSql = xSql & "     ("
		xSql = xSql & "      CASE"
		xSql = xSql & "      WHEN ? >= [M_業者食材].[新発注先仕入先開始日]"
		xSql = xSql & "      THEN 新_仕入先.[仕入先略称]"
		xSql = xSql & "      ELSE 旧_仕入先.[仕入先略称]"
		xSql = xSql & "      END"
		xSql = xSql & "     ) LIKE ?"
		Call xParameterList.AddVarchar(xstrKijunDate, 10)				'新発注先仕入先開始日, varchar(10)
		Call xParameterList.AddVarchar("%" & xstrShiiresakiName & "%", 52)	'仕入先略称, varchar(30)

		xSql = xSql & "     )"
	End If
	If apintChokuKuraKubun <> P_CON_CHOKU_KURA_KUBUN_ALL Then
		xSql = xSql & " AND [M_業者食材].[直倉区分] = ?"
		Call xParameterList.AddNumeric(apintChokuKuraKubun, 1, 0)	'直倉区分, numeric(1, 0)
	End If
	If Not(xblnIncludeDiscon) Then
		xSql = xSql & " AND [M_業者食材].[取扱終了日] > ?"
		Call xParameterList.AddVarchar(xstrKijunDate, 10)	'取扱終了日, varchar(10)
	End If
	
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_Update(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertWork_Update = True
	
End Function


Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	Dim xlngRecordFrom				'検索行番号開始
	Dim xlngRecordTo				'検索行番号開始
	Dim xSql
	Dim xParameterList
	Dim xTemp
	Dim xIdx
	
	afGetWorkDataList = False
	
	xlngRecordFrom = apintDisplayCount * (apintCurrentPage - 1) + 1
	xlngRecordTo   = apintDisplayCount * apintCurrentPage
	
	Set xParameterList = New ParameterList
	'SQL文(件数取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " COUNT(*) AS 件数"
	xSql = xSql & " FROM [WTM_業者食材]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] > 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	
	Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		aplngDataCount = CLng(xTemp)
	End Select
	xParameterList.Clear()
	
	If apintSearchMode = P_CON_SEARCH_MODE_NEW Then
		'SQL文(登録対象リスト取得)
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & " " & P_CON_RECORD_STATUS_ALL & " AS 登録対象区分"
		xSql = xSql & ",'全て' AS 名称"
		xSql = xSql & ",1 AS SORT_ORDER"
		xSql = xSql & " UNION "
		xSql = xSql & "SELECT"
		xSql = xSql & " 登録対象区分"
		xSql = xSql & ",名称"
		xSql = xSql & ",SORT_ORDER"
		xSql = xSql & " FROM"
		xSql = xSql & "(SELECT " & P_CON_RECORD_STATUS_REGISTRABLE & " AS 登録対象区分,'登録対象' AS 名称,2 AS SORT_ORDER"
		xSql = xSql & " UNION"
		xSql = xSql & " SELECT " & P_CON_RECORD_STATUS_CHOICE_SHIIRE & " AS 登録対象区分,'発注先仕入先未選択' AS 名称,3 AS SORT_ORDER"
		xSql = xSql & " UNION"
		xSql = xSql & " SELECT " & P_CON_RECORD_STATUS_OTHER_SHIIRE & " AS 登録対象区分,'指定仕入先以外' AS 名称,4 AS SORT_ORDER"
		xSql = xSql & " UNION"
		xSql = xSql & " SELECT " & P_CON_RECORD_STATUS_NO_SHOHIN & " AS 登録対象区分,'商品情報無し' AS 名称,5 AS SORT_ORDER"
		xSql = xSql & " UNION"
		xSql = xSql & " SELECT " & P_CON_RECORD_STATUS_NO_MASTER & " AS 登録対象区分,'マスタ無し' AS 名称,6 AS SORT_ORDER"
		xSql = xSql & " UNION"
		xSql = xSql & " SELECT " & P_CON_RECORD_STATUS_REGISTERED & " AS 登録対象区分,'食材登録済み' AS 名称,7 AS SORT_ORDER"
		xSql = xSql & ") AS TMP"
		xSql = xSql & " WHERE EXISTS "
		xSql = xSql & "(SELECT * FROM [WTM_業者食材]"
		xSql = xSql & " WHERE [WTM_業者食材].[登録対象区分] = TMP.登録対象区分"
		xSql = xSql & " AND [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & ")"
		xSql = xSql & " ORDER BY SORT_ORDER"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
		
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordStatusCnt, aparrRecordStatusTbl, _
											  "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			apintDefault_ErrCd = 9999
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			Erase aparrRecordStatusTbl
		Case Else
			'SQL_SUCCESS
			apblnExistDownloadLink = False
			apblnShowCmdUpdate = False
			For xIdx = 0 To UBound(aparrRecordStatusTbl, 2)
				Select Case CInt(aparrRecordStatusTbl(0, xIdx))
				Case P_CON_RECORD_STATUS_NO_SHOHIN, P_CON_RECORD_STATUS_NO_MASTER, P_CON_RECORD_STATUS_OTHER_SHIIRE
					apblnExistDownloadLink = True
					Exit For
				End Select
			Next
		End Select
		xParameterList.Clear()
		
		'SQL文(旧発注先仕入先リスト取得)
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & " [仕入先CD]"
		xSql = xSql & ",[仕入先食材CD]"
		xSql = xSql & ",[発注先仕入先CD]"
		xSql = xSql & ",[発注先仕入先名]"
		xSql = xSql & " FROM [WTM_業者食材_発注先仕入先]"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [新旧区分] = ?"
		xSql = xSql & " ORDER BY"
		xSql = xSql & " [仕入先CD]"
		xSql = xSql & ",[仕入先食材CD]"
		xSql = xSql & ",[発注先仕入先名]"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	    Call xParameterList.AddNumeric(P_CON_SIIRE_OLD, 1, 0)	'新旧区分, numeric(1, 0)
		
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngShiiresakiCnt, aparrShiiresakiTbl, _
											  "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			apintDefault_ErrCd = 9999
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			Erase aparrShiiresakiTbl
		Case Else
			'SQL_SUCCESS
		End Select
		xParameterList.Clear()

		'SQL文(新発注先仕入先リスト取得)
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & " [仕入先CD]"
		xSql = xSql & ",[仕入先食材CD]"
		xSql = xSql & ",[発注先仕入先CD]"
		xSql = xSql & ",[発注先仕入先名]"
		xSql = xSql & " FROM [WTM_業者食材_発注先仕入先]"
		xSql = xSql & " WHERE [SESSIONID] = ?"
		xSql = xSql & " AND [作成日時] = ?"
		xSql = xSql & " AND [新旧区分] = ?"
		xSql = xSql & " ORDER BY"
		xSql = xSql & " [仕入先CD]"
		xSql = xSql & ",[仕入先食材CD]"
		xSql = xSql & ",[発注先仕入先名]"
		Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	    Call xParameterList.AddNumeric(P_CON_SIIRE_NEW, 1, 0)	'新旧区分, numeric(1, 0)
		
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngShiiresakiCnt_New, aparrShiiresakiTbl_New, _
											  "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			apintDefault_ErrCd = 9999
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			Erase aparrShiiresakiTbl_New
		Case Else
			'SQL_SUCCESS
		End Select
		xParameterList.Clear()
	Else
		aplngRecordStatusCnt = 0
		Erase aparrRecordStatusTbl
		aplngShiiresakiCnt_New = 0
		Erase aparrShiiresakiTbl_New
	End If
	
	For xIdx = 0 To aplngRecordStatusCnt - 1
		Select Case CInt(aparrRecordStatusTbl(0, xIdx))
		Case P_CON_RECORD_STATUS_REGISTRABLE
			apblnShowCmdUpdate = True
			Exit For
		Case P_CON_RECORD_STATUS_CHOICE_SHIIRE
			If aplngShiiresakiCnt > 0 Or aplngShiiresakiCnt_New > 0 Then
				apblnShowCmdUpdate = True
				Exit For
			End If
		End Select
	Next
	
	'SQL文(表示用リスト取得)
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [登録対象区分]"			'0
	xSql = xSql & ",[仕入先CD]"				'1
	xSql = xSql & ",[仕入先食材CD]"			'2
	xSql = xSql & ",[食材名]"				'3
	xSql = xSql & ",[食材ｶﾅ名]"				'4
	xSql = xSql & ",[規格]"					'5
	xSql = xSql & ",[入数]"					'6
	xSql = xSql & ",[大分類CD]"				'7
	xSql = xSql & ",[大分類名]"				'8
	xSql = xSql & ",[中分類CD]"				'9
	xSql = xSql & ",[中分類名]"				'10
	xSql = xSql & ",[小分類CD]"				'11
	xSql = xSql & ",[小分類名]"				'12
	xSql = xSql & ",[旧発注先仕入先CD]"		'13
	xSql = xSql & ",[新発注先仕入先CD]"		'14
	xSql = xSql & ",[新発注先仕入先開始日]"	'15
	xSql = xSql & ",[旧発注先仕入先表示CD]"	'16
	xSql = xSql & ",[旧発注先仕入先名]"		'17
	xSql = xSql & ",[直倉区分]"				'18
	xSql = xSql & ",[検索用キーワード]"		'19
	xSql = xSql & ",[発注入力時表示備考]"	'20
	xSql = xSql & ",[取扱終了日]"			'21
	xSql = xSql & ",[行番号]"				'22
	xSql = xSql & ",[新発注先仕入先表示CD]"	'23
	xSql = xSql & ",[新発注先仕入先名]"		'24

	xSql = xSql & " FROM [WTM_業者食材]"
	xSql = xSql & " WHERE [SESSIONID] = ?"
	xSql = xSql & " AND [作成日時] = ?"
	xSql = xSql & " AND [行番号] BETWEEN ? AND ?"
	xSql = xSql & " ORDER BY [行番号]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddNumeric(xlngRecordFrom, 8, 0)	'行番号, numeric(8, 0)
	Call xParameterList.AddNumeric(xlngRecordTo, 8, 0)		'行番号, numeric(8, 0)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, aplngRecordCnt, aparrRecordTbl, "afGetWorkDataList(meisai_ajax_search.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase aparrRecordTbl
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetWorkDataList = True
	
End Function


Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	Const IDX_RECORD_STATUS		= 0
	Const IDX_SHIIRESAKI_CODE = 16
	Const IDX_SHIIRESAKI_NAME = 17
	Const IDX_SHIIRESAKI_CODE_NEW   = 23
	Const IDX_SHIIRESAKI_SWITCH_DAY = 15
	Const IDX_SHIIRESAKI_NAME_NEW	= 24

	Dim xMaxPage			    '総ページ数
	Dim xVisibleBtnPrev		    '前ページボタン表示スタイル
	Dim xVisibleBtnNext		    '次ページボタン表示スタイル
	Dim xShiiresakiCode
	Dim xShiiresakiName
	Dim xShiiresakiCode_Comp    '仕入先コード比較用
	Dim xShiiresakiName_Comp    '仕入先名称比較用
	Dim xIdx
	
	If apintRecordStatus = P_CON_RECORD_STATUS_ALL And aplngRecordCnt = 0 Then
		Call asCreateHtml_Meisai_NoData()
		Exit Sub
	End If
	' 総ページ数
	xMaxPage = (aplngDataCount + apintDisplayCount - 1) \ apintDisplayCount
	xVisibleBtnPrev = "hidden"
	xVisibleBtnNext = "hidden"
	If apintCurrentPage > 1 Then
		xVisibleBtnPrev = "visible"
	End If
	If aplngRecordCnt > 0 And apintCurrentPage < xMaxPage Then
		xVisibleBtnNext = "visible"
	End If
	
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>
<% If apblnExistDownloadLink Then %>
<span class="forLinkText" onclick="frmDownloadErrorList.submit()">登録済み以外の登録不可商品の一覧をダウンロード</span>
<%'ファイルダウンロード用フォーム%>
<form name="frmDownloadErrorList" action="download.asp" method="post">
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidLogName" value="<% = apstrLogName %>" />
	<input type="hidden" name="hidWorkCreateDate" value="<% = apstrWorkCreateDate %>" />
</form>
<% End If %>
<div id="divPageButtons">
	<table>
	<tr>
		<td width="45px">
			<% If apintSearchMode = P_CON_SEARCH_MODE_NEW Then %>
			<table class="tbl_radius tbl_shadow tbl_border" width="100%"><tr><td class="cell_field cell_field_error" style="height:20px" nowrap>&nbsp;</td></tr></table>
			<% End If %>
		</td>
		<td width="90px">
			<% If apintSearchMode = P_CON_SEARCH_MODE_NEW Then %>
			…登録不可
			<% End If %>
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgHacchuBunruiMeisai_PagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="先頭ページに戻る" title="先頭ページに戻る"
			 onclick="asReDisplay_Meisai(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgHacchuBunruiMeisai_PagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="前ページに戻る" title="前ページに戻る"
			 onclick="asReDisplay_Meisai(this);" />
		</td>
		<td width="140px" class="cell_right">
			<select id="selHacchuBunruiMeisai_Page" class="selNum4" onchange="asReDisplay_Meisai(this);">
			<% If aplngRecordCnt > 0 Then %>
			<%	For xIdx = 1 To xMaxPage %>
				<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, apintCurrentPage) %>><% = xIdx %></option>
			<%	Next %>
			<% Else %>
				<option value="0" selected>0</option>
			<% End If %>
			</select>
			/<% = xMaxPage %>ページ
		</td>
		<td class="cell_left" style="padding-right:5px;" nowrap="nowrap">
			（<% = aplngDataCount %>件）
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgHacchuBunruiMeisai_PageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="次ページに進む" title="次ページに進む"
			 onclick="asReDisplay_Meisai(this);" />
		</td>
		<td width="45px">
			<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgHacchuBunruiMeisai_PageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="最終ページに進む" title="最終ページに進む"
			 onclick="asReDisplay_Meisai(this);" />
		</td>
		<td width="140px" class="cell_right">
			表示件数
			<select id="selDisplayCount_Search" onchange="asReDisplay_Meisai(this);">
			<% For xIdx = 0 To UBound(aparrMaxCount) %>
				<option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintDisplayCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			<% Next %>
			</select>
			件
		</td>
		<td width="220px" class="cell_right">
			<% If apintSearchMode = P_CON_SEARCH_MODE_NEW Then %>
			表示対象
			<select id="selRecordStatus_Search" onchange="asReDisplay_Meisai(this);">
				<% Call csMakeTblList(aparrRecordStatusTbl, aplngRecordStatusCnt, 0, 1, apintRecordStatus) %>
			</select>
			<% End If %>
		</td>
	</tr>
	</table>
</div>
<div id="divSearchResult">
	<table class="tbl_radius tbl_shadow tbl_border">
	<%
	Call asCreateHtml_Meisai_Search_TableHeader()
	If aplngRecordCnt > 0 Then
		xShiiresakiCode = ""
		xShiiresakiName = ""
		For xIdx = 0 To UBound(aparrRecordTbl, 2)
			If apintSortOrder = P_CON_SORT_ORDER_SHIIRESAKI Then
                if apstrKijunDate >= CStr(aparrRecordTbl(IDX_SHIIRESAKI_SWITCH_DAY, xIdx)) Then
                    xShiiresakiCode_Comp = CStr(aparrRecordTbl(IDX_SHIIRESAKI_CODE_NEW, xIdx))
                    xShiiresakiName_Comp = CStr(aparrRecordTbl(IDX_SHIIRESAKI_NAME_NEW, xIdx))
                Else
                    xShiiresakiCode_Comp = CStr(aparrRecordTbl(IDX_SHIIRESAKI_CODE, xIdx))
                    xShiiresakiName_Comp = CStr(aparrRecordTbl(IDX_SHIIRESAKI_NAME, xIdx))
                End If

				If xShiiresakiCode <> xShiiresakiCode_Comp Or xShiiresakiName <> xShiiresakiName_Comp Then
					Call asCreateHtml_Meisai_Search_TableFieldShiiresaki(xIdx)
					xShiiresakiCode = xShiiresakiCode_Comp
					xShiiresakiName = xShiiresakiName_Comp
				End If
			End If
			If apintSearchMode = P_CON_SEARCH_MODE_UPDATE Or _
			   CInt(aparrRecordTbl(IDX_RECORD_STATUS, xIdx)) = P_CON_RECORD_STATUS_REGISTRABLE Or _
			   CInt(aparrRecordTbl(IDX_RECORD_STATUS, xIdx)) = P_CON_RECORD_STATUS_CHOICE_SHIIRE Then
				Call asCreateHtml_Meisai_Search_TableField(xIdx)
			Else
				Call asCreateHtml_Meisai_Search_TableFieldError(xIdx)
			End If
		Next
	End If
	%>
	</table>
</div>
<input type="hidden" id="hidSearchMode"     value="<% = apintSearchMode %>" />
<input type="hidden" id="hidChokuKuraKubun" value="<% = apintChokuKuraKubun %>" />
<input type="hidden" id="hidDisplayCount"   value="<% = apintDisplayCount %>" />
<input type="hidden" id="hidSortOrder"      value="<% = apintSortOrder %>" />
<input type="hidden" id="hidRecordStatus"   value="<% = apintRecordStatus %>" />
<input type="hidden" id="hidWorkCreateDate" value="<% = apstrWorkCreateDate %>" />
<input type="hidden" id="hidCurrentPage"    value="<% = apintCurrentPage %>" />
<input type="hidden" id="hidMaxPage"        value="<% = xMaxPage %>" />
<input type="hidden" id="hidRequireConfirm" value="<% = (apintSearchMode = P_CON_SEARCH_MODE_NEW) %>" />
<input type="hidden" id="hidShowCmdUpdate"  value="<% = apblnShowCmdUpdate %>" />
<%
End Sub

Sub asCreateHtml_Meisai_Search_TableHeader()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_TableHeader()
'*  機能概要    : 検索処理結果のテーブルヘッダHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
%>
<colgroup>
	<col width="80px"><%'食材コード%>
	<col width="*"><%'食材名%>
	<col width="*"><%'食材ｶﾅ名%>
	<col width="*"><%'規格%>
	<col width="40px"><%'入数%>
	<% If apintSortOrder <> P_CON_SORT_ORDER_SHIIRESAKI Then %>
	<col width="*"><%'旧仕入先%>
	<col width="*"><%'新仕入先%>
	<col width="*"><%'新仕入先開始日%>
	<% End If %>
	<col width="*"><%'大分類%>
	<col width="*"><%'中分類%>
	<col width="*"><%'小分類%>
	<col width="70px"><%'直倉区分%>
	<col width="*"><%'検索用キーワード%>
	<col width="*"><%'発注入力時表示備考%>
	<col width="100px"><%'取扱終了日%>
</colgroup>
<tr>
	<td class="sub_cell_header cell_center" nowrap>食材コード</td>
	<td class="sub_cell_header cell_center" nowrap>食材名</td>
	<td class="sub_cell_header cell_center" nowrap>食材ｶﾅ名</td>
	<td class="sub_cell_header cell_center" nowrap>規格</td>
	<td class="sub_cell_header cell_center" nowrap>入数</td>
	<% If apintSortOrder <> P_CON_SORT_ORDER_SHIIRESAKI Then %>
	<td class="sub_cell_header cell_center" nowrap>旧仕入先</td>
	<td class="sub_cell_header cell_center" nowrap>新仕入先</td>
	<td class="sub_cell_header cell_center" nowrap>新仕入先開始日</td>
	<% End If %>
	<td class="sub_cell_header cell_center" nowrap>大分類</td>
	<td class="sub_cell_header cell_center" nowrap>中分類</td>
	<td class="sub_cell_header cell_center" nowrap>小分類</td>
	<td class="sub_cell_header cell_center" nowrap>直倉区分</td>
	<td class="sub_cell_header cell_center" nowrap>検索用キーワード</td>
	<td class="sub_cell_header cell_center" nowrap>発注入力時表示備考</td>
	<td class="sub_cell_header cell_center" nowrap>取扱終了日</td>
</tr>
<%
End Sub

Sub asCreateHtml_Meisai_Search_TableField(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_TableField()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	Const IDX_RECORD_STATUS		        = 0
	Const IDX_SHIIRESAKICD		        = 1
	Const IDX_SHOKUZAI_CODE		        = 2
	Const IDX_SHOKUZAI_NAME		        = 3
	Const IDX_SHOKUZAI_KANANAME	        = 4
	Const IDX_KIKAKU			        = 5
	Const IDX_IRISU				        = 6
	Const IDX_DAIBUNRUI_NAME	        = 8
	Const IDX_CHUBUNRUI_NAME	        = 10
	Const IDX_SHOBUNRUI_NAME	        = 12
	Const IDX_SHIIRESAKI_CODE	        = 13
	Const IDX_SHIIRESAKI_CODE_NEW       = 14
	Const IDX_SHIIRESAKI_SWITCH_DAY     = 15
	Const IDX_SHIIRESAKI_NAME	        = 17
	Const IDX_CHOKU_KURA_KUBUN	        = 18
	Const IDX_KEYWORD			        = 19
	Const IDX_BIKOU				        = 20
	Const IDX_DISCON_DATE		        = 21
	Const IDX_SHIIRESAKI_NAME_NEW	    = 24
	Const IDX_SHIIRESAKI_DISP_CODE	    = 16
	Const IDX_SHIIRESAKI_DISP_CODE_NEW  = 23

	Dim xRecordStatus
	Dim xShiiresakiCode
	Dim xShiiresakiCode_New
	Dim xClass
	Dim xIdx
    Dim xDisp_Gray_New_Flg
    Dim xDisp_Gray_Flg
	xRecordStatus = CInt(aparrRecordTbl(IDX_RECORD_STATUS, vIdx))
	xShiiresakiCode = cfTryCStr(aparrRecordTbl(IDX_SHIIRESAKI_CODE, vIdx))
	xShiiresakiCode_New = cfTryCStr(aparrRecordTbl(IDX_SHIIRESAKI_CODE_NEW, vIdx))

    xDisp_Gray_New_Flg = False
    If (aparrRecordTbl(IDX_SHIIRESAKI_SWITCH_DAY, vIdx) = "9999/99/99") Then
        '仕入先が決定されている
        xDisp_Gray_New_Flg = True
    Else
       If (cfNullToDefault(aparrRecordTbl(IDX_SHIIRESAKI_CODE_NEW, vIdx), "") <> "") And (cfNullToDefault(aparrRecordTbl(IDX_SHIIRESAKI_DISP_CODE_NEW, vIdx), "") <> "") Then
            '仕入先が決定されている
            xDisp_Gray_New_Flg = True
        End If
    End If
        xDisp_Gray_Flg = False
    If (cfNullToDefault(aparrRecordTbl(IDX_SHIIRESAKI_CODE, vIdx), "") <> "") And (cfNullToDefault(aparrRecordTbl(IDX_SHIIRESAKI_DISP_CODE, vIdx), "") <> "") Then
        '仕入先が決定されている
        xDisp_Gray_Flg = True
    End If


	If (xRecordStatus = P_CON_RECORD_STATUS_CHOICE_SHIIRE And xDisp_Gray_New_Flg And xDisp_Gray_Flg) Or _
       (xRecordStatus = P_CON_RECORD_STATUS_REGISTRABLE) Then
    	xClass = "cell_field"
	Else
		xClass = "cell_field cell_field_error"
	End If
%>
<tr>
	<td class="<% = xClass %> cell_left" nowrap><% = cfHtmlEncode(aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx)) %></td>
	<td class="<% = xClass %> cell_left" nowrap>
		<span class="forLinkText" onclick="asShowFoodInfoLayer(<% = vIdx %>)"><% = cfHtmlEncode(aparrRecordTbl(IDX_SHOKUZAI_NAME, vIdx)) %></span>
		<input type="hidden" id="hidShokuzaiCode_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" />
	</td>
	<td class="<% = xClass %> cell_left" nowrap><% = cfHtmlEncode(aparrRecordTbl(IDX_SHOKUZAI_KANANAME, vIdx)) %></td>
	<td class="<% = xClass %> cell_left" nowrap><% = cfHtmlEncode(aparrRecordTbl(IDX_KIKAKU, vIdx)) %></td>
	<td class="<% = xClass %> cell_right" nowrap><% = cfHtmlEncode(aparrRecordTbl(IDX_IRISU, vIdx)) %></td>
	<% If apintSortOrder <> P_CON_SORT_ORDER_SHIIRESAKI Then %>
	<td class="<% = xClass %> cell_left" nowrap>
		<% If xRecordStatus = P_CON_RECORD_STATUS_CHOICE_SHIIRE Then %>
		<input type="hidden" class="hidMeisai_Index" value="<% = vIdx %>" />
		<input type="hidden" id="hidShiiresakiCd_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SHIIRESAKICD, vIdx) %>" />
		<input type="hidden" id="hidShokuzaiCd_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %>" />
		<input type="hidden" id="hidShiiresaki_Disp_Code_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SHIIRESAKI_DISP_CODE, vIdx) %>" />
		<input type="hidden" id="hidShiiresaki_Disp_Code_New_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SHIIRESAKI_DISP_CODE_NEW, vIdx) %>" />
        <%
        If (cfNullToDefault(aparrRecordTbl(IDX_SHIIRESAKI_DISP_CODE, vIdx), "") <> "") And _
           (cfNullToDefault(aparrRecordTbl(IDX_SHIIRESAKI_NAME, vIdx), "") = "")  Then
        %>
		<select id="selHacchusakiShiiresaki_<% = vIdx %>" onchange="asChangeHacchusakiShiiresaki(this, document.getElementById('selHacchusakiShiiresaki_New_<% = vIdx %>'))">
			<option value="" <% = cfCompareToSelected(xShiiresakiCode, "") %>></option>
			<%
			For xIdx = 0 To aplngShiiresakiCnt - 1
				If CLng(aparrRecordTbl(IDX_SHIIRESAKICD, vIdx)) = CLng(aparrShiiresakiTbl(0, xIdx)) And CStr(aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx)) = CStr(aparrShiiresakiTbl(1, xIdx)) Then
					Response.Write "<option value=""" & aparrShiiresakiTbl(2, xIdx) & """ " & cfCompareToSelected(xShiiresakiCode, aparrShiiresakiTbl(2, xIdx)) & ">"
					Response.Write aparrShiiresakiTbl(3, xIdx)
					Response.Write "</option>"
				End If
			Next
			%>
		</select>
        <% Else %>
		<% = cfHtmlEncode(aparrRecordTbl(IDX_SHIIRESAKI_NAME, vIdx)) %>
		<input type="hidden" id="selHacchusakiShiiresaki_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SHIIRESAKI_CODE, vIdx) %>" />
        <% End If %>
	    <% Else %>
	    <% = cfHtmlEncode(aparrRecordTbl(IDX_SHIIRESAKI_NAME, vIdx)) %>
	    <% End If %>
	</td>
    <td class="<% = xClass %> cell_left" nowrap>
		<% If xRecordStatus = P_CON_RECORD_STATUS_CHOICE_SHIIRE Then %>
        <%
        If (cfNullToDefault(aparrRecordTbl(IDX_SHIIRESAKI_DISP_CODE_NEW, vIdx), "") <> "") And _
           (cfNullToDefault(aparrRecordTbl(IDX_SHIIRESAKI_NAME_NEW, vIdx), "") = "")  Then
        %>
		<select id="selHacchusakiShiiresaki_New_<% = vIdx %>" onchange="asChangeHacchusakiShiiresaki(this, document.getElementById('selHacchusakiShiiresaki_<% = vIdx %>'))">
			<option value="" <% = cfCompareToSelected(xShiiresakiCode_New, "") %>></option>
			<%
			For xIdx = 0 To aplngShiiresakiCnt_New - 1
				If CLng(aparrRecordTbl(IDX_SHIIRESAKICD, vIdx)) = CLng(aparrShiiresakiTbl_New(0, xIdx)) And CStr(aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx)) = CStr(aparrShiiresakiTbl_New(1, xIdx)) Then
					Response.Write "<option value=""" & aparrShiiresakiTbl_New(2, xIdx) & """ " & cfCompareToSelected(xShiiresakiCode_New, aparrShiiresakiTbl_New(2, xIdx)) & ">"
					Response.Write aparrShiiresakiTbl_New(3, xIdx)
					Response.Write "</option>"
				End If
			Next
			%>
		</select>
        <% Else %>
		<% = cfHtmlEncode(aparrRecordTbl(IDX_SHIIRESAKI_NAME_NEW, vIdx)) %>
		<input type="hidden" id="selHacchusakiShiiresaki_New_<% = vIdx %>" value="<% = aparrRecordTbl(IDX_SHIIRESAKI_CODE_NEW, vIdx) %>" />
        <% End If %>
		<% Else %>
		<% = cfHtmlEncode(aparrRecordTbl(IDX_SHIIRESAKI_NAME_NEW, vIdx)) %>
		<% End If %>
	</td>
    <td class="<% = xClass %> cell_center" nowrap>
		<% = cfIIf(aparrRecordTbl(IDX_SHIIRESAKI_SWITCH_DAY, vIdx) = "9999/99/99", "", cfHtmlEncode(aparrRecordTbl(IDX_SHIIRESAKI_SWITCH_DAY, vIdx))) %>
	</td>
	<% End If %>
	<td class="<% = xClass %> cell_left" nowrap><% = cfHtmlEncode(aparrRecordTbl(IDX_DAIBUNRUI_NAME, vIdx)) %></td>
	<td class="<% = xClass %> cell_left" nowrap><% = cfHtmlEncode(aparrRecordTbl(IDX_CHUBUNRUI_NAME, vIdx)) %></td>
	<td class="<% = xClass %> cell_left" nowrap><% = cfHtmlEncode(aparrRecordTbl(IDX_SHOBUNRUI_NAME, vIdx)) %></td>
	<td class="<% = xClass %> cell_center" nowrap><% = afGetChokuKuraKubunName(aparrRecordTbl(IDX_CHOKU_KURA_KUBUN, vIdx)) %></td>
	<td class="<% = xClass %> cell_left" nowrap><% = cfHtmlEncode(aparrRecordTbl(IDX_KEYWORD, vIdx)) %></td>
	<td class="<% = xClass %> cell_left" nowrap><% = cfHtmlEncode(aparrRecordTbl(IDX_BIKOU, vIdx)) %></td>
	<td class="<% = xClass %> cell_center" nowrap><% = afFormatDisconDate(aparrRecordTbl(IDX_DISCON_DATE, vIdx)) %></td>
</tr>
<%
End Sub

Function afGetChokuKuraKubunName(ByVal vKubun)
	Select Case CInt(vKubun)
	Case P_CON_CHOKU_KURA_KUBUN_CHOKUSOU
		afGetChokuKuraKubunName = "直送"
	Case P_CON_CHOKU_KURA_KUBUN_KURADASHI
		afGetChokuKuraKubunName = "倉出"
	End Select
End Function

Function afFormatDisconDate(ByVal vDate)
	If vDate = "9999/99/99" Then
		afFormatDisconDate = "&nbsp;"
	Else
		afFormatDisconDate = vDate
	End If
End Function

Sub asCreateHtml_Meisai_Search_TableFieldError(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_TableFieldError()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(エラー時)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
Const IDX_RECORD_STATUS		    = 0
Const IDX_SHOKUZAI_CODE		    = 2
Const IDX_SHIIRESAKI_NAME	    = 17
Const IDX_DAIBUNRUI_NAME	    = 8
Const IDX_CHUBUNRUI_NAME	    = 10
Const IDX_SHOBUNRUI_NAME	    = 12
Const IDX_SHIIRESAKI_NAME_NEW	= 24
Dim xColSpan
Dim xArray()
Dim xText
Dim xIdx
	If apintSortOrder = P_CON_SORT_ORDER_SHIIRESAKI Then
		xColSpan = 11
	Else
		xColSpan = 14
	End If
	Select Case CInt(aparrRecordTbl(IDX_RECORD_STATUS, vIdx))
	Case P_CON_RECORD_STATUS_REGISTERED
		xText = "既に食材マスタ登録済みです"
	Case P_CON_RECORD_STATUS_NO_SHOHIN
		xText = "商品情報が存在しないため登録できません"
	Case P_CON_RECORD_STATUS_OTHER_SHIIRE
		xText = "指定された発注先仕入先と異なります"
	Case P_CON_RECORD_STATUS_NO_MASTER
		xIdx = 0
		If IsNull(aparrRecordTbl(IDX_SHIIRESAKI_NAME, vIdx)) Or IsNull(aparrRecordTbl(IDX_SHIIRESAKI_NAME_NEW, vIdx)) Then
			ReDim Preserve xArray(xIdx)
			xArray(xIdx) = "仕入先"
			xIdx = xIdx + 1
		End If
		If IsNull(aparrRecordTbl(IDX_DAIBUNRUI_NAME, vIdx)) Then
			ReDim Preserve xArray(xIdx)
			xArray(xIdx) = "大分類"
			xIdx = xIdx + 1
		End If
		If IsNull(aparrRecordTbl(IDX_CHUBUNRUI_NAME, vIdx)) Then
			ReDim Preserve xArray(xIdx)
			xArray(xIdx) = "中分類"
			xIdx = xIdx + 1
		End If
		If IsNull(aparrRecordTbl(IDX_SHOBUNRUI_NAME, vIdx)) Then
			ReDim Preserve xArray(xIdx)
			xArray(xIdx) = "小分類"
			xIdx = xIdx + 1
		End If
		xText = Join(xArray, "、") & "マスタが存在しないため登録できません"
	End Select
%>
<tr>
	<td class="cell_field cell_field_error cell_left" nowrap><% = aparrRecordTbl(IDX_SHOKUZAI_CODE, vIdx) %></td>
	<td class="cell_field cell_field_error cell_left" nowrap colspan="<% = xColSpan %>"><% = xText %></td>
</tr>
<%
End Sub

Sub asCreateHtml_Meisai_Search_TableFieldShiiresaki(ByVal vIdx)
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_Search_TableFieldShiiresaki()
'*  機能概要    : 検索処理結果のテーブル明細HTMLを出力する(表示順が仕入先コードでのキーブレーク時)
'*  引数        : ByVal vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
Const IDX_SHIIRESAKI_CODE = 16
Const IDX_SHIIRESAKI_NAME = 17
Const IDX_SHIIRESAKI_CODE_NEW   = 23
Const IDX_SHIIRESAKI_SWITCH_DAY = 15
Const IDX_SHIIRESAKI_NAME_NEW	= 24

Dim xText
    If apstrKijunDate >= CStr(aparrRecordTbl(IDX_SHIIRESAKI_SWITCH_DAY, vIdx)) Then
	    xText = aparrRecordTbl(IDX_SHIIRESAKI_CODE_NEW, vIdx) & "：" & aparrRecordTbl(IDX_SHIIRESAKI_NAME_NEW, vIdx)
    Else
	    xText = aparrRecordTbl(IDX_SHIIRESAKI_CODE, vIdx) & "：" & aparrRecordTbl(IDX_SHIIRESAKI_NAME, vIdx)
    End If
%>
<tr>
	<td class="cell_field cell_field_shiiresaki cell_left" nowrap colspan="12"><% = xText %></td>
</tr>
<%
End Sub


Sub asCreateHtml_Meisai_NoData()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai_NoData()
'*  機能概要    : データ無し時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	'メッセージ表示
	Call asCreateHtml_ResultMessage(MSG_INF007)
	
End Sub
%>
