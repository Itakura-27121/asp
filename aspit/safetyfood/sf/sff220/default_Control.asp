<!-- default_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_Control.asp
'*  機能概要    : 見積入力：DBアクセス等の関数群
'*  備考        : 
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 国分グループ外ユーザ対応 by 吉村
'*              : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************

Function afCheckEditable(ByVal vstrEstimateNo, ByRef rValue)
'************************************************************************
'*  関数名      : Function afCheckEditable
'*  機能概要    : 見積ユーザIDによる編集可否判定処理
'*  引数        : ByVal vstrEstimateNo    :見積書番号(IN)
'*              : ByRef rValue            :編集可否(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xValue
	
	afCheckEditable = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [見積ユーザID]"
	xStr = xStr & " FROM [UR_K見積書HF] WITH (NOLOCK)"
	xStr = xStr & " WHERE [仕入先CD] = " & apstrShiiresakiCd
	xStr = xStr & " AND [見積書番号] = '" & vstrEstimateNo & "'"
	xStr = xStr & " AND [削除フラグ] = 0"
	Call asOutputDebugModeSqlLogTxt("afCheckEditable(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, xValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afCheckEditable(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = MSG_ERR044
		apstrDetail = "afCheckEditable(default_Control.asp):NO DATA【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
		rValue = (CStr(Session("SSOLogonID")) = CStr(xValue))
	End Select
	
	afCheckEditable = True
	
End Function

Function afCheckLastEdited(ByRef rLastSessionId, ByRef rLastCreateDate)
'************************************************************************
'*  関数名      : Function afCheckLastEdited
'*  機能概要    : 前回編集データ有無判定処理
'*  引数        : ByRef rLastSessionId    :前回編集セッションID(OUT)
'*              : ByRef rLastCreateDate   :前回編集作成日時(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xListCnt
Dim xListTbl()
	
If True Then
	'前回データに関するいろいろが確定しないので、当面は前回データ無し扱いの固定応答にする
	rLastSessionId = ""
	rLastCreateDate = ""
	afCheckLastEdited = True
	Exit Function
End If
	
	afCheckLastEdited = False
	
	'SQL文
	xStr = "SELECT TOP 1"
	xStr = xStr & " CASE WHEN [編集フラグ] = 1 THEN [SESSIONID] ELSE '' END 前回編集セッションID"
	xStr = xStr & ",CASE WHEN [編集フラグ] = 1 THEN [作成日時] ELSE '' END 前回編集作成日時"
	xStr = xStr & " FROM [WUR_K見積書HF]"
	xStr = xStr & " WHERE [仕入先CD] = " & apstrShiiresakiCd
	xStr = xStr & " AND [見積ユーザID] = '" & apstrSSOLogonID & "'"
	xStr = xStr & " ORDER BY [作成日時] DESC"
	Call asOutputDebugModeSqlLogTxt("afCheckLastEdited(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afCheckLastEdited(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rLastSessionId = ""
		rLastCreateDate = ""
	Case Else
		'SQL_SUCCESS
		rLastSessionId = CStr(xListTbl(0, 0))
		rLastCreateDate = CStr(xListTbl(1, 0))
	End Select
	
	afCheckLastEdited = True
	
End Function

Function afGetKaikeiTaniList(ByVal vstrShiiresakiCd, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetKaikeiTaniList
'*  機能概要    : 会計単位データリストの取得処理
'*  引数        : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 会計単位セレクト抽出条件変更 by 吉村
'************************************************************************
	
	afGetKaikeiTaniList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [会計単位]"
	xStr = xStr & ",[会計単位]+':'+[会計単位名] AS 名称"
	xStr = xStr & " FROM [UM_K会計単位マスタ] WITH (NOLOCK)"
	xStr = xStr & " WHERE [仕入先CD] = " & vstrShiiresakiCd
	If Session("KokubuGroupType") = "1" Then
		xStr = xStr & " AND EXISTS "
		xStr = xStr & "(SELECT * FROM [UM_Kユーザーマスタ]"
		xStr = xStr & " WHERE [UM_Kユーザーマスタ].[会計単位] = [UM_K会計単位マスタ].[会計単位]"
		xStr = xStr & " AND [UM_Kユーザーマスタ].[仕入先CD] = " + Session("wk_ComCd")
		xStr = xStr & " AND [UM_Kユーザーマスタ].[ユーザーID] = '" + Session("SSOLogonID") & "'"
		xStr = xStr & ")"
	Else
		xStr = xStr & " AND [予備エリア１] <> 1"
	End If
	Call asOutputDebugModeSqlLogTxt("afGetKaikeiTaniList(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKaikeiTaniList(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = Replace(MSG_INF005, "{0}", "会計単位")
		apstrDetail = "afGetKaikeiTaniList(default_Control.asp): SQL_DATA_NONE【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKaikeiTaniList = True
	
End Function

Function afGetTokuisakiName(ByVal vstrShiiresakiCd, ByVal vstrTokuisakiCd, ByVal vstrKaikeiTani, ByVal vstrKijunDate, ByRef rValue)
'************************************************************************
'*  関数名      : Function afGetTokuisakiName
'*  機能概要    : 得意先名称の取得処理
'*  引数        : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrTokuisakiCd  :得意先CD(IN)
'*              : ByVal vstrKaikeiTani   :会計単位(IN)
'*              : ByVal vstrKijunDate    :単価基準日（yyyyMMdd）(IN)
'*              : ByRef rValue           :得意先名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	afGetTokuisakiName = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [検索用得意先名漢字名] AS 得意先名称"
	xStr = xStr & " FROM [UM_K得意先マスタ] WITH (NOLOCK)"
	xStr = xStr & " WHERE [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [得意先コード] = '" & vstrTokuisakiCd & "'"
	xStr = xStr & " AND [会計単位] = '" & vstrKaikeiTani & "'"
	Call asOutputDebugModeSqlLogTxt("afGetTokuisakiName(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetTokuisakiName(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = MSG_INF007
		rValue = ""
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetTokuisakiName = True
	
End Function

Function afGetRyohantenName(ByVal vstrShiiresakiCd, ByVal vstrRyohantenCd, ByVal vstrKaikeiTani, ByRef rValue)
'************************************************************************
'*  関数名      : Function afGetRyohantenName
'*  機能概要    : 量販店名称の取得処理
'*  引数        : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrRyohantenCd  :量販店CD(IN)
'*              : ByVal vstrKaikeiTani   :会計単位(IN)
'*              : ByRef rValue           :量販店名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	afGetRyohantenName = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [量販店名称漢字]"
	xStr = xStr & " FROM [UM_K量販店マスタ] WITH (NOLOCK)"
	xStr = xStr & " WHERE [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [量販店コード] = '" & vstrRyohantenCd & "'"
	xStr = xStr & " AND [会計単位] = '" & vstrKaikeiTani & "'"
	Call asOutputDebugModeSqlLogTxt("afGetRyohantenName(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetRyohantenName(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = MSG_INF007
		rValue = ""
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetRyohantenName = True
	
End Function

Function afGetMitsumorisakiDispName(ByVal vstrShiiresakiCd, ByVal vstrMitsumorisaki, ByVal vstrMitsumorisakiCd, ByRef rValue)
'************************************************************************
'*  関数名      : Function afGetMitsumorisakiDispName
'*  機能概要    : 見積先表示名称の取得処理
'*  引数        : ByVal vstrShiiresakiCd    :仕入先CD(IN)
'*              : ByVal vstrMitsumorisaki   :見積先（1:得意先/2:量販店）(IN)
'*              : ByVal vstrMitsumorisakiCd :得意先CD/量販店CD(IN)
'*              : ByRef rValue              :見積先表示名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	afGetMitsumorisakiDispName = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [得意先表示名]"
	xStr = xStr & " FROM [UR_K見積書HF] WITH (NOLOCK)"
	xStr = xStr & " WHERE [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [見積先] = " & vstrMitsumorisaki
	xStr = xStr & " AND [得意先コード] = '" & vstrMitsumorisakiCd & "'"
	xStr = xStr & " AND NOT EXISTS "
	xStr = xStr & "(SELECT * FROM [UR_K見積書HF] AS TMP WITH (NOLOCK)"
	xStr = xStr & " WHERE TMP.[仕入先CD] = [UR_K見積書HF].[仕入先CD]"
	xStr = xStr & " AND TMP.[得意先コード] = [UR_K見積書HF].[得意先コード]"
	xStr = xStr & " AND TMP.[見積書番号] > [UR_K見積書HF].[見積書番号]"
	xStr = xStr & ")"
	Call asOutputDebugModeSqlLogTxt("afGetMitsumorisakiDispName(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetMitsumorisakiDispName(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rValue = ""
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetMitsumorisakiDispName = True
	
End Function

Function afGetMakerName(ByVal vstrShiiresakiCd, ByVal vstrMakerCd, ByRef rValue)
'************************************************************************
'*  関数名      : Function afGetMakerName
'*  機能概要    : メーカー名称の取得処理
'*  引数        : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrMakerCd      :メーカーコード(IN)
'*              : ByRef rValue           :メーカー名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	afGetMakerName = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [メーカー漢字名称]"
	xStr = xStr & " FROM [UM_Kメーカーマスタ] WITH (NOLOCK)"
	xStr = xStr & " WHERE [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [メーカーコード] = '" & vstrMakerCd & "'"
	Call asOutputDebugModeSqlLogTxt("afGetMakerName(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetMakerName(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = MSG_INF007
		rValue = ""
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetMakerName = True
	
End Function

Function afGetShiiresakiName(ByVal vstrShiiresakiCd, ByVal vstrShiiresakiCode, ByVal vstrKaikeiTani, ByVal vstrKijunDate, ByRef rValue)
'************************************************************************
'*  関数名      : Function afGetShiiresakiName
'*  機能概要    : 仕入先名称の取得処理
'*  引数        : ByVal vstrShiiresakiCd  :仕入先CD(IN)
'*              : ByVal vstrShiiresakiCode:仕入先コード(IN)
'*              : ByVal vstrKaikeiTani    :会計単位(IN)
'*              : ByVal vstrKijunDate     :基準日(IN)
'*              : ByRef rValue            :仕入先名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	afGetShiiresakiName = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " (CASE"
	xStr = xStr & " WHEN [新_適用開始日] <= '" & vstrKijunDate & "' THEN [新_社名・屋号漢字]+' '+[新_口座細分名漢字]"
	xStr = xStr & " WHEN ([旧_適用開始日] <= '" & vstrKijunDate & "' AND [新_適用開始日] > '" & vstrKijunDate & "') THEN [旧_社名・屋号漢字]+' '+[旧_口座細分名漢字]"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END) AS 仕入先名称"
	xStr = xStr & " FROM [UM_K仕入先マスタ] WITH (NOLOCK)"
	xStr = xStr & " WHERE [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [仕入先コード] = '" & vstrShiiresakiCode & "'"
	xStr = xStr & " AND [会計単位] = '" & vstrKaikeiTani & "'"
	Call asOutputDebugModeSqlLogTxt("afGetShiiresakiName(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetShiiresakiName(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = MSG_INF007
		rValue = ""
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetShiiresakiName = True
	
End Function

Function afGetTantoDetailData(ByVal vstrShiiresakiCd, ByVal vstrKaikeiTani, ByVal vintMitsumoriSaki, ByVal vstrMitsumoriSakiCd, ByVal vstrTanto, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetTantoDetailData
'*  機能概要    : 担当者選択レイヤー用データリストの取得処理
'*  引数        : ByVal vstrShiiresakiCd    :仕入先CD(IN)
'*              : ByVal vstrKaikeiTani      :会計単位(IN)
'*              : ByVal vintMitsumoriSaki   :見積先(IN)
'*              : ByVal vstrMitsumoriSakiCd :得意先CD/量販店CD(IN)
'*              : ByVal vstrTanto           :得意先担当者/量販店担当者(IN)
'*              : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	afGetTantoDetailData = False
	
	'SQL文
	xStr = "SELECT TOP 10"
	xStr = xStr & " [UR_K見積書HF].[見積書番号]"
	xStr = xStr & ",MAIN.[得意先担当者名]"
	xStr = xStr & ",[UR_K見積書HF].[見積有効期限]"
	xStr = xStr & ",[UR_K見積書HF].[納品場所]"
	xStr = xStr & ",[UR_K見積書HF].[支払条件]"
	xStr = xStr & ",MAIN.最終見積日"
	xStr = xStr & ",MAIN.見積件数"
	xStr = xStr & " FROM "
	xStr = xStr & "(SELECT"
	xStr = xStr & " [得意先担当者名]"
	xStr = xStr & ",MAX([提出日]) AS 最終見積日"
	xStr = xStr & ",COUNT([見積書番号]) AS 見積件数"
	xStr = xStr & " FROM [UR_K見積書HF] WITH (NOLOCK)"
	xStr = xStr & " WHERE [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [会計単位] = '" & vstrKaikeiTani & "'"
	xStr = xStr & " AND [見積先] = " & vintMitsumoriSaki
	xStr = xStr & " AND [得意先コード] = '" & vstrMitsumoriSakiCd & "'"
	If vstrTanto <> "" Then
		xStr = xStr & " AND [得意先担当者名] = '" & vstrTanto & "'"
	End If
	xStr = xStr & " AND [削除フラグ] = 0"
	xStr = xStr & " GROUP BY [得意先担当者名]"
	xStr = xStr & ") AS MAIN"
	xStr = xStr & " LEFT JOIN [UR_K見積書HF] WITH (NOLOCK)"
	xStr = xStr & " ON [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [会計単位] = '" & vstrKaikeiTani & "'"
	xStr = xStr & " AND [見積先] = " & vintMitsumoriSaki
	xStr = xStr & " AND [得意先コード] = '" & vstrMitsumoriSakiCd & "'"
	xStr = xStr & " AND [削除フラグ] = 0"
	xStr = xStr & " AND [UR_K見積書HF].[得意先担当者名] = MAIN.[得意先担当者名]"
	xStr = xStr & " AND NOT EXISTS"
	xStr = xStr & "(SELECT * FROM [UR_K見積書HF] AS TMP WITH (NOLOCK)"
	xStr = xStr & " WHERE TMP.[仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND TMP.[会計単位] = '" & vstrKaikeiTani & "'"
	xStr = xStr & " AND TMP.[見積先] = " & vintMitsumoriSaki
	xStr = xStr & " AND TMP.[得意先コード] = '" & vstrMitsumoriSakiCd & "'"
	xStr = xStr & " AND TMP.[削除フラグ] = 0"
	xStr = xStr & " AND TMP.[得意先担当者名] = [UR_K見積書HF].[得意先担当者名]"
	xStr = xStr & " AND TMP.[見積書番号] > [UR_K見積書HF].[見積書番号]"
	xStr = xStr & ")"
	xStr = xStr & " ORDER BY 最終見積日 DESC,MAIN.[得意先担当者名]"
	Call asOutputDebugModeSqlLogTxt("afGetTantoDetailData(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetTantoDetailData(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetTantoDetailData = True
	
End Function

Function afGetShohinInfoData(ByVal vstrShiiresakiCd, ByVal vstrKaikeiTani, ByVal vstrKKShohinCd, ByVal vstrKijunDate, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetShohinInfoData
'*  機能概要    : 商品情報確認レイヤー用データリストの取得処理
'*  引数        : ByVal vstrShiiresakiCd    :仕入先CD(IN)
'*              : ByVal vstrKaikeiTani      :会計単位(IN)
'*              : ByVal vstrKKShohinCd      :KK商品コード(IN)
'*              : ByVal vstrKijunDate       :基準日(IN)
'*              : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	
	afGetShohinInfoData = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [UM_K商品マスタ基本属性部].[JIコード]"
	xStr = xStr & ",[UM_K商品マスタ基本属性部].[商品名漢字]"
	xStr = xStr & ",[UM_K商品マスタ基本属性部].[規格漢字]"
	xStr = xStr & ",[UM_K商品マスタ基本属性部].[入数]"
	xStr = xStr & ",[UM_K商品マスタ基本属性部].[メーカーコード]"
	xStr = xStr & ",ISNULL([UM_Kメーカーマスタ].[メーカー漢字名称], '') AS メーカー表示名称"
	xStr = xStr & ",(CASE WHEN (ISNULL([UM_K商品マスタ仕入先別属性部].[新_適用開始日],'') <= '" & vstrKijunDate & "')"
	xStr = xStr & " THEN [UM_K商品マスタ仕入先別属性部].[新_仕入先コード]"
	xStr = xStr & " ELSE [UM_K商品マスタ仕入先別属性部].[旧_仕入先コード]"
	xStr = xStr & " END) AS 仕入先コード"
	xStr = xStr & ",(CASE WHEN (ISNULL([UM_K商品マスタ仕入先別属性部].[新_適用開始日],'') <= '" & vstrKijunDate & "')"
	xStr = xStr & " THEN"
		xStr = xStr & " (CASE"
		xStr = xStr & " WHEN 新仕入先.[新_適用開始日] <= '" & vstrKijunDate & "'"
		xStr = xStr & " THEN 新仕入先.[新_社名・屋号漢字]+' '+新仕入先.[新_口座細分名漢字]"
		xStr = xStr & " WHEN (新仕入先.[旧_適用開始日] <= '" & vstrKijunDate & "' AND 新仕入先.[新_適用開始日] > '" & vstrKijunDate & "')"
		xStr = xStr & " THEN 新仕入先.[旧_社名・屋号漢字]+' '+新仕入先.[旧_口座細分名漢字]"
		xStr = xStr & " ELSE ''"
		xStr = xStr & " END)"
	xStr = xStr & " ELSE"
		xStr = xStr & " (CASE"
		xStr = xStr & " WHEN 旧仕入先.[新_適用開始日] <= '" & vstrKijunDate & "'"
		xStr = xStr & " THEN 旧仕入先.[新_社名・屋号漢字]+' '+旧仕入先.[新_口座細分名漢字]"
		xStr = xStr & " WHEN (旧仕入先.[旧_適用開始日] <= '" & vstrKijunDate & "' AND 旧仕入先.[新_適用開始日] > '" & vstrKijunDate & "')"
		xStr = xStr & " THEN 旧仕入先.[旧_社名・屋号漢字]+' '+旧仕入先.[旧_口座細分名漢字]"
		xStr = xStr & " ELSE ''"
		xStr = xStr & " END)"
	xStr = xStr & " END) AS 仕入先表示名称"
	xStr = xStr & ",(CASE WHEN (ISNULL([UM_K商品マスタ仕入先別属性部].[新_適用開始日],'') <= '" & vstrKijunDate & "')"
	xStr = xStr & " THEN [UM_K商品マスタ仕入先別属性部].[新_バラ仕入単価]"
	xStr = xStr & " ELSE [UM_K商品マスタ仕入先別属性部].[旧_バラ仕入単価]"
	xStr = xStr & " END) AS 生販単価"
	xStr = xStr & " FROM [UM_K商品マスタ基本属性部]"
	xStr = xStr & " LEFT JOIN [UM_K商品マスタ仕入先別属性部] WITH (NOLOCK)"
	xStr = xStr & " ON [UM_K商品マスタ仕入先別属性部].[仕入先CD] = [UM_K商品マスタ基本属性部].[仕入先CD]"
	xStr = xStr & " AND [UM_K商品マスタ仕入先別属性部].[JIコード] = [UM_K商品マスタ基本属性部].[JIコード]"
	xStr = xStr & " AND [UM_K商品マスタ仕入先別属性部].[会計単位] = '" & vstrKaikeiTani & "'"
	xStr = xStr & " LEFT JOIN [UM_Kメーカーマスタ] WITH (NOLOCK)"
	xStr = xStr & " ON [UM_Kメーカーマスタ].[仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [UM_Kメーカーマスタ].[メーカーコード] = [UM_K商品マスタ基本属性部].[メーカーコード]"
	xStr = xStr & " LEFT JOIN [UM_K仕入先マスタ] AS 新仕入先 WITH (NOLOCK)"
	xStr = xStr & " ON 新仕入先.[仕入先CD] =  " & vstrShiiresakiCd
	xStr = xStr & " AND  新仕入先.[会計単位] = [UM_K商品マスタ仕入先別属性部].[会計単位]"
	xStr = xStr & " AND 新仕入先.[仕入先コード] = [UM_K商品マスタ仕入先別属性部].[新_仕入先コード]"
	xStr = xStr & " LEFT JOIN [UM_K仕入先マスタ] AS 旧仕入先 WITH (NOLOCK)"
	xStr = xStr & " ON 旧仕入先.[仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND  旧仕入先.[会計単位] = [UM_K商品マスタ仕入先別属性部].[会計単位]"
	xStr = xStr & " AND 旧仕入先.[仕入先コード] = [UM_K商品マスタ仕入先別属性部].[旧_仕入先コード]"
	xStr = xStr & " WHERE [UM_K商品マスタ基本属性部].[仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [UM_K商品マスタ基本属性部].[グループコード] = (SELECT グループコード FROM UM_K会計単位マスタ WHERE 仕入先CD = " & vstrShiiresakiCd & " AND 会計単位 = '" & vstrKaikeiTani & "')"
	xStr = xStr & " AND [UM_K商品マスタ基本属性部].[国分商品コード] = '" & vstrKKShohinCd & "'"
	xStr = xStr & " AND EXISTS"
	xStr = xStr & "(SELECT * FROM [UM_K商品マスタ会計単位別属性部]"
	xStr = xStr & " WHERE [UM_K商品マスタ会計単位別属性部].[仕入先CD] = [UM_K商品マスタ基本属性部].[仕入先CD]"
	xStr = xStr & " AND [UM_K商品マスタ会計単位別属性部].[国分商品コード] = [UM_K商品マスタ基本属性部].[国分商品コード]"
	xStr = xStr & " AND [UM_K商品マスタ会計単位別属性部].[会計単位] = '" & vstrKaikeiTani & "'"
	xStr = xStr & ")"
	Call asOutputDebugModeSqlLogTxt("afGetShohinInfoData(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetShohinInfoData(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetShohinInfoData = True
	
End Function

Function afIsExistsShohinKihon(ByVal vstrShiiresakiCd, ByVal vstrKaikeiTani, ByVal vstrKKShohinCd)
'************************************************************************
'*  関数名      : Function afIsExistsShohinKihon
'*  機能概要    : UM_K商品マスタ基本属性部のKK商品コード存在チェック
'*  引数        : ByVal vstrShiiresakiCd    :仕入先CD(IN)
'*              : ByVal vstrKaikeiTani      :会計単位(IN)
'*              : ByVal vstrKKShohinCd      :KK商品コード(IN)
'*  戻り値      : True:存在する、False:存在しない
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
Dim xValue
	
	afIsExistsShohinKihon = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " CASE WHEN EXISTS"
	xStr = xStr & "(SELECT * FROM [UM_K商品マスタ基本属性部]"
	xStr = xStr & " WHERE [UM_K商品マスタ基本属性部].[仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [UM_K商品マスタ基本属性部].[グループコード] = (SELECT グループコード FROM UM_K会計単位マスタ WHERE 仕入先CD = " & vstrShiiresakiCd & " AND 会計単位 = '" & vstrKaikeiTani & "')"
	xStr = xStr & " AND [UM_K商品マスタ基本属性部].[国分商品コード] = '" & vstrKKShohinCd & "'"
	xStr = xStr & ")"
	xStr = xStr & " THEN 1"
	xStr = xStr & " ELSE 0"
	xStr = xStr & " END AS 存在チェック"
	Call asOutputDebugModeSqlLogTxt("afIsExistsShohinKihon(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, xValue, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afIsExistsShohinKihon(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
		If CInt(xValue) = 1 Then
			afIsExistsShohinKihon = True
		End If
	End Select
	
End Function

Function afGetSankouKakakuData(ByVal vstrShiiresakiCd, ByVal vstrKKShohinCd, ByVal vstrKaikeiTani, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetSankouKakakuData
'*  機能概要    : 参考価格情報確認レイヤー用データリストの取得処理
'*  引数        : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrKKShohinCd   :KK商品コード(IN)
'*              : ByVal vstrKaikeiTani   :会計単位(IN)
'*              : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	afGetSankouKakakuData = False
	
	'SQL文
	xStr = "SELECT TOP 10"
	xStr = xStr & " [UR_K見積書HF].[得意先表示名] AS 得意先"
	xStr = xStr & ",[UR_K見積書MF].[仕入先表示名称] AS 仕入先"
	xStr = xStr & ",[UR_K見積書HF].[提出日] AS 見積日"
	xStr = xStr & ",[UR_K見積書MF].[生販単価]"
	xStr = xStr & ",[UR_K見積書MF].[納価]"
	xStr = xStr & ",[UR_K見積書MF].[売上総利益]"
	xStr = xStr & ",[UR_K見積書MF].[売上総利益率]"
	xStr = xStr & ",[UR_K見積書MF].[限界利益]"
	xStr = xStr & ",[UR_K見積書MF].[限界利益率]"
	xStr = xStr & " FROM [UR_K見積書MF] WITH (NOLOCK)"
	xStr = xStr & " LEFT JOIN [UR_K見積書HF] WITH (NOLOCK)"
	xStr = xStr & " ON [UR_K見積書HF].[仕入先CD] = [UR_K見積書MF].[仕入先CD]"
	xStr = xStr & " AND [UR_K見積書HF].[見積書番号] = [UR_K見積書MF].[見積書番号]"
	xStr = xStr & " WHERE [UR_K見積書MF].[仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [UR_K見積書MF].[国分商品コード] = '" & vstrKKShohinCd & "'"
	xStr = xStr & " AND [UR_K見積書HF].[会計単位] = '" & vstrKaikeiTani & "'"
	xStr = xStr & " AND [UR_K見積書HF].[削除フラグ] = 0"
	xStr = xStr & " AND [UR_K見積書MF].[採用情報] = 1"
	xStr = xStr & " ORDER BY [UR_K見積書MF].[見積書番号] DESC"
	Call asOutputDebugModeSqlLogTxt("afGetSankouKakakuData(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetSankouKakakuData(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetSankouKakakuData = True
	
End Function

'************************************************************************
'*----- ワーク作成の関数
'************************************************************************

Function afInsertWork_ByShohinWork(ByVal vstrWkCreateDate)
'************************************************************************
'*  関数名      : Function afInsertWork_ByShohinWork
'*  機能概要    : 業務用商品検索ワークからのワーク作成ロジック
'*  引数        : ByVal vstrWkCreateDate  :ワーク作成日時(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	afInsertWork_ByShohinWork = False
	
	'UM_Kユーザーマスタを元に、ワークヘッダへInsert
	If Not(afInsertWorkHeader_ByUserInfo(vstrWkCreateDate)) Then
		Exit Function
	End If
	
	'業務用商品検索ワークを元に、ワーク明細へInsert
	If Not(afInsertWorkMeisai_ByShohinWork(vstrWkCreateDate)) Then
		Exit Function
	End If
	
	afInsertWork_ByShohinWork = True
	
End Function

Function afInsertWork_ByEstimateNo(ByVal vstrEstimateNo)
'************************************************************************
'*  関数名      : Function afInsertWork_ByEstimateNo
'*  機能概要    : 見積書番号によるワーク作成ロジック
'*  引数        : ByVal vstrEstimateNo    :見積書番号(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	afInsertWork_ByEstimateNo = False
	
	'見積書番号を元に、ワークヘッダへInsert
	If Not(afInsertWorkHeader_ByEstimateNo(vstrEstimateNo)) Then
		Exit Function
	End If
	
	'見積書番号を元に、ワーク明細へInsert
	If Not(afInsertWorkMeisai_ByEstimateNo(vstrEstimateNo)) Then
		Exit Function
	End If
	
	afInsertWork_ByEstimateNo = True
	
End Function

Function afInsertWorkHeader_ByUserInfo(ByVal vstrWkCreateDate)
'************************************************************************
'*  関数名      : Function afInsertWorkHeader_ByUserInfo
'*  機能概要    : UM_Kユーザーマスタから対象データを抽出し、ワーク(WUR_K見積書HF)にInsert
'*  引数        : ByVal vstrWkCreateDate  :ワーク作成日時(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afInsertWorkHeader_ByUserInfo = False
	
	'念のため事前削除
	If Not(afDeleteWork_ForCreateWork(apstrSessionId, apstrCreateDate)) Then
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [WUR_K見積書HF]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[仕入先CD]"
	xStr = xStr & ",[見積書番号]"
	xStr = xStr & ",[見積ユーザID]"
	xStr = xStr & ",[会計単位]"
	xStr = xStr & ",[見積先]"
	xStr = xStr & ",[見積者住所１]"
	xStr = xStr & ",[見積者住所２]"
	xStr = xStr & ",[見積者名]"
	xStr = xStr & ",[見積者TEL]"
	xStr = xStr & ",[見積者FAX]"
	xStr = xStr & ",[見積者メールアドレス]"
	xStr = xStr & ",[発行区分]"
	xStr = xStr & ",[編集フラグ]"
	xStr = xStr & ")"
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "' AS [SESSIONID]"
	xStr = xStr & ",'" & apstrCreateDate & "' AS [作成日時]"
	xStr = xStr & ",[UM_Kユーザーマスタ].[仕入先CD]"
	xStr = xStr & ",'" & P_CON_NEW & "' AS [見積書番号]"
	xStr = xStr & ",[UM_Kユーザーマスタ].[ユーザーID] AS [見積ユーザID]"
	If vstrWkCreateDate = "" Then
		xStr = xStr & ",[UM_Kユーザーマスタ].[会計単位]"
	Else
		xStr = xStr & ",ISNULL("
		xStr = xStr & "(SELECT"
		xStr = xStr & " MAX([会計単位])"
		xStr = xStr & " FROM [WM_DFS検索条件]"
		xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
		xStr = xStr & " AND [作成日時] = '" & vstrWkCreateDate & "'"
		xStr = xStr & " AND NOT EXISTS (SELECT * FROM [WM_DFS検索条件] AS TMP WHERE TMP.[SESSIONID] = [WM_DFS検索条件].[SESSIONID] AND TMP.[作成日時] = [WM_DFS検索条件].[作成日時] AND TMP.[検索ID] > [WM_DFS検索条件].[検索ID])"
		xStr = xStr & "), [UM_Kユーザーマスタ].[会計単位]"
		xStr = xStr & ") AS 会計単位"
	End If
	xStr = xStr & ",1 AS [見積先]"
	xStr = xStr & ",直近見積HF.[見積者住所１]"
	xStr = xStr & ",直近見積HF.[見積者住所２]"
	xStr = xStr & ",直近見積HF.[見積者名]"
	xStr = xStr & ",直近見積HF.[見積者TEL]"
	xStr = xStr & ",直近見積HF.[見積者FAX]"
	xStr = xStr & ",直近見積HF.[見積者メールアドレス]"
	xStr = xStr & ",0 AS [発行区分]"
	xStr = xStr & ",0 AS [編集フラグ]"
	xStr = xStr & " FROM [UM_Kユーザーマスタ]"
	xStr = xStr & " LEFT JOIN"
	xStr = xStr & "(SELECT TOP 1"
	xStr = xStr & " [仕入先CD]"
	xStr = xStr & ",[見積ユーザID]"
	xStr = xStr & ",[見積書番号]"
	xStr = xStr & ",[見積者住所１]"
	xStr = xStr & ",[見積者住所２]"
	xStr = xStr & ",[見積者名]"
	xStr = xStr & ",[見積者TEL]"
	xStr = xStr & ",[見積者FAX]"
	xStr = xStr & ",[見積者メールアドレス]"
	xStr = xStr & " FROM [UR_K見積書HF]"
	xStr = xStr & " WHERE [仕入先CD] = " & apstrShiiresakiCd
	xStr = xStr & " AND [見積ユーザID] = '" & apstrSSOLogonID & "'"
	xStr = xStr & " AND [削除フラグ] = 0"
	xStr = xStr & " ORDER BY"
	xStr = xStr & " [仕入先CD]"
	xStr = xStr & ",[見積ユーザID]"
	xStr = xStr & ",[見積書番号] DESC"
	xStr = xStr & ") AS 直近見積HF"
	xStr = xStr & "  ON 直近見積HF.[仕入先CD] = [UM_Kユーザーマスタ].[仕入先CD]"
	xStr = xStr & " AND 直近見積HF.[見積ユーザID] = [UM_Kユーザーマスタ].[ユーザーID]"
	xStr = xStr & " WHERE [UM_Kユーザーマスタ].[仕入先CD] = " & apstrShiiresakiCd
	xStr = xStr & " AND [UM_Kユーザーマスタ].[ユーザーID] = '" & apstrSSOLogonID & "'"
	Call asOutputDebugModeSqlLogTxt("afInsertWorkHeader_ByUserInfo(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkHeader_ByUserInfo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	If xRecCnt = 0 Then
		'シングルサインオンしなおして下さい。
		apstrMessage = MSG_ERR045
		apstrDetail = "afInsertWorkHeader_ByUserInfo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertWorkHeader_ByUserInfo = True
	
End Function

Function afInsertWorkHeader_ByEstimateNo(ByVal vstrEstimateNo)
'************************************************************************
'*  関数名      : Function afInsertWorkHeader_ByEstimateNo
'*  機能概要    : UR_K見積書HFから対象データを抽出し、ワーク(WUR_K見積書HF)にInsert
'*  引数        : ByVal vstrEstimateNo    :見積書番号(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afInsertWorkHeader_ByEstimateNo = False
	
	'念のため事前削除
	If Not(afDeleteWork_ForCreateWork(apstrSessionId, apstrCreateDate)) Then
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [WUR_K見積書HF]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[仕入先CD]"
	xStr = xStr & ",[見積書番号]"
	xStr = xStr & ",[見積ユーザID]"
	xStr = xStr & ",[会計単位]"
	xStr = xStr & ",[見積先]"
	xStr = xStr & ",[得意先コード]"
	xStr = xStr & ",[得意先表示名]"
	xStr = xStr & ",[得意先担当者名]"
	xStr = xStr & ",[見積有効期限]"
	xStr = xStr & ",[納品場所]"
	xStr = xStr & ",[支払条件]"
	xStr = xStr & ",[見積者住所１]"
	xStr = xStr & ",[見積者住所２]"
	xStr = xStr & ",[見積者名]"
	xStr = xStr & ",[見積者TEL]"
	xStr = xStr & ",[見積者FAX]"
	xStr = xStr & ",[見積者メールアドレス]"
	xStr = xStr & ",[提出日]"
	xStr = xStr & ",[単価基準日]"
	xStr = xStr & ",[摘要]"
	xStr = xStr & ",[備考]"
	xStr = xStr & ",[発行区分]"
	xStr = xStr & ",[編集フラグ]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "' AS [SESSIONID]"
	xStr = xStr & ",'" & apstrCreateDate & "' AS [作成日時]"
	xStr = xStr & ",[仕入先CD]"
	xStr = xStr & ",[見積書番号]"
	xStr = xStr & ",[見積ユーザID]"
	xStr = xStr & ",[会計単位]"
	xStr = xStr & ",[見積先]"
	xStr = xStr & ",[得意先コード]"
	xStr = xStr & ",[得意先表示名]"
	xStr = xStr & ",[得意先担当者名]"
	xStr = xStr & ",[見積有効期限]"
	xStr = xStr & ",[納品場所]"
	xStr = xStr & ",[支払条件]"
	xStr = xStr & ",[見積者住所１]"
	xStr = xStr & ",[見積者住所２]"
	xStr = xStr & ",[見積者名]"
	xStr = xStr & ",[見積者TEL]"
	xStr = xStr & ",[見積者FAX]"
	xStr = xStr & ",[見積者メールアドレス]"
	xStr = xStr & ",[提出日]"
	xStr = xStr & ",[単価基準日]"
	xStr = xStr & ",[摘要]"
	xStr = xStr & ",[備考]"
	xStr = xStr & ",[発行区分]"
	xStr = xStr & ",0 AS [編集フラグ]"
	xStr = xStr & " FROM [UR_K見積書HF]"
	xStr = xStr & " WHERE [仕入先CD] = " & apstrShiiresakiCd
	xStr = xStr & " AND [見積書番号] = '" & vstrEstimateNo & "'"
	xStr = xStr & " AND [削除フラグ] = 0"
	Call asOutputDebugModeSqlLogTxt("afInsertWorkHeader_ByEstimateNo(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkHeader_ByEstimateNo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertWorkHeader_ByEstimateNo = True
	
End Function

Function afInsertWorkMeisai_ByShohinWork(ByVal vstrWkCreateDate)
'************************************************************************
'*  関数名      : Function afInsertWorkHeader_ByShohinWork
'*  機能概要    : WM_DFS検索結果などから対象データを抽出し、ワーク(WUR_K見積書MF)にInsert
'*  引数        : ByVal vstrWkCreateDate  :ワーク作成日時(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
Dim xDateYYYYMMDD
Dim xRecCnt
	
	afInsertWorkMeisai_ByShohinWork = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	xDateYYYYMMDD = Left(Replace(apstrCreateDate, "/", ""), 8)
	
	'SQL文
	xStr = "INSERT INTO [WUR_K見積書MF]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[仕入先CD]"
	xStr = xStr & ",[見積書番号]"
	xStr = xStr & ",[行番号]"
	xStr = xStr & ",[国分商品コード]"
	xStr = xStr & ",[ＪＡＮコード]"
	xStr = xStr & ",[商品名称]"
	xStr = xStr & ",[規格]"
	xStr = xStr & ",[入数]"
	xStr = xStr & ",[単位]"
	xStr = xStr & ",[温度帯]"
	xStr = xStr & ",[賞味期間]"
	xStr = xStr & ",[賞味期間単位]"
	xStr = xStr & ",[配送ロット数単位]"
	xStr = xStr & ",[PBNBサイン]"
	xStr = xStr & ",[配送形態]"
	xStr = xStr & ",[メーカーコード]"
	xStr = xStr & ",[メーカー表示名称]"
	xStr = xStr & ",[仕入先コード]"
	xStr = xStr & ",[仕入先表示名称]"
	xStr = xStr & ",[生販単価]"
	xStr = xStr & ",[仕入割戻区分]"
	xStr = xStr & ",[売上割戻区分]"
	xStr = xStr & ",[仕入条件１区分]"
	xStr = xStr & ",[約定条件１区分]"
	xStr = xStr & ",[仕入条件２区分]"
	xStr = xStr & ",[約定条件２区分]"
	xStr = xStr & ",[役務収益区分]"
	xStr = xStr & ",[物流費区分]"
	xStr = xStr & ",[返品可否]"
	xStr = xStr & ",[規格書取得有無]"
	xStr = xStr & ",[採用情報]"
	xStr = xStr & ",[表示行番号]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "' AS [SESSIONID]"
	xStr = xStr & ",'" & apstrCreateDate & "' AS [作成日時]"
	xStr = xStr & ",'" & apstrShiiresakiCd & "' AS [仕入先CD]"
	xStr = xStr & ",'" & P_CON_NEW & "' AS [見積書番号]"
	xStr = xStr & ",商品検索結果情報.通番 AS [行番号]"
	xStr = xStr & ",商品検索結果情報.[国分商品コード]"
	xStr = xStr & ",商品検索結果情報.ＪＡＮコード AS [ＪＡＮコード]"
	xStr = xStr & ",商品検索結果情報.商品名称 AS [商品名称]"
	xStr = xStr & ",商品検索結果情報.規格 AS [規格]"
	xStr = xStr & ",商品検索結果情報.入数 AS [入数]"
	xStr = xStr & ",0 AS [単位]"
	xStr = xStr & ",0 AS [温度帯]"
	xStr = xStr & ",CASE WHEN ISNULL(商品検索結果情報.賞味期間, 0) = 0 AND ISNULL(商品検索結果情報.賞味期間単位, 0) = 0 THEN NULL ELSE 商品検索結果情報.賞味期間 END AS [賞味期間]"
	xStr = xStr & ",ISNULL(商品検索結果情報.賞味期間単位, 0) AS [賞味期間単位]"
	xStr = xStr & ",0 AS [配送ロット数単位]"
	xStr = xStr & ",0 AS [PBNBサイン]"
	xStr = xStr & ",0 AS [配送形態]"
	xStr = xStr & ",商品検索結果情報.[メーカーコード]"
	xStr = xStr & ",商品検索結果情報.メーカー表示名称 AS [メーカー表示名称]"
	xStr = xStr & ",商品検索結果情報.仕入先コード AS [仕入先コード]"
	xStr = xStr & ",商品検索結果情報.仕入先表示名称 AS [仕入先表示名称]"
	xStr = xStr & ",商品検索結果情報.生販単価 AS [生販単価]"
	xStr = xStr & ",1 AS [仕入割戻区分]"
	xStr = xStr & ",1 AS [売上割戻区分]"
	xStr = xStr & ",1 AS [仕入条件１区分]"
	xStr = xStr & ",1 AS [約定条件１区分]"
	xStr = xStr & ",1 AS [仕入条件２区分]"
	xStr = xStr & ",1 AS [約定条件２区分]"
	xStr = xStr & ",1 AS [役務収益区分]"
	xStr = xStr & ",1 AS [物流費区分]"
	xStr = xStr & ",0 AS [返品可否]"
	xStr = xStr & ",0 AS [規格書取得有無]"
	xStr = xStr & ",0 AS [採用情報]"
	xStr = xStr & ",商品検索結果情報.通番 AS [表示行番号]"
	xStr = xStr & " FROM"
	xStr = xStr & "(SELECT"
	xStr = xStr & " CASE WHEN EXISTS"
	xStr = xStr & "(SELECT * FROM [UM_K商品マスタ会計単位別属性部]"
	xStr = xStr & " WHERE [UM_K商品マスタ会計単位別属性部].[仕入先CD] = '" & apstrShiiresakiCd & "'"
	xStr = xStr & " AND [UM_K商品マスタ会計単位別属性部].[JIコード] = [UM_K商品マスタ基本属性部].[JIコード]"
	xStr = xStr & " AND EXISTS"
	xStr = xStr & " (SELECT * FROM [WUR_K見積書HF]"
	xStr = xStr & "  WHERE [WUR_K見積書HF].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & "  AND [WUR_K見積書HF].[作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & "  AND [WUR_K見積書HF].[仕入先CD] = '" & apstrShiiresakiCd & "'"
	xStr = xStr & "  AND [WUR_K見積書HF].[見積書番号] = '" & P_CON_NEW & "'"
	xStr = xStr & "  AND [WUR_K見積書HF].[会計単位] = [UM_K商品マスタ会計単位別属性部].[会計単位]"
	xStr = xStr & " )"
	xStr = xStr & ")"
	xStr = xStr & " THEN [UM_K商品マスタ基本属性部].[国分商品コード]"
	xStr = xStr & " ELSE NULL"
	xStr = xStr & " END AS 国分商品コード"
	xStr = xStr & ",CONVERT(VARCHAR(13),"
	xStr = xStr & " (CASE WHEN [UM_K商品マスタ基本属性部].[JIコード] IS NULL"
	xStr = xStr & " THEN [M_DFS商品情報_基本].[共通商品コード]"
	xStr = xStr & " ELSE [UM_K商品マスタ基本属性部].[ＪＡＮコード]"
	xStr = xStr & " END)) AS ＪＡＮコード"
	xStr = xStr & ",CONVERT(VARCHAR(40),"
	xStr = xStr & " (CASE WHEN [UM_K商品マスタ基本属性部].[JIコード] IS NULL"
	xStr = xStr & " THEN [M_DFS商品情報_基本].[ブランド名_漢字] + '　' + [M_DFS商品情報_基本].[商品名_長]"
	xStr = xStr & " ELSE [UM_K商品マスタ基本属性部].[商品名漢字]"
	xStr = xStr & " END)"
	xStr = xStr & ") AS 商品名称"
	xStr = xStr & ",CONVERT(VARCHAR(12),"
	xStr = xStr & " (CASE WHEN [UM_K商品マスタ基本属性部].[JIコード] IS NULL"
	xStr = xStr & " THEN [M_DFS商品情報_基本].[規格_漢字]"
	xStr = xStr & " ELSE [UM_K商品マスタ基本属性部].[規格漢字]"
	xStr = xStr & " END)"
	xStr = xStr & ") AS 規格"
	xStr = xStr & ",(CASE WHEN [UM_K商品マスタ基本属性部].[JIコード] IS NULL"
	xStr = xStr & " THEN [M_DFS商品情報_ITF].[ケース_外装_単品入数]"
	xStr = xStr & " ELSE [UM_K商品マスタ基本属性部].[入数]"
	xStr = xStr & " END) AS 入数"
	xStr = xStr & ",CASE WHEN [UM_K商品マスタ基本属性部].[JIコード] IS NULL"
	xStr = xStr & " THEN [M_DFS商品情報_品質_詳細1].[品質保証期間値]"
	xStr = xStr & " ELSE [UM_K商品マスタ基本属性部].[鮮度管理基準期間]"
	xStr = xStr & " END AS 賞味期間"
	xStr = xStr & ",CASE WHEN [UM_K商品マスタ基本属性部].[JIコード] IS NULL"
	xStr = xStr & " THEN (CASE [M_DFS商品情報_品質_詳細1].[品質保証期間単位コード] WHEN 'YE' THEN 1 WHEN 'MT' THEN 2 WHEN 'DA' THEN 3 END)"
	xStr = xStr & " ELSE (CASE [UM_K商品マスタ基本属性部].[鮮度管理基準区分] WHEN 'Y' THEN 1 WHEN 'M' THEN 2 WHEN 'D' THEN 3 END)"
	xStr = xStr & " END AS 賞味期間単位"
	xStr = xStr & ",[UM_K商品マスタ基本属性部].[メーカーコード]"
	xStr = xStr & ",ISNULL([UM_Kメーカーマスタ].[メーカー漢字名称], '') AS メーカー表示名称"
	xStr = xStr & ",(CASE WHEN (ISNULL([UM_K商品マスタ仕入先別属性部].[新_適用開始日],'') <= '" & xDateYYYYMMDD & "')"
	xStr = xStr & " THEN [UM_K商品マスタ仕入先別属性部].[新_仕入先コード]"
	xStr = xStr & " ELSE [UM_K商品マスタ仕入先別属性部].[旧_仕入先コード]"
	xStr = xStr & " END) AS 仕入先コード"
	xStr = xStr & ",(CASE WHEN (ISNULL([UM_K商品マスタ仕入先別属性部].[新_適用開始日],'') <= '" & xDateYYYYMMDD & "')"
	xStr = xStr & " THEN"
		xStr = xStr & " (CASE"
		xStr = xStr & " WHEN 新仕入先.[新_適用開始日] <= '" & xDateYYYYMMDD & "'"
		xStr = xStr & " THEN 新仕入先.[新_社名・屋号漢字]+' '+新仕入先.[新_口座細分名漢字]"
		xStr = xStr & " WHEN (新仕入先.[旧_適用開始日] <= '" & xDateYYYYMMDD & "' AND 新仕入先.[新_適用開始日] > '" & xDateYYYYMMDD & "')"
		xStr = xStr & " THEN 新仕入先.[旧_社名・屋号漢字]+' '+新仕入先.[旧_口座細分名漢字]"
		xStr = xStr & " ELSE ''"
		xStr = xStr & " END)"
	xStr = xStr & " ELSE"
		xStr = xStr & " (CASE"
		xStr = xStr & " WHEN 旧仕入先.[新_適用開始日] <= '" & xDateYYYYMMDD & "'"
		xStr = xStr & " THEN 旧仕入先.[新_社名・屋号漢字]+' '+旧仕入先.[新_口座細分名漢字]"
		xStr = xStr & " WHEN (旧仕入先.[旧_適用開始日] <= '" & xDateYYYYMMDD & "' AND 旧仕入先.[新_適用開始日] > '" & xDateYYYYMMDD & "')"
		xStr = xStr & " THEN 旧仕入先.[旧_社名・屋号漢字]+' '+旧仕入先.[旧_口座細分名漢字]"
		xStr = xStr & " ELSE ''"
		xStr = xStr & " END)"
	xStr = xStr & " END) AS 仕入先表示名称"
	xStr = xStr & ",(CASE WHEN (ISNULL([UM_K商品マスタ仕入先別属性部].[新_適用開始日],'') <= '" & xDateYYYYMMDD & "')"
	xStr = xStr & " THEN [UM_K商品マスタ仕入先別属性部].[新_バラ仕入単価]"
	xStr = xStr & " ELSE [UM_K商品マスタ仕入先別属性部].[旧_バラ仕入単価]"
	xStr = xStr & " END) AS 生販単価"
	xStr = xStr & ",RANK() OVER (ORDER BY [表示順]) AS 通番"
	xStr = xStr & " FROM [WM_DFS検索結果]"
	xStr = xStr & " LEFT JOIN [UM_Kユーザーマスタ]"
	xStr = xStr & " ON [UM_Kユーザーマスタ].[仕入先CD] = " & apstrShiiresakiCd
	xStr = xStr & " AND [UM_Kユーザーマスタ].[ユーザーID] = '" & apstrSSOLogonID & "'"
	xStr = xStr & " LEFT JOIN [UM_K会計単位マスタ]"
	xStr = xStr & " ON [UM_K会計単位マスタ].[仕入先CD] = " & apstrShiiresakiCd
	xStr = xStr & " AND [UM_K会計単位マスタ].[会計単位] = ISNULL([WM_DFS検索結果].[会計単位],[UM_Kユーザーマスタ].[会計単位])"
	xStr = xStr & " LEFT JOIN [UM_K商品マスタ基本属性部]"
	xStr = xStr & " ON [UM_K商品マスタ基本属性部].[仕入先CD] = " & apstrShiiresakiCd
	xStr = xStr & " AND [UM_K商品マスタ基本属性部].[グループコード] = [UM_K会計単位マスタ].[グループコード]"
	xStr = xStr & " AND [UM_K商品マスタ基本属性部].[JIコード] = [WM_DFS検索結果].[JIコード]"
	xStr = xStr & " LEFT JOIN [UM_K商品マスタ仕入先別属性部]"
	xStr = xStr & " ON [UM_K商品マスタ仕入先別属性部].[仕入先CD] = " & apstrShiiresakiCd
	xStr = xStr & " AND [UM_K商品マスタ仕入先別属性部].[JIコード] = [WM_DFS検索結果].[JIコード]"
	xStr = xStr & " AND [UM_K商品マスタ仕入先別属性部].[会計単位] = [UM_K会計単位マスタ].[会計単位]"
	xStr = xStr & " LEFT JOIN [UM_Kメーカーマスタ]"
	xStr = xStr & " ON [UM_Kメーカーマスタ].[仕入先CD] = " & apstrShiiresakiCd
	xStr = xStr & " AND [UM_Kメーカーマスタ].[メーカーコード] = [UM_K商品マスタ基本属性部].[メーカーコード]"
	xStr = xStr & " LEFT JOIN [UM_K仕入先マスタ] AS 新仕入先"
	xStr = xStr & " ON 新仕入先.[仕入先CD] = " & apstrShiiresakiCd
	xStr = xStr & " AND  新仕入先.[会計単位] = [UM_K商品マスタ仕入先別属性部].[会計単位]"
	xStr = xStr & " AND 新仕入先.[仕入先コード] = [UM_K商品マスタ仕入先別属性部].[新_仕入先コード]"
	xStr = xStr & " LEFT JOIN [UM_K仕入先マスタ] AS 旧仕入先"
	xStr = xStr & " ON 旧仕入先.[仕入先CD] = " & apstrShiiresakiCd
	xStr = xStr & " AND  旧仕入先.[会計単位] = [UM_K商品マスタ仕入先別属性部].[会計単位]"
	xStr = xStr & " AND 旧仕入先.[仕入先コード] = [UM_K商品マスタ仕入先別属性部].[旧_仕入先コード]"
	xStr = xStr & " LEFT JOIN [M_DFS商品情報_基本]"
	xStr = xStr & " ON [M_DFS商品情報_基本].[JIコード] = [WM_DFS検索結果].[JIコード]"
	xStr = xStr & " LEFT JOIN [M_DFS商品情報_ITF]"
	xStr = xStr & " ON [M_DFS商品情報_ITF].[JIコード] = [WM_DFS検索結果].[JIコード]"
	xStr = xStr & " LEFT JOIN [M_DFS商品情報_品質_詳細1]"
	xStr = xStr & " ON [M_DFS商品情報_品質_詳細1].[JIコード] = [WM_DFS検索結果].[JIコード]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrWkCreateDate & "'"
	xStr = xStr & " AND [WM_DFS検索結果].[JIコード] <> ''"
	xStr = xStr & " AND [選択ﾌﾗｸﾞ] = 1"
	xStr = xStr & ") AS 商品検索結果情報"
	Call asOutputDebugModeSqlLogTxt("afInsertWorkMeisai_ByShohinWork(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkMeisai_ByShohinWork(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertWorkMeisai_ByShohinWork = True
	
End Function

Function afInsertWorkMeisai_ByEstimateNo(ByVal vstrEstimateNo)
'************************************************************************
'*  関数名      : Function afInsertWorkMeisai_ByEstimateNo
'*  機能概要    : UR_K見積書MFから対象データを抽出し、ワーク(WUR_K見積書MF)にInsert
'*  引数        : ByVal vstrEstimateNo    :見積書番号(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afInsertWorkMeisai_ByEstimateNo = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [WUR_K見積書MF]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[仕入先CD]"
	xStr = xStr & ",[見積書番号]"
	xStr = xStr & ",[行番号]"
	xStr = xStr & ",[国分商品コード]"
	xStr = xStr & ",[見積先商品コード]"
	xStr = xStr & ",[ＪＡＮコード]"
	xStr = xStr & ",[商品名称]"
	xStr = xStr & ",[規格]"
	xStr = xStr & ",[入数]"
	xStr = xStr & ",[単位]"
	xStr = xStr & ",[温度帯]"
	xStr = xStr & ",[賞味期間]"
	xStr = xStr & ",[賞味期間単位]"
	xStr = xStr & ",[配送ロット数]"
	xStr = xStr & ",[配送ロット数単位]"
	xStr = xStr & ",[PBNBサイン]"
	xStr = xStr & ",[配送形態]"
	xStr = xStr & ",[メーカーコード]"
	xStr = xStr & ",[メーカー表示名称]"
	xStr = xStr & ",[仕入先コード]"
	xStr = xStr & ",[仕入先表示名称]"
	xStr = xStr & ",[生販単価]"
	xStr = xStr & ",[納価]"
	xStr = xStr & ",[仕入割戻区分]"
	xStr = xStr & ",[仕入割戻]"
	xStr = xStr & ",[売上割戻区分]"
	xStr = xStr & ",[売上割戻]"
	xStr = xStr & ",[仕入条件１区分]"
	xStr = xStr & ",[仕入条件１]"
	xStr = xStr & ",[約定条件１区分]"
	xStr = xStr & ",[約定条件１]"
	xStr = xStr & ",[仕入条件２区分]"
	xStr = xStr & ",[仕入条件２]"
	xStr = xStr & ",[約定条件２区分]"
	xStr = xStr & ",[約定条件２]"
	xStr = xStr & ",[役務収益区分]"
	xStr = xStr & ",[役務収益]"
	xStr = xStr & ",[物流費区分]"
	xStr = xStr & ",[物流費]"
	xStr = xStr & ",[備考]"
	xStr = xStr & ",[キーワード]"
	xStr = xStr & ",[初回入庫日]"
	xStr = xStr & ",[初回在庫数]"
	xStr = xStr & ",[在庫先]"
	xStr = xStr & ",[出庫単位]"
	xStr = xStr & ",[返品可否]"
	xStr = xStr & ",[返品可否コメント]"
	xStr = xStr & ",[規格書取得有無]"
	xStr = xStr & ",[規格書取得有無コメント]"
	xStr = xStr & ",[採用情報]"
	xStr = xStr & ",[採用情報コメント]"
	xStr = xStr & ",[採用日付]"
	xStr = xStr & ",[表示行番号]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "' AS [SESSIONID]"
	xStr = xStr & ",'" & apstrCreateDate & "' AS [作成日時]"
	xStr = xStr & ",[仕入先CD]"
	xStr = xStr & ",[見積書番号]"
	xStr = xStr & ",[行番号]"
	xStr = xStr & ",[国分商品コード]"
	xStr = xStr & ",[見積先商品コード]"
	xStr = xStr & ",[ＪＡＮコード]"
	xStr = xStr & ",[商品名称]"
	xStr = xStr & ",[規格]"
	xStr = xStr & ",[入数]"
	xStr = xStr & ",[単位]"
	xStr = xStr & ",[温度帯]"
	xStr = xStr & ",[賞味期間]"
	xStr = xStr & ",[賞味期間単位]"
	xStr = xStr & ",[配送ロット数]"
	xStr = xStr & ",[配送ロット数単位]"
	xStr = xStr & ",[PBNBサイン]"
	xStr = xStr & ",[配送形態]"
	xStr = xStr & ",[メーカーコード]"
	xStr = xStr & ",[メーカー表示名称]"
	xStr = xStr & ",[仕入先コード]"
	xStr = xStr & ",[仕入先表示名称]"
	xStr = xStr & ",[生販単価]"
	xStr = xStr & ",[納価]"
	xStr = xStr & ",[仕入割戻区分]"
	xStr = xStr & ",[仕入割戻]"
	xStr = xStr & ",[売上割戻区分]"
	xStr = xStr & ",[売上割戻]"
	xStr = xStr & ",[仕入条件１区分]"
	xStr = xStr & ",[仕入条件１]"
	xStr = xStr & ",[約定条件１区分]"
	xStr = xStr & ",[約定条件１]"
	xStr = xStr & ",[仕入条件２区分]"
	xStr = xStr & ",[仕入条件２]"
	xStr = xStr & ",[約定条件２区分]"
	xStr = xStr & ",[約定条件２]"
	xStr = xStr & ",[役務収益区分]"
	xStr = xStr & ",[役務収益]"
	xStr = xStr & ",[物流費区分]"
	xStr = xStr & ",[物流費]"
	xStr = xStr & ",[備考]"
	xStr = xStr & ",[キーワード]"
	xStr = xStr & ",[初回入庫日]"
	xStr = xStr & ",[初回在庫数]"
	xStr = xStr & ",[在庫先]"
	xStr = xStr & ",[出庫単位]"
	xStr = xStr & ",[返品可否]"
	xStr = xStr & ",[返品可否コメント]"
	xStr = xStr & ",[規格書取得有無]"
	xStr = xStr & ",[規格書取得有無コメント]"
	xStr = xStr & ",[採用情報]"
	xStr = xStr & ",[採用情報コメント]"
	xStr = xStr & ",[採用日付]"
	xStr = xStr & ",[行番号] AS [表示行番号]"
	xStr = xStr & " FROM [UR_K見積書MF]"
	xStr = xStr & " WHERE [仕入先CD] = " & apstrShiiresakiCd
	xStr = xStr & " AND [見積書番号] = '" & vstrEstimateNo & "'"
	Call asOutputDebugModeSqlLogTxt("afInsertWorkMeisai_ByEstimateNo(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkMeisai_ByEstimateNo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertWorkMeisai_ByEstimateNo = True
	
End Function

Function afUpdateWorkKey_ByWork(ByVal vLastSessionId, ByVal vLastCreateDate, ByVal vstrNewEstimateNo, ByVal vblnIsCopy)
'************************************************************************
'*  関数名      : Function afUpdateWorkKey_ByWork
'*  機能概要    : ワークToワーク更新処理
'*  引数        : ByVal vLastSessionId    :前回編集セッションID(IN)
'*              : ByVal vLastCreateDate   :前回編集作成日時(IN)
'*              : ByVal vstrNewEstimateNo :新見積書番号(IN)
'*              : ByVal vblnIsCopy        :複写フラグ(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateWorkKey_ByWork = False
	
	If Not(vLastSessionId = apstrSessionId And vLastCreateDate = apstrCreateDate) Then
		'念のため事前削除
		If Not(afDeleteWork_ForCreateWork(apstrSessionId, apstrCreateDate)) Then
			Exit Function
		End If
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "UPDATE [WUR_K見積書HF] SET"
	xStr = xStr & " [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & ",[作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & ",[仕入先CD] = " & apstrShiiresakiCd
	xStr = xStr & ",[見積書番号] = '" & vstrNewEstimateNo & "'"
	xStr = xStr & ",[見積ユーザID] = '" & apstrSSOLogonID & "'"
	If vblnIsCopy Then
		xStr = xStr & ",[見積者住所１] = ISNULL(直近見積HF.[見積者住所１], '')"
		xStr = xStr & ",[見積者住所２] = ISNULL(直近見積HF.[見積者住所２], '')"
		xStr = xStr & ",[見積者名] = ISNULL(直近見積HF.[見積者名], '')"
		xStr = xStr & ",[見積者TEL] = ISNULL(直近見積HF.[見積者TEL], '')"
		xStr = xStr & ",[見積者FAX] = ISNULL(直近見積HF.[見積者FAX], '')"
		xStr = xStr & ",[見積者メールアドレス] = ISNULL(直近見積HF.[見積者メールアドレス], '')"
		xStr = xStr & ",[発行区分] = 0"
		xStr = xStr & " FROM [WUR_K見積書HF] AS TMP"
		xStr = xStr & " LEFT JOIN "
		xStr = xStr & "(SELECT TOP 1"
		xStr = xStr & " [仕入先CD]"
		xStr = xStr & ",[見積ユーザID]"
		xStr = xStr & ",[見積書番号]"
		xStr = xStr & ",[見積者住所１]"
		xStr = xStr & ",[見積者住所２]"
		xStr = xStr & ",[見積者名]"
		xStr = xStr & ",[見積者TEL]"
		xStr = xStr & ",[見積者FAX]"
		xStr = xStr & ",[見積者メールアドレス]"
		xStr = xStr & " FROM [UR_K見積書HF]"
		xStr = xStr & " WHERE [仕入先CD] = " & apstrShiiresakiCd
		xStr = xStr & " AND [見積ユーザID] = '" & apstrSSOLogonID & "'"
		xStr = xStr & " AND [削除フラグ] = 0"
		xStr = xStr & " ORDER BY"
		xStr = xStr & " [仕入先CD]"
		xStr = xStr & ",[見積ユーザID]"
		xStr = xStr & ",[見積書番号] DESC"
		xStr = xStr & ") AS 直近見積HF"
		xStr = xStr & " ON 1=1"
		xStr = xStr & " WHERE TMP.[SESSIONID] = [SESSIONID]"
		xStr = xStr & " AND TMP.[作成日時] = [作成日時]"
		xStr = xStr & " AND [SESSIONID] = '" & vLastSessionId & "'"
		xStr = xStr & " AND [作成日時] = '" & vLastCreateDate & "'"
	Else
		xStr = xStr & " WHERE [SESSIONID] = '" & vLastSessionId & "'"
		xStr = xStr & " AND [作成日時] = '" & vLastCreateDate & "'"
	End If
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkKey_ByWork(default_Control.asp)", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkKey_ByWork(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'SQL文
	xStr = "UPDATE [WUR_K見積書MF] SET"
	xStr = xStr & " [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & ",[作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & ",[仕入先CD] = " & apstrShiiresakiCd
	xStr = xStr & ",[見積書番号] = '" & vstrNewEstimateNo & "'"
	If vblnIsCopy Then
		xStr = xStr & ",[採用情報] = 0"
		xStr = xStr & ",[採用情報コメント] = NULL"
		xStr = xStr & ",[採用日付] = NULL"
	End If
	xStr = xStr & " WHERE [SESSIONID] = '" & vLastSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vLastCreateDate & "'"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkKey_ByWork(default_Control.asp)", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkKey_ByWork(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkKey_ByWork = True
	
End Function

Function afDeleteWork_ForCreateWork(ByVal vstrSessionId, ByVal vstrCreateDate)
'************************************************************************
'*  関数名      : Function afDeleteWork_ForCreateWork
'*  機能概要    : ワーク作成のためのワーク削除処理
'*  引数        : ByVal vstrSessionId    :セッションID(IN)
'*              : ByVal vstrCreateDate   :作成日時(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afDeleteWork_ForCreateWork = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [WUR_K見積書HF]"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	Call asOutputDebugModeSqlLogTxt("afDeleteWork_ForCreateWork(default_Control.asp)", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteWork_ForCreateWork(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'SQL文
	xStr = "DELETE FROM [WUR_K見積書MF]"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	Call asOutputDebugModeSqlLogTxt("afDeleteWork_ForCreateWork(default_Control.asp)", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteWork_ForCreateWork(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afDeleteWork_ForCreateWork = True
	
End Function


'************************************************************************
'*----- ワーク作成済み前提の関数
'************************************************************************

Function afUpdateWorkHeaderData(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrShiiresakiCd, ByVal vstrEstimateNo, ByVal vstrUpdateValues(), ByVal vintEditFlg)
'************************************************************************
'*  関数名      : Function afUpdateWorkHeaderData
'*  機能概要    : ワークヘッダデータの更新処理
'*  引数        : ByVal vstrSessionId    :セッションID(IN)
'*              : ByVal vstrCreateDate   :作成日時(IN)
'*              : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByVal vstrUpdateValues :更新項目リスト(IN)
'*              : ByVal vintEditFlg      :編集フラグ(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
Dim xIdx
	
	afUpdateWorkHeaderData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	For xIdx = 1 To 19
		vstrUpdateValues(xIdx) = Replace(Replace(vstrUpdateValues(xIdx), """", ""), "'", "")
	Next
	
	'SQL文
	xStr = "UPDATE [WUR_K見積書HF] SET"
	xStr = xStr & " [会計単位] = "				& "CONVERT(VARCHAR(2), '" & 	vstrUpdateValues(1) & "')"
	xStr = xStr & ",[見積先] = "				&								vstrUpdateValues(2)
	xStr = xStr & ",[得意先コード] = "			& "CONVERT(VARCHAR(8), '" & 	vstrUpdateValues(3) & "')"
	xStr = xStr & ",[得意先表示名] = "			& "CONVERT(VARCHAR(50), '" &	vstrUpdateValues(4) & "')"
	xStr = xStr & ",[得意先担当者名] = "		& "CONVERT(VARCHAR(50), '" &	vstrUpdateValues(5) & "')"
	xStr = xStr & ",[提出日] = "				& "CONVERT(VARCHAR(10), '" &	vstrUpdateValues(6) & "')"
	xStr = xStr & ",[単価基準日] = "			& "CONVERT(VARCHAR(10), '" &	vstrUpdateValues(7) & "')"
	xStr = xStr & ",[見積有効期限] = "			& "CONVERT(VARCHAR(100), '" &	vstrUpdateValues(8) & "')"
	xStr = xStr & ",[納品場所] = "				& "CONVERT(VARCHAR(100), '" &	vstrUpdateValues(9) & "')"
	xStr = xStr & ",[支払条件] = "				& "CONVERT(VARCHAR(100), '" &	vstrUpdateValues(10) & "')"
	xStr = xStr & ",[見積者住所１] = "			& "CONVERT(VARCHAR(100), '" &	vstrUpdateValues(11) & "')"
	xStr = xStr & ",[見積者住所２] = "			& "CONVERT(VARCHAR(100), '" &	vstrUpdateValues(12) & "')"
	xStr = xStr & ",[見積者名] = "				& "CONVERT(VARCHAR(100), '" &	vstrUpdateValues(13) & "')"
	xStr = xStr & ",[見積者TEL] = "				& "CONVERT(VARCHAR(15), '" &	vstrUpdateValues(14) & "')"
	xStr = xStr & ",[見積者FAX] = "				& "CONVERT(VARCHAR(15), '" &	vstrUpdateValues(15) & "')"
	xStr = xStr & ",[見積者メールアドレス] = "	& "CONVERT(VARCHAR(100), '" &	vstrUpdateValues(16) & "')"
	xStr = xStr & ",[摘要] = "					& "CONVERT(VARCHAR(200), '" &	vstrUpdateValues(17) & "')"
	xStr = xStr & ",[備考] = "					& "CONVERT(VARCHAR(100), '" &	vstrUpdateValues(18) & "')"
	xStr = xStr & ",[発行区分] = "				&								vstrUpdateValues(19)
	xStr = xStr & ",[編集フラグ] = "			&								vintEditFlg
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [見積書番号] = '" & vstrEstimateNo & "'"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkHeaderData(default_Control.asp)", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkHeaderData(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkHeaderData = True
	
End Function

Function afGetWorkHeaderData(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrShiiresakiCd, ByVal vstrEstimateNo, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetWorkHeaderData
'*  機能概要    : ヘッダデータリストの取得処理
'*  引数        : ByVal vstrSessionId    :セッションID(IN)
'*              : ByVal vstrCreateDate   :作成日時(IN)
'*              : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	afGetWorkHeaderData = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [見積書番号]"						'0
	xStr = xStr & ",[WUR_K見積書HF].[会計単位]"			'1
	xStr = xStr & ",[見積先]"							'2
	xStr = xStr & ",[WUR_K見積書HF].[得意先コード]"		'3
	xStr = xStr & ",[得意先表示名]"						'4
	xStr = xStr & ",[得意先担当者名]"					'5
	xStr = xStr & ",[提出日]"							'6
	xStr = xStr & ",[単価基準日]"						'7
	xStr = xStr & ",[見積有効期限]"						'8
	xStr = xStr & ",[納品場所]"							'9
	xStr = xStr & ",[支払条件]"							'10
	xStr = xStr & ",[見積者住所１]"						'11
	xStr = xStr & ",[見積者住所２]"						'12
	xStr = xStr & ",[見積者名]"							'13
	xStr = xStr & ",[見積者TEL]"						'14
	xStr = xStr & ",[見積者FAX]"						'15
	xStr = xStr & ",[見積者メールアドレス]"				'16
	xStr = xStr & ",[摘要]"								'17
	xStr = xStr & ",[備考]"								'18
	xStr = xStr & ",[発行区分]"							'19
	xStr = xStr & ",[編集フラグ]"						'20
	xStr = xStr & ",[見積ユーザID]"						'21
	xStr = xStr & ",CASE [見積先]"
	xStr = xStr & " WHEN 1 THEN (CASE WHEN ([UM_K得意先マスタ].[得意先コード] IS NULL) THEN 'false' ELSE 'true' END)"
	xStr = xStr & " WHEN 2 THEN (CASE WHEN ([UM_K量販店マスタ].[量販店コード] IS NULL) THEN 'false' ELSE 'true' END)"
	xStr = xStr & " ELSE 'false'"
	xStr = xStr & " END AS [得意先存在判定]"			'22
	xStr = xStr & ",[UM_K会計単位マスタ].[会計単位名]"	'23
	xStr = xStr & ",CASE [見積先]"
	xStr = xStr & " WHEN 1 THEN [検索用得意先名漢字名]"
	xStr = xStr & " WHEN 2 THEN [量販店名称漢字]"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END AS [得意先名称]"				'24
	xStr = xStr & " FROM [WUR_K見積書HF]"
	xStr = xStr & " LEFT JOIN [UM_K会計単位マスタ]"
	xStr = xStr & " ON [UM_K会計単位マスタ].[仕入先CD] = [WUR_K見積書HF].[仕入先CD]"
	xStr = xStr & " AND [UM_K会計単位マスタ].[会計単位] = [WUR_K見積書HF].[会計単位]"
	xStr = xStr & " LEFT JOIN [UM_K得意先マスタ]"
	xStr = xStr & " ON [UM_K得意先マスタ].[仕入先CD] = [WUR_K見積書HF].[仕入先CD]"
	xStr = xStr & " AND [UM_K得意先マスタ].[得意先コード] = [WUR_K見積書HF].[得意先コード]"
	xStr = xStr & " AND [UM_K得意先マスタ].[会計単位] = [WUR_K見積書HF].[会計単位]"
	xStr = xStr & " LEFT JOIN [UM_K量販店マスタ]"
	xStr = xStr & " ON [UM_K量販店マスタ].[仕入先CD] = [WUR_K見積書HF].[仕入先CD]"
	xStr = xStr & " AND [UM_K量販店マスタ].[量販店コード] = [WUR_K見積書HF].[得意先コード]"
	xStr = xStr & " AND [UM_K量販店マスタ].[会計単位] = [WUR_K見積書HF].[会計単位]"
	xStr = xStr & " WHERE [WUR_K見積書HF].[SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [WUR_K見積書HF].[作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [WUR_K見積書HF].[仕入先CD] = '" & vstrShiiresakiCd & "'"
	xStr = xStr & " AND [WUR_K見積書HF].[見積書番号] = '" & vstrEstimateNo & "'"
	Call asOutputDebugModeSqlLogTxt("afGetWorkHeaderData(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetWorkHeaderData(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetWorkHeaderData = True
	
End Function

Function afGetWorkMeisaiInfoList(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrShiiresakiCd, ByVal vstrEstimateNo, _
								 ByVal vPageHoukou, ByVal vMax, ByRef rRcdNumber, ByRef rRcdCount, ByRef rListTbl(), ByRef rResult)
'************************************************************************
'*  関数名      : Function afGetWorkMeisaiInfoList
'*  機能概要    : 明細リストデータの取得処理
'*  引数        : ByVal vstrSessionId    :セッションID(IN)
'*              : ByVal vstrCreateDate   :作成日時(IN)
'*              : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByVal vPageHoukou      :0:初回,1:次ページ,2:前ページ(IN)
'*              : ByVal vMax             :1ページ最大表示件数(IN)
'*              : ByRef rRcdNumber:検索開始レコード位置(IN/OUT)
'*              : ByRef rRcdCount :検索結果レコード数(OUT)
'*              : ByRef rListTbl  :リストデータ(OUT)
'*              : ByRef rResult   :検索結果(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	afGetWorkMeisaiInfoList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [行番号]"			'0
	xStr = xStr & ",[表示行番号]"		'1
	xStr = xStr & ",[商品名称]"			'2
	xStr = xStr & ",[規格]"				'3
	xStr = xStr & ",[入数]"				'4
	xStr = xStr & ",[納価]"				'5
	xStr = xStr & ",[国分商品コード]"	'6
	xStr = xStr & ",[採用情報]"			'7
	xStr = xStr & " FROM [WUR_K見積書MF]"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [見積書番号] = '" & vstrEstimateNo & "'"
	xStr = xStr & " ORDER BY [表示行番号]"
	Call asOutputDebugModeSqlLogTxt("afGetWorkMeisaiInfoList(default_Control.asp)", xStr)
	
	rResult = cfMkSearchTbl(xStr, vPageHoukou, vMax, rRcdNumber, rRcdCount, rListTbl, False)
	Select Case rResult
	Case SQL_NG,SQL_DATA_DEL
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetWorkMeisaiInfoList(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		'データなし
		'apstrMessage = MSG_INF007
		rRcdNumber = 0
		rRcdCount = 0
		Erase rListTbl
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetWorkMeisaiInfoList = True
	
End Function

Function afGetWorkMeisaiData(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrShiiresakiCd, ByVal vstrEstimateNo, ByVal vintMeisaiKey, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetWorkMeisaiData
'*  機能概要    : 明細データの取得処理
'*  引数        : ByVal vstrSessionId    :セッションID(IN)
'*              : ByVal vstrCreateDate   :作成日時(IN)
'*              : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByVal vintMeisaiKey    :明細行番号(IN)
'*              : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
Dim xCol
	
	afGetWorkMeisaiData = False
	
	If vintMeisaiKey = 0 Then
		rListCnt = 1
		ReDim rListTbl(52, 0)
		For xCol = 0 To 52
			Select Case xCol
			Case 6,7,9,11,12,13,42,44,46
				rListTbl(xCol, 0) = 0
			Case 20,22,24,26,28,30,32,34
				rListTbl(xCol, 0) = 1
			Case 50,51,52
				rListTbl(xCol, 0) = "false"
			Case Else
				rListTbl(xCol, 0) = ""
			End Select
		Next
		afGetWorkMeisaiData = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [WUR_K見積書MF].[国分商品コード]"	'0
	xStr = xStr & ",[見積先商品コード]"					'1
	xStr = xStr & ",[WUR_K見積書MF].[ＪＡＮコード]"		'2
	xStr = xStr & ",[商品名称]"							'3
	xStr = xStr & ",[規格]"								'4
	xStr = xStr & ",[WUR_K見積書MF].[入数]"				'5
	xStr = xStr & ",[単位]"								'6
	xStr = xStr & ",[温度帯]"							'7
	xStr = xStr & ",[賞味期間]"							'8
	xStr = xStr & ",[賞味期間単位]"						'9
	xStr = xStr & ",[配送ロット数]"						'10
	xStr = xStr & ",[配送ロット数単位]"					'11
	xStr = xStr & ",[PBNBサイン]"						'12
	xStr = xStr & ",[配送形態]"							'13
	xStr = xStr & ",[WUR_K見積書MF].[メーカーコード]"	'14
	xStr = xStr & ",[メーカー表示名称]"					'15
	xStr = xStr & ",[WUR_K見積書MF].[仕入先コード]"		'16
	xStr = xStr & ",[仕入先表示名称]"					'17
	xStr = xStr & ",[生販単価]"					'18
	xStr = xStr & ",[納価]"						'19
	xStr = xStr & ",[仕入割戻区分]"				'20
	xStr = xStr & ",[仕入割戻]"					'21
	xStr = xStr & ",[売上割戻区分]"				'22
	xStr = xStr & ",[売上割戻]"					'23
	xStr = xStr & ",[仕入条件１区分]"			'24
	xStr = xStr & ",[仕入条件１]"				'25
	xStr = xStr & ",[約定条件１区分]"			'26
	xStr = xStr & ",[約定条件１]"				'27
	xStr = xStr & ",[仕入条件２区分]"			'28
	xStr = xStr & ",[仕入条件２]"				'29
	xStr = xStr & ",[約定条件２区分]"			'30
	xStr = xStr & ",[約定条件２]"				'31
	xStr = xStr & ",[役務収益区分]"				'32
	xStr = xStr & ",[役務収益]"					'33
	xStr = xStr & ",[物流費区分]"				'34
	xStr = xStr & ",[物流費]"					'35
	xStr = xStr & ",[WUR_K見積書MF].[備考]"		'36
	xStr = xStr & ",[キーワード]"				'37
	xStr = xStr & ",[初回入庫日]"				'38
	xStr = xStr & ",[初回在庫数]"				'39
	xStr = xStr & ",[在庫先]"					'40
	xStr = xStr & ",[出庫単位]"					'41
	xStr = xStr & ",[返品可否]"					'42
	xStr = xStr & ",[返品可否コメント]"			'43
	xStr = xStr & ",[規格書取得有無]"			'44
	xStr = xStr & ",[規格書取得有無コメント]"	'45
	xStr = xStr & ",[採用情報]"					'46
	xStr = xStr & ",[採用情報コメント]"			'47
	xStr = xStr & ",[採用日付]"					'48
	xStr = xStr & ",[表示行番号]"				'49
	xStr = xStr & ",CASE WHEN ([UM_K商品マスタ基本属性部].[JIコード] IS NULL) THEN 'false' ELSE 'true'"
	xStr = xStr & " END AS [国分商品存在判定]"	'50
	xStr = xStr & ",CASE WHEN ([UM_Kメーカーマスタ].[メーカーコード] IS NULL) THEN 'false' ELSE 'true'"
	xStr = xStr & " END AS [メーカー存在判定]"	'51
	xStr = xStr & ",CASE WHEN ([UM_K仕入先マスタ].[仕入先コード] IS NULL) THEN 'false' ELSE 'true'"
	xStr = xStr & " END AS [仕入先存在判定]"	'52
	xStr = xStr & " FROM [WUR_K見積書MF]"
	xStr = xStr & " LEFT JOIN [WUR_K見積書HF]"
	xStr = xStr & " ON [WUR_K見積書HF].[SESSIONID] = [WUR_K見積書MF].[SESSIONID]"
	xStr = xStr & " AND [WUR_K見積書HF].[作成日時] = [WUR_K見積書MF].[作成日時]"
	xStr = xStr & " AND [WUR_K見積書HF].[仕入先CD] = [WUR_K見積書MF].[仕入先CD]"
	xStr = xStr & " AND [WUR_K見積書HF].[見積書番号] = [WUR_K見積書MF].[見積書番号]"
	xStr = xStr & " LEFT JOIN [UM_K会計単位マスタ]"
	xStr = xStr & " ON [UM_K会計単位マスタ].[仕入先CD] = [WUR_K見積書MF].[仕入先CD]"
	xStr = xStr & " AND [UM_K会計単位マスタ].[会計単位] = [WUR_K見積書HF].[会計単位]"
	xStr = xStr & " LEFT JOIN [UM_K商品マスタ基本属性部]"
	xStr = xStr & " ON [UM_K商品マスタ基本属性部].[仕入先CD] = [WUR_K見積書MF].[仕入先CD]"
	xStr = xStr & " AND [UM_K商品マスタ基本属性部].[グループコード] = [UM_K会計単位マスタ].[グループコード]"
	xStr = xStr & " AND [UM_K商品マスタ基本属性部].[国分商品コード] = [WUR_K見積書MF].[国分商品コード]"
	xStr = xStr & " LEFT JOIN [UM_Kメーカーマスタ]"
	xStr = xStr & " ON [UM_Kメーカーマスタ].[仕入先CD] = [WUR_K見積書MF].[仕入先CD]"
	xStr = xStr & " AND [UM_Kメーカーマスタ].[メーカーコード] = [WUR_K見積書MF].[メーカーコード]"
	xStr = xStr & " LEFT JOIN [UM_K仕入先マスタ]"
	xStr = xStr & " ON [UM_K仕入先マスタ].[仕入先CD] = [WUR_K見積書MF].[仕入先CD]"
	xStr = xStr & " AND [UM_K仕入先マスタ].[仕入先コード] = [WUR_K見積書MF].[仕入先コード]"
	xStr = xStr & " AND [UM_K仕入先マスタ].[会計単位] = [WUR_K見積書HF].[会計単位]"
	xStr = xStr & " WHERE [WUR_K見積書MF].[SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [WUR_K見積書MF].[作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [WUR_K見積書MF].[仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [WUR_K見積書MF].[見積書番号] = '" & vstrEstimateNo & "'"
	xStr = xStr & " AND [WUR_K見積書MF].[行番号] = " & vintMeisaiKey
	Call asOutputDebugModeSqlLogTxt("afGetWorkMeisaiData(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetWorkMeisaiData(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetWorkMeisaiData = True
	
End Function

Function afGetNewMeisaiKey(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrShiiresakiCd, ByVal vstrEstimateNo, ByRef rintMeisaiKey, ByRef rintMeisaiDispNo)
'************************************************************************
'*  関数名      : Function afGetNewMeisaiKey
'*  機能概要    : ワーク明細データの登録用明細行番号の取得処理
'*  引数        : ByVal vstrSessionId    :セッションID(IN)
'*              : ByVal vstrCreateDate   :作成日時(IN)
'*              : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByRef rintMeisaiKey    :明細行番号(OUT)
'*              : ByRef rintMeisaiDispNo :表示行番号(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xListTbl()
Dim xListCnt
	
	afGetNewMeisaiKey = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " ISNULL("
	xStr = xStr & " (SELECT MAX([行番号])"
	xStr = xStr & "  FROM [WUR_K見積書MF]"
	xStr = xStr & "  WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & "  AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & "  AND [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & "  AND [見積書番号] = '" & vstrEstimateNo & "'"
	xStr = xStr & " ), 0"
	xStr = xStr & ") + 1 AS 行番号"
	xStr = xStr & ",ISNULL("
	xStr = xStr & " (SELECT MAX([表示行番号])"
	xStr = xStr & "  FROM [WUR_K見積書MF]"
	xStr = xStr & "  WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & "  AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & "  AND [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & "  AND [見積書番号] = '" & vstrEstimateNo & "'"
	xStr = xStr & " ), 0"
	xStr = xStr & ") + 1 AS 表示行番号"
	Call asOutputDebugModeSqlLogTxt("afGetNewMeisaiKey(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetNewMeisaiKey(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rintMeisaiKey = 1
		rintMeisaiDispNo = 1
	Case Else
		'SQL_SUCCESS
		rintMeisaiKey = CInt(xListTbl(0, 0))
		rintMeisaiDispNo = CInt(xListTbl(1, 0))
	End Select
	
	afGetNewMeisaiKey = True
	
End Function

Function afGetWorkMeisaiKeyByMeisaiDispNo(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrShiiresakiCd, ByVal vstrEstimateNo, ByVal vintMeisaiDispNo, ByRef rintMeisaiKey)
'************************************************************************
'*  関数名      : Function afGetWorkMeisaiKeyByMeisaiDispNo
'*  機能概要    : 表示行番号からの、明細行番号取得処理
'*  引数        : ByVal vstrSessionId    :セッションID(IN)
'*              : ByVal vstrCreateDate   :作成日時(IN)
'*              : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByVal vintMeisaiDispNo :表示行番号(IN)
'*              : ByRef rintMeisaiKey    :明細行番号(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xValue
	
	afGetWorkMeisaiKeyByMeisaiDispNo = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " MAX([行番号]) AS 明細行番号"
	xStr = xStr & " FROM [WUR_K見積書MF]"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [見積書番号] = '" & vstrEstimateNo & "'"
	xStr = xStr & " AND [表示行番号] = " & vintMeisaiDispNo
	Call asOutputDebugModeSqlLogTxt("afGetWorkMeisaiKeyByMeisaiDispNo(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, xValue, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetWorkMeisaiKeyByMeisaiDispNo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
		rintMeisaiKey = CInt(xValue)
	End Select
	
	afGetWorkMeisaiKeyByMeisaiDispNo = True
	
End Function

Function afInsertWorkMeisaiData(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrShiiresakiCd, ByVal vstrEstimateNo, ByVal vintMeisaiKey, ByVal vstrUpdateValues(), ByVal vintMeisaiDispNo)
'************************************************************************
'*  関数名      : Function afInsertWorkMeisaiData
'*  機能概要    : ワーク明細データの登録処理
'*  引数        : ByVal vstrSessionId    :セッションID(IN)
'*              : ByVal vstrCreateDate   :作成日時(IN)
'*              : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByVal vintMeisaiKey    :明細行番号(IN)
'*              : ByVal vstrUpdateValues :更新項目リスト(IN)
'*              : ByVal vintMeisaiDispNo :表示行番号(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 配送ロット数を文字型許可に変更 by 吉村
'************************************************************************
Dim xRecCnt
Dim xIdx
	
	afInsertWorkMeisaiData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	For xIdx = 1 To 48
		vstrUpdateValues(xIdx) = Replace(Replace(vstrUpdateValues(xIdx), """", ""), "'", "")
	Next
	
	'SQL文
	xStr = "INSERT INTO [WUR_K見積書MF]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[仕入先CD]"
	xStr = xStr & ",[見積書番号]"
	xStr = xStr & ",[行番号]"
	xStr = xStr & ",[国分商品コード]"
	xStr = xStr & ",[見積先商品コード]"
	xStr = xStr & ",[ＪＡＮコード]"
	xStr = xStr & ",[商品名称]"
	xStr = xStr & ",[規格]"
	xStr = xStr & ",[入数]"
	xStr = xStr & ",[単位]"
	xStr = xStr & ",[温度帯]"
	xStr = xStr & ",[賞味期間]"
	xStr = xStr & ",[賞味期間単位]"
	xStr = xStr & ",[配送ロット数]"
	xStr = xStr & ",[配送ロット数単位]"
	xStr = xStr & ",[PBNBサイン]"
	xStr = xStr & ",[配送形態]"
	xStr = xStr & ",[メーカーコード]"
	xStr = xStr & ",[メーカー表示名称]"
	xStr = xStr & ",[仕入先コード]"
	xStr = xStr & ",[仕入先表示名称]"
	xStr = xStr & ",[生販単価]"
	xStr = xStr & ",[納価]"
	xStr = xStr & ",[仕入割戻区分]"
	xStr = xStr & ",[仕入割戻]"
	xStr = xStr & ",[売上割戻区分]"
	xStr = xStr & ",[売上割戻]"
	xStr = xStr & ",[仕入条件１区分]"
	xStr = xStr & ",[仕入条件１]"
	xStr = xStr & ",[約定条件１区分]"
	xStr = xStr & ",[約定条件１]"
	xStr = xStr & ",[仕入条件２区分]"
	xStr = xStr & ",[仕入条件２]"
	xStr = xStr & ",[約定条件２区分]"
	xStr = xStr & ",[約定条件２]"
	xStr = xStr & ",[役務収益区分]"
	xStr = xStr & ",[役務収益]"
	xStr = xStr & ",[物流費区分]"
	xStr = xStr & ",[物流費]"
	xStr = xStr & ",[備考]"
	xStr = xStr & ",[キーワード]"
	xStr = xStr & ",[初回入庫日]"
	xStr = xStr & ",[初回在庫数]"
	xStr = xStr & ",[在庫先]"
	xStr = xStr & ",[出庫単位]"
	xStr = xStr & ",[返品可否]"
	xStr = xStr & ",[返品可否コメント]"
	xStr = xStr & ",[規格書取得有無]"
	xStr = xStr & ",[規格書取得有無コメント]"
	xStr = xStr & ",[採用情報]"
	xStr = xStr & ",[採用情報コメント]"
	xStr = xStr & ",[採用日付]"
	xStr = xStr & ",[表示行番号]"
	xStr = xStr & ")"
	xStr = xStr & " VALUES "
	xStr = xStr & "('" & vstrSessionId & "'"		'<SESSIONID, varchar(20),>
	xStr = xStr & ",'" & vstrCreateDate & "'"		'<作成日時, varchar(19),>
	xStr = xStr & ","  & vstrShiiresakiCd			'<仕入先CD, numeric(8,0),>
	xStr = xStr & ",'" & vstrEstimateNo & "'"		'<見積書番号, varchar(11),>
	xStr = xStr & ","  & vintMeisaiKey				'<行番号, numeric(4,0),>
	xStr = xStr & ",'" & vstrUpdateValues(0) & "'"	'<国分商品コード, varchar(7),>
	xStr = xStr & ",'" & vstrUpdateValues(1) & "'"	'<見積先商品コード, varchar(20),>
	xStr = xStr & ",'" & vstrUpdateValues(2) & "'"	'<ＪＡＮコード, varchar(13),>
	xStr = xStr & ",'" & vstrUpdateValues(3) & "'"	'<商品名称, varchar(40),>
	xStr = xStr & ",'" & vstrUpdateValues(4) & "'"	'<規格, varchar(12),>
	xStr = xStr & ","  & vstrUpdateValues(5)		'<入数, numeric(4,0),>
	xStr = xStr & ","  & vstrUpdateValues(6)		'<単位, numeric(1,0),>
	xStr = xStr & ","  & vstrUpdateValues(7)		'<温度帯, numeric(1,0),>
	xStr = xStr & ","  & vstrUpdateValues(8)		'<賞味期間, numeric(4,0),>
	xStr = xStr & ","  & vstrUpdateValues(9)		'<賞味期間単位, numeric(1,0),>
	xStr = xStr & ",'" & vstrUpdateValues(10) & "'"	'<配送ロット数, varchar(30),>
	xStr = xStr & ","  & vstrUpdateValues(11)		'<配送ロット数単位, numeric(1,0),>
	xStr = xStr & ","  & vstrUpdateValues(12)		'<PBNBサイン, numeric(1,0),>
	xStr = xStr & ","  & vstrUpdateValues(13)		'<配送形態, numeric(1,0),>
	xStr = xStr & ",'" & vstrUpdateValues(14) & "'"	'<メーカーコード, varchar(5),>
	xStr = xStr & ",'" & vstrUpdateValues(15) & "'"	'<メーカー表示名称, varchar(50),>
	xStr = xStr & ",'" & vstrUpdateValues(16) & "'"	'<仕入先コード, varchar(8),>
	xStr = xStr & ",'" & vstrUpdateValues(17) & "'"	'<仕入先表示名称, varchar(50),>
	xStr = xStr & ","  & vstrUpdateValues(18)		'<生販単価, numeric(9,2),>
	xStr = xStr & ","  & vstrUpdateValues(19)		'<納価, numeric(9,2),>
	xStr = xStr & ","  & vstrUpdateValues(20)		'<仕入割戻区分, numeric(1,0),>
	xStr = xStr & ","  & vstrUpdateValues(21)		'<仕入割戻, numeric(9,2),>
	xStr = xStr & ","  & vstrUpdateValues(22)		'<売上割戻区分, numeric(1,0),>
	xStr = xStr & ","  & vstrUpdateValues(23)		'<売上割戻, numeric(9,2),>
	xStr = xStr & ","  & vstrUpdateValues(24)		'<仕入条件１区分, numeric(1,0),>
	xStr = xStr & ","  & vstrUpdateValues(25)		'<仕入条件１, numeric(9,2),>
	xStr = xStr & ","  & vstrUpdateValues(26)		'<約定条件１区分, numeric(1,0),>
	xStr = xStr & ","  & vstrUpdateValues(27)		'<約定条件１, numeric(9,2),>
	xStr = xStr & ","  & vstrUpdateValues(28)		'<仕入条件２区分, numeric(1,0),>
	xStr = xStr & ","  & vstrUpdateValues(29)		'<仕入条件２, numeric(9,2),>
	xStr = xStr & ","  & vstrUpdateValues(30)		'<約定条件２区分, numeric(1,0),>
	xStr = xStr & ","  & vstrUpdateValues(31)		'<約定条件２, numeric(9,2),>
	xStr = xStr & ","  & vstrUpdateValues(32)		'<役務収益区分, numeric(1,0),>
	xStr = xStr & ","  & vstrUpdateValues(33)		'<役務収益, numeric(9,2),>
	xStr = xStr & ","  & vstrUpdateValues(34)		'<物流費区分, numeric(1,0),>
	xStr = xStr & ","  & vstrUpdateValues(35)		'<物流費, numeric(9,2),>
	xStr = xStr & ",'" & vstrUpdateValues(36) & "'"	'<備考, varchar(100),>
	xStr = xStr & ",'" & vstrUpdateValues(37) & "'"	'<キーワード, varchar(100),>
	xStr = xStr & ",'" & vstrUpdateValues(38) & "'"	'<初回入庫日, varchar(30),>
	xStr = xStr & ",'" & vstrUpdateValues(39) & "'"	'<初回在庫数, varchar(30),>
	xStr = xStr & ",'" & vstrUpdateValues(40) & "'"	'<在庫先, varchar(50),>
	xStr = xStr & ",'" & vstrUpdateValues(41) & "'"	'<出庫単位, varchar(30),>
	xStr = xStr & ","  & vstrUpdateValues(42)		'<返品可否, numeric(1,0),>
	xStr = xStr & ",'" & vstrUpdateValues(43) & "'"	'<返品可否コメント, varchar(50),>
	xStr = xStr & ","  & vstrUpdateValues(44)		'<規格書取得有無, numeric(1,0),>
	xStr = xStr & ",'" & vstrUpdateValues(45) & "'"	'<規格書取得有無コメント, varchar(50),>
	xStr = xStr & ","  & vstrUpdateValues(46)		'<採用情報, numeric(1,0),>
	xStr = xStr & ",'" & vstrUpdateValues(47) & "'"	'<採用情報コメント, varchar(50),>
	xStr = xStr & ",'" & vstrUpdateValues(48) & "'"	'<採用日付, varchar(10),>
	xStr = xStr & ","  & vintMeisaiDispNo			'<表示行番号, numeric(4,0),>
	xStr = xStr & ")"
	Call asOutputDebugModeSqlLogTxt("afInsertWorkMeisaiData(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkMeisaiData(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertWorkMeisaiData = True
	
End Function

Function afUpdateWorkMeisaiData(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrShiiresakiCd, ByVal vstrEstimateNo, ByVal vintMeisaiKey, ByVal vstrUpdateValues())
'************************************************************************
'*  関数名      : Function afUpdateWorkMeisaiData
'*  機能概要    : ワーク明細データの更新処理
'*  引数        : ByVal vstrSessionId    :セッションID(IN)
'*              : ByVal vstrCreateDate   :作成日時(IN)
'*              : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByVal vintMeisaiKey    :明細行番号(IN)
'*              : ByVal vstrUpdateValues :更新項目リスト(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 配送ロット数を文字型許可に変更 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateWorkMeisaiData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "UPDATE [WUR_K見積書MF] SET"
	xStr = xStr & " [国分商品コード] = '" & 		vstrUpdateValues(0) & "'"
	xStr = xStr & ",[見積先商品コード] = '" & 		vstrUpdateValues(1) & "'"
	xStr = xStr & ",[ＪＡＮコード] = '" & 			vstrUpdateValues(2) & "'"
	xStr = xStr & ",[商品名称] = '" & 				vstrUpdateValues(3) & "'"
	xStr = xStr & ",[規格] = '" & 					vstrUpdateValues(4) & "'"
	xStr = xStr & ",[入数] = " & 					vstrUpdateValues(5)
	xStr = xStr & ",[単位] = " & 					vstrUpdateValues(6)
	xStr = xStr & ",[温度帯] = " & 					vstrUpdateValues(7)
	xStr = xStr & ",[賞味期間] = " & 				vstrUpdateValues(8)
	xStr = xStr & ",[賞味期間単位] = " & 			vstrUpdateValues(9)
	xStr = xStr & ",[配送ロット数] = '" & 			vstrUpdateValues(10) & "'"
	xStr = xStr & ",[配送ロット数単位] = " & 		vstrUpdateValues(11)
	xStr = xStr & ",[PBNBサイン] = " & 				vstrUpdateValues(12)
	xStr = xStr & ",[配送形態] = " & 				vstrUpdateValues(13)
	xStr = xStr & ",[メーカーコード] = '" & 		vstrUpdateValues(14) & "'"
	xStr = xStr & ",[メーカー表示名称] = '" & 		vstrUpdateValues(15) & "'"
	xStr = xStr & ",[仕入先コード] = '" & 			vstrUpdateValues(16) & "'"
	xStr = xStr & ",[仕入先表示名称] = '" & 		vstrUpdateValues(17) & "'"
	xStr = xStr & ",[生販単価] = " & 				vstrUpdateValues(18)
	xStr = xStr & ",[納価] = " & 					vstrUpdateValues(19)
	xStr = xStr & ",[仕入割戻区分] = " & 			vstrUpdateValues(20)
	xStr = xStr & ",[仕入割戻] = " & 				vstrUpdateValues(21)
	xStr = xStr & ",[売上割戻区分] = " & 			vstrUpdateValues(22)
	xStr = xStr & ",[売上割戻] = " & 				vstrUpdateValues(23)
	xStr = xStr & ",[仕入条件１区分] = " & 			vstrUpdateValues(24)
	xStr = xStr & ",[仕入条件１] = " & 				vstrUpdateValues(25)
	xStr = xStr & ",[約定条件１区分] = " & 			vstrUpdateValues(26)
	xStr = xStr & ",[約定条件１] = " & 				vstrUpdateValues(27)
	xStr = xStr & ",[仕入条件２区分] = " & 			vstrUpdateValues(28)
	xStr = xStr & ",[仕入条件２] = " & 				vstrUpdateValues(29)
	xStr = xStr & ",[約定条件２区分] = " & 			vstrUpdateValues(30)
	xStr = xStr & ",[約定条件２] = " & 				vstrUpdateValues(31)
	xStr = xStr & ",[役務収益区分] = " & 			vstrUpdateValues(32)
	xStr = xStr & ",[役務収益] = " & 				vstrUpdateValues(33)
	xStr = xStr & ",[物流費区分] = " & 				vstrUpdateValues(34)
	xStr = xStr & ",[物流費] = " & 					vstrUpdateValues(35)
	xStr = xStr & ",[備考] = '" & 					vstrUpdateValues(36) & "'"
	xStr = xStr & ",[キーワード] = '" & 			vstrUpdateValues(37) & "'"
	xStr = xStr & ",[初回入庫日] = '" & 			vstrUpdateValues(38) & "'"
	xStr = xStr & ",[初回在庫数] = '" & 			vstrUpdateValues(39) & "'"
	xStr = xStr & ",[在庫先] = '" & 				vstrUpdateValues(40) & "'"
	xStr = xStr & ",[出庫単位] = '" & 				vstrUpdateValues(41) & "'"
	xStr = xStr & ",[返品可否] = " & 				vstrUpdateValues(42)
	xStr = xStr & ",[返品可否コメント] = '" & 		vstrUpdateValues(43) & "'"
	xStr = xStr & ",[規格書取得有無] = " & 			vstrUpdateValues(44)
	xStr = xStr & ",[規格書取得有無コメント] = '" & vstrUpdateValues(45) & "'"
	xStr = xStr & ",[採用情報] = " & 				vstrUpdateValues(46)
	xStr = xStr & ",[採用情報コメント] = '" & 		vstrUpdateValues(47) & "'"
	xStr = xStr & ",[採用日付] = '" & 				vstrUpdateValues(48) & "'"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [見積書番号] = '" & vstrEstimateNo & "'"
	xStr = xStr & " AND [行番号] = " & vintMeisaiKey
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkMeisaiData(default_Control.asp)", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkMeisaiData(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkMeisaiData = True
	
End Function

Function afUpdateWorkMeisaiDispNo(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrShiiresakiCd, ByVal vstrEstimateNo, ByVal vintMeisaiKey, ByVal vintMeisaiDispNo)
'************************************************************************
'*  関数名      : Function afUpdateWorkMeisaiDispNo
'*  機能概要    : ワーク明細の表示行番号の更新処理
'*  引数        : ByVal vstrSessionId    :セッションID(IN)
'*              : ByVal vstrCreateDate   :作成日時(IN)
'*              : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByVal vintMeisaiKey    :明細行番号(IN)
'*              : ByVal vintMeisaiDispNo :表示行番号(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateWorkMeisaiDispNo = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "UPDATE [WUR_K見積書MF] SET"
	xStr = xStr & " [表示行番号] = " & vintMeisaiDispNo
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [見積書番号] = '" & vstrEstimateNo & "'"
	xStr = xStr & " AND [行番号] = " & vintMeisaiKey
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkMeisaiDispNo(default_Control.asp)", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkMeisaiDispNo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkMeisaiDispNo = True
	
End Function

Function afUpdateWorkMeisai_SortMeisaiDispNo(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrShiiresakiCd, ByVal vstrEstimateNo)
'************************************************************************
'*  関数名      : Function afUpdateWorkMeisai_SortMeisaiDispNo
'*  機能概要    : ワーク明細の表示行番号ソート更新処理
'*  引数        : ByVal vstrSessionId    :セッションID(IN)
'*              : ByVal vstrCreateDate   :作成日時(IN)
'*              : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateWorkMeisai_SortMeisaiDispNo = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "UPDATE [WUR_K見積書MF] SET"
	xStr = xStr & " [表示行番号] = TMP.項目順"
	xStr = xStr & " FROM"
	xStr = xStr & " ("
	xStr = xStr & "SELECT"
	xStr = xStr & " RANK() OVER (ORDER BY [表示行番号]) 項目順"
	xStr = xStr & ",[SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[仕入先CD]"
	xStr = xStr & ",[見積書番号]"
	xStr = xStr & ",[行番号]"
	xStr = xStr & " FROM [WUR_K見積書MF]"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [見積書番号] = '" & vstrEstimateNo & "'"
	xStr = xStr & ") AS TMP"
	xStr = xStr & " WHERE [WUR_K見積書MF].[SESSIONID] = TMP.[SESSIONID]"
	xStr = xStr & " AND [WUR_K見積書MF].[作成日時] = TMP.[作成日時]"
	xStr = xStr & " AND [WUR_K見積書MF].[仕入先CD] = TMP.[仕入先CD]"
	xStr = xStr & " AND [WUR_K見積書MF].[見積書番号] = TMP.[見積書番号]"
	xStr = xStr & " AND [WUR_K見積書MF].[行番号] = TMP.[行番号]"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkMeisai_SortMeisaiDispNo(default_Control.asp)", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkMeisai_SortMeisaiDispNo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkMeisai_SortMeisaiDispNo = True
	
End Function

Function afDeleteWorkMeisaiData(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrShiiresakiCd, ByVal vstrEstimateNo, ByVal vintMeisaiKey)
'************************************************************************
'*  関数名      : Function afDeleteWorkMeisaiData
'*  機能概要    : ワーク明細データの削除処理
'*  引数        : ByVal vstrSessionId    :セッションID(IN)
'*              : ByVal vstrCreateDate   :作成日時(IN)
'*              : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByVal vintMeisaiKey    :明細行番号(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afDeleteWorkMeisaiData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [WUR_K見積書MF]"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [見積書番号] = '" & vstrEstimateNo & "'"
	xStr = xStr & " AND [行番号] = " & vintMeisaiKey
	Call asOutputDebugModeSqlLogTxt("afDeleteWorkMeisaiData(default_Control.asp)", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteWorkMeisaiData(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afDeleteWorkMeisaiData = True
	
End Function

Function afGetExistLimitedPutput(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrShiiresakiCd, ByVal vstrEstimateNo, ByRef rblnExistLimitedPutput)
'************************************************************************
'*  関数名      : Function afGetExistLimitedPutput
'*  機能概要    : 連絡票絞り込み出力有無の取得処理
'*  引数        : ByVal vstrSessionId    :セッションID(IN)
'*              : ByVal vstrCreateDate   :作成日時(IN)
'*              : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByRef rblnExistLimitedPutput:連絡票絞り込み出力有無(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.9.17  No.13_017 国分(商品検索改修) 見積情報更新後リンクを追加（内容変更フラグ追加） by 吉村
'************************************************************************
Dim xListTbl()
Dim xListCnt
	
	afGetExistLimitedPutput = False
	
	'SQL文
	xStr = "SELECT * FROM [WUR_K見積書MF]"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [見積書番号] = '" & vstrEstimateNo & "'"
	xStr = xStr & " AND [採用情報] = 1"
	xStr = xStr & " AND [内容変更フラグ] = 1"
	Call asOutputDebugModeSqlLogTxt("afGetExistLimitedPutput(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetExistLimitedPutput(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rblnExistLimitedPutput = False
	Case Else
		'SQL_SUCCESS
		rblnExistLimitedPutput = True
	End Select
	
	afGetExistLimitedPutput = True
	
End Function


'************************************************************************
'*----- 実テーブル更新用の関数
'************************************************************************

Function afGetNewEstimateNo(ByVal vstrShiiresakiCd, ByRef rstrEstimateNo)
'************************************************************************
'*  関数名      : Function afGetNewEstimateNo
'*  機能概要    : 新見積書番号の取得処理
'*  引数        : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByRef rstrEstimateNo   :新見積書番号(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xPrefix
Dim xValue
	
	afGetNewEstimateNo = False
	
	xPrefix = MID(apstrSysDate, 3, 2) & MID(apstrSysDate, 6, 2) & MID(apstrSysDate, 9, 2)
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " ISNULL("
	xStr = xStr & " (SELECT MAX([見積書番号])"
	xStr = xStr & "  FROM [UR_K見積書HF] WITH (XLOCK)"
	xStr = xStr & "  WHERE [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & "  AND [見積書番号] >= '" & xPrefix & "00000'"
	xStr = xStr & " ), ''"
	xStr = xStr & ") AS 新見積書番号"
	Call asOutputDebugModeSqlLogTxt("afGetNewEstimateNo(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, xValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetNewEstimateNo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rstrEstimateNo = xPrefix & "00001"
	Case Else
		'SQL_SUCCESS
		If CStr(xValue) = "" Then
			rstrEstimateNo = xPrefix & "00001"
		Else
			rstrEstimateNo = xPrefix & RIGHT("0000" & CStr(CLng(MID(xValue, 7, LEN(xValue) - 6)) + 1), 5)
		End If
	End Select
	
	afGetNewEstimateNo = True
	
End Function

Function afUpdateByWorkData(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrShiiresakiCd, ByVal vstrEstimateNo, ByVal vstrNewEstimateNo)
'************************************************************************
'*  関数名      : Function afUpdateByWorkData
'*  機能概要    : 更新処理（ワークTo実テーブル）
'*  引数        : ByVal vstrSessionId    :セッションID(IN)
'*              : ByVal vstrCreateDate   :作成日時(IN)
'*              : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByVal vstrNewEstimateNo:新見積書番号(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 見積情報更新後リンクを追加 by 吉村
'************************************************************************
	
	afUpdateByWorkData = False
	
	If vstrEstimateNo = vstrNewEstimateNo Then
		'内容変更フラグ更新
		If Not(afUpdateWorkMeisaiData_ModifyFlag(vstrSessionId, vstrCreateDate, vstrShiiresakiCd, vstrEstimateNo)) Then
			Exit Function
		End If
	End If
	If vstrEstimateNo <> P_CON_NEW Then
		'UR_K見積書HFの削除
		If Not(afDeleteHeader(vstrShiiresakiCd, vstrNewEstimateNo)) Then
			Exit Function
		End If
		'UR_K見積書MFの削除
		If Not(afDeleteMeisai(vstrShiiresakiCd, vstrNewEstimateNo)) Then
			Exit Function
		End If
	End If
	'UR_K見積書HFの登録
	If Not(afInsertHeaderByWorkData(vstrSessionId, vstrCreateDate, vstrShiiresakiCd, vstrEstimateNo, vstrNewEstimateNo)) Then
		Exit Function
	End If
	'UR_K見積書MFの登録
	If Not(afInsertMeisaiByWorkData(vstrSessionId, vstrCreateDate, vstrShiiresakiCd, vstrEstimateNo, vstrNewEstimateNo)) Then
		Exit Function
	End If
	
	afUpdateByWorkData = True
	
End Function

Function afUpdateWorkMeisaiData_ModifyFlag(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrShiiresakiCd, ByVal vstrEstimateNo)
'************************************************************************
'*  関数名      : Function afUpdateWorkMeisaiData_ModifyFlag
'*  機能概要    : ワーク明細データの内容変更フラグ更新処理
'*  引数        : ByVal vstrSessionId    :セッションID(IN)
'*              : ByVal vstrCreateDate   :作成日時(IN)
'*              : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.9.17  No.13_017 国分(商品検索改修) 見積情報更新後リンクを追加（内容変更フラグ追加） by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateWorkMeisaiData_ModifyFlag = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "UPDATE [WUR_K見積書MF] SET"
	xStr = xStr & " [内容変更フラグ] = CASE WHEN EXISTS"
	xStr = xStr & "(SELECT * FROM [UR_K見積書MF]"
	xStr = xStr & " WHERE [UR_K見積書MF].[仕入先CD] = [WUR_K見積書MF].[仕入先CD]"
	xStr = xStr & " AND [UR_K見積書MF].[見積書番号] = [WUR_K見積書MF].[見積書番号]"
	xStr = xStr & " AND [UR_K見積書MF].[行番号] = [WUR_K見積書MF].[行番号]"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[国分商品コード],'') = ISNULL([WUR_K見積書MF].[国分商品コード],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[見積先商品コード],'') = ISNULL([WUR_K見積書MF].[見積先商品コード],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[ＪＡＮコード],'') = ISNULL([WUR_K見積書MF].[ＪＡＮコード],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[商品名称],'') = ISNULL([WUR_K見積書MF].[商品名称],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[規格],'') = ISNULL([WUR_K見積書MF].[規格],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[入数],0) = ISNULL([WUR_K見積書MF].[入数],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[単位],0) = ISNULL([WUR_K見積書MF].[単位],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[温度帯],0) = ISNULL([WUR_K見積書MF].[温度帯],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[賞味期間],0) = ISNULL([WUR_K見積書MF].[賞味期間],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[賞味期間単位],0) = ISNULL([WUR_K見積書MF].[賞味期間単位],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[配送ロット数],'') = ISNULL([WUR_K見積書MF].[配送ロット数],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[配送ロット数単位],0) = ISNULL([WUR_K見積書MF].[配送ロット数単位],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[PBNBサイン],0) = ISNULL([WUR_K見積書MF].[PBNBサイン],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[配送形態],0) = ISNULL([WUR_K見積書MF].[配送形態],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[メーカーコード],'') = ISNULL([WUR_K見積書MF].[メーカーコード],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[メーカー表示名称],'') = ISNULL([WUR_K見積書MF].[メーカー表示名称],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[仕入先コード],'') = ISNULL([WUR_K見積書MF].[仕入先コード],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[仕入先表示名称],'') = ISNULL([WUR_K見積書MF].[仕入先表示名称],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[生販単価],0) = ISNULL([WUR_K見積書MF].[生販単価],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[納価],0) = ISNULL([WUR_K見積書MF].[納価],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[仕入割戻区分],0) = ISNULL([WUR_K見積書MF].[仕入割戻区分],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[仕入割戻],0) = ISNULL([WUR_K見積書MF].[仕入割戻],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[売上割戻区分],0) = ISNULL([WUR_K見積書MF].[売上割戻区分],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[売上割戻],0) = ISNULL([WUR_K見積書MF].[売上割戻],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[仕入条件１区分],0) = ISNULL([WUR_K見積書MF].[仕入条件１区分],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[仕入条件１],0) = ISNULL([WUR_K見積書MF].[仕入条件１],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[約定条件１区分],0) = ISNULL([WUR_K見積書MF].[約定条件１区分],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[約定条件１],0) = ISNULL([WUR_K見積書MF].[約定条件１],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[仕入条件２区分],0) = ISNULL([WUR_K見積書MF].[仕入条件２区分],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[仕入条件２],0) = ISNULL([WUR_K見積書MF].[仕入条件２],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[約定条件２区分],0) = ISNULL([WUR_K見積書MF].[約定条件２区分],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[約定条件２],0) = ISNULL([WUR_K見積書MF].[約定条件２],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[役務収益区分],0) = ISNULL([WUR_K見積書MF].[役務収益区分],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[役務収益],0) = ISNULL([WUR_K見積書MF].[役務収益],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[物流費区分],0) = ISNULL([WUR_K見積書MF].[物流費区分],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[物流費],0) = ISNULL([WUR_K見積書MF].[物流費],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[備考],'') = ISNULL([WUR_K見積書MF].[備考],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[キーワード],'') = ISNULL([WUR_K見積書MF].[キーワード],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[初回入庫日],'') = ISNULL([WUR_K見積書MF].[初回入庫日],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[初回在庫数],'') = ISNULL([WUR_K見積書MF].[初回在庫数],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[在庫先],'') = ISNULL([WUR_K見積書MF].[在庫先],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[出庫単位],'') = ISNULL([WUR_K見積書MF].[出庫単位],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[返品可否],0) = ISNULL([WUR_K見積書MF].[返品可否],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[返品可否コメント],'') = ISNULL([WUR_K見積書MF].[返品可否コメント],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[規格書取得有無],0) = ISNULL([WUR_K見積書MF].[規格書取得有無],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[規格書取得有無コメント],'') = ISNULL([WUR_K見積書MF].[規格書取得有無コメント],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[採用情報],0) = ISNULL([WUR_K見積書MF].[採用情報],0)"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[採用情報コメント],'') = ISNULL([WUR_K見積書MF].[採用情報コメント],'')"
	xStr = xStr & " AND ISNULL([UR_K見積書MF].[採用日付],'') = ISNULL([WUR_K見積書MF].[採用日付],'')"
	xStr = xStr & ") THEN 0 ELSE 1 END"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [見積書番号] = '" & vstrEstimateNo & "'"
	Call asOutputDebugModeSqlLogTxt("afUpdateWorkMeisaiData_ModifyFlag(default_Control.asp)", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateWorkMeisaiData_ModifyFlag(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateWorkMeisaiData_ModifyFlag = True
	
End Function

Function afDeleteHeader(ByVal vstrShiiresakiCd, ByVal vstrEstimateNo)
'************************************************************************
'*  関数名      : Function afDeleteHeader
'*  機能概要    : UR_K見積書HFの削除処理
'*  引数        : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afDeleteHeader = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [UR_K見積書HF]"
	xStr = xStr & " WHERE [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [見積書番号] = '" & vstrEstimateNo & "'"
	Call asOutputDebugModeSqlLogTxt("afDeleteHeader(default_Control.asp)", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteHeader(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afDeleteHeader = True
	
End Function

Function afDeleteMeisai(ByVal vstrShiiresakiCd, ByVal vstrEstimateNo)
'************************************************************************
'*  関数名      : Function afDeleteMeisai
'*  機能概要    : UR_K見積書MFの削除処理
'*  引数        : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afDeleteMeisai = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [UR_K見積書MF]"
	xStr = xStr & " WHERE [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [見積書番号] = '" & vstrEstimateNo & "'"
	Call asOutputDebugModeSqlLogTxt("afDeleteMeisai(default_Control.asp)", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afDeleteMeisai(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afDeleteMeisai = True
	
End Function

Function afInsertHeaderByWorkData(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrShiiresakiCd, ByVal vstrEstimateNo, ByVal vstrNewEstimateNo)
'************************************************************************
'*  関数名      : Function afInsertHeaderByWorkData
'*  機能概要    : ワークを基にしたUR_K見積書HFの登録処理
'*  引数        : ByVal vstrSessionId    :セッションID(IN)
'*              : ByVal vstrCreateDate   :作成日時(IN)
'*              : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByVal vstrNewEstimateNo:新見積書番号(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afInsertHeaderByWorkData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [UR_K見積書HF]"
	xStr = xStr & "([仕入先CD]"
	xStr = xStr & ",[見積書番号]"
	xStr = xStr & ",[見積ユーザID]"
	xStr = xStr & ",[会計単位]"
	xStr = xStr & ",[見積先]"
	xStr = xStr & ",[得意先コード]"
	xStr = xStr & ",[得意先表示名]"
	xStr = xStr & ",[得意先担当者名]"
	xStr = xStr & ",[見積有効期限]"
	xStr = xStr & ",[納品場所]"
	xStr = xStr & ",[支払条件]"
	xStr = xStr & ",[見積者住所１]"
	xStr = xStr & ",[見積者住所２]"
	xStr = xStr & ",[見積者名]"
	xStr = xStr & ",[見積者TEL]"
	xStr = xStr & ",[見積者FAX]"
	xStr = xStr & ",[見積者メールアドレス]"
	xStr = xStr & ",[提出日]"
	xStr = xStr & ",[単価基準日]"
	xStr = xStr & ",[摘要]"
	xStr = xStr & ",[備考]"
	xStr = xStr & ",[発行区分]"
	xStr = xStr & ",[削除フラグ]"
	xStr = xStr & ",[ユーザID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " [仕入先CD]"
	xStr = xStr & ",'" & vstrNewEstimateNo & "' AS [見積書番号]"
	xStr = xStr & ",[見積ユーザID]"
	xStr = xStr & ",[会計単位]"
	xStr = xStr & ",[見積先]"
	xStr = xStr & ",[得意先コード]"
	xStr = xStr & ",[得意先表示名]"
	xStr = xStr & ",[得意先担当者名]"
	xStr = xStr & ",[見積有効期限]"
	xStr = xStr & ",[納品場所]"
	xStr = xStr & ",[支払条件]"
	xStr = xStr & ",[見積者住所１]"
	xStr = xStr & ",[見積者住所２]"
	xStr = xStr & ",[見積者名]"
	xStr = xStr & ",[見積者TEL]"
	xStr = xStr & ",[見積者FAX]"
	xStr = xStr & ",[見積者メールアドレス]"
	xStr = xStr & ",[提出日]"
	xStr = xStr & ",[単価基準日]"
	xStr = xStr & ",[摘要]"
	xStr = xStr & ",[備考]"
	xStr = xStr & ",[発行区分]"
	xStr = xStr & ",0 AS [削除フラグ]"
	xStr = xStr & ",'" & apstrLogonUserId & "' AS [ユーザID]"
	xStr = xStr & ",'" & cfSetDatetime() & "' AS [更新日付]"
	xStr = xStr & " FROM [WUR_K見積書HF]"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [仕入先CD] = '" & vstrShiiresakiCd & "'"
	xStr = xStr & " AND [見積書番号] = '" & vstrEstimateNo & "'"
	Call asOutputDebugModeSqlLogTxt("afInsertHeaderByWorkData(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertHeaderByWorkData(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertHeaderByWorkData = True
	
End Function

Function afInsertMeisaiByWorkData(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrShiiresakiCd, ByVal vstrEstimateNo, ByVal vstrNewEstimateNo)
'************************************************************************
'*  関数名      : Function afInsertMeisaiByWorkData
'*  機能概要    : ワークを基にしたUR_K見積書MFの登録処理
'*  引数        : ByVal vstrSessionId    :セッションID(IN)
'*              : ByVal vstrCreateDate   :作成日時(IN)
'*              : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByVal vstrNewEstimateNo:新見積書番号(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 見積情報更新後リンクを追加（内容変更フラグ追加） by 吉村
'************************************************************************
Dim xRecCnt
	
	afInsertMeisaiByWorkData = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [UR_K見積書MF]"
	xStr = xStr & "([仕入先CD]"
	xStr = xStr & ",[見積書番号]"
	xStr = xStr & ",[行番号]"
	xStr = xStr & ",[国分商品コード]"
	xStr = xStr & ",[見積先商品コード]"
	xStr = xStr & ",[ＪＡＮコード]"
	xStr = xStr & ",[商品名称]"
	xStr = xStr & ",[規格]"
	xStr = xStr & ",[入数]"
	xStr = xStr & ",[単位]"
	xStr = xStr & ",[温度帯]"
	xStr = xStr & ",[賞味期間]"
	xStr = xStr & ",[賞味期間単位]"
	xStr = xStr & ",[配送ロット数]"
	xStr = xStr & ",[配送ロット数単位]"
	xStr = xStr & ",[PBNBサイン]"
	xStr = xStr & ",[配送形態]"
	xStr = xStr & ",[メーカーコード]"
	xStr = xStr & ",[メーカー表示名称]"
	xStr = xStr & ",[仕入先コード]"
	xStr = xStr & ",[仕入先表示名称]"
	xStr = xStr & ",[生販単価]"
	xStr = xStr & ",[納価]"
	xStr = xStr & ",[仕入割戻区分]"
	xStr = xStr & ",[仕入割戻]"
	xStr = xStr & ",[売上割戻区分]"
	xStr = xStr & ",[売上割戻]"
	xStr = xStr & ",[仕入条件１区分]"
	xStr = xStr & ",[仕入条件１]"
	xStr = xStr & ",[約定条件１区分]"
	xStr = xStr & ",[約定条件１]"
	xStr = xStr & ",[仕入条件２区分]"
	xStr = xStr & ",[仕入条件２]"
	xStr = xStr & ",[約定条件２区分]"
	xStr = xStr & ",[約定条件２]"
	xStr = xStr & ",[役務収益区分]"
	xStr = xStr & ",[役務収益]"
	xStr = xStr & ",[物流費区分]"
	xStr = xStr & ",[物流費]"
	xStr = xStr & ",[売上総利益]"
	xStr = xStr & ",[売上総利益率]"
	xStr = xStr & ",[限界利益]"
	xStr = xStr & ",[限界利益率]"
	xStr = xStr & ",[備考]"
	xStr = xStr & ",[キーワード]"
	xStr = xStr & ",[初回入庫日]"
	xStr = xStr & ",[初回在庫数]"
	xStr = xStr & ",[在庫先]"
	xStr = xStr & ",[出庫単位]"
	xStr = xStr & ",[返品可否]"
	xStr = xStr & ",[返品可否コメント]"
	xStr = xStr & ",[規格書取得有無]"
	xStr = xStr & ",[規格書取得有無コメント]"
	xStr = xStr & ",[採用情報]"
	xStr = xStr & ",[採用情報コメント]"
	xStr = xStr & ",[採用日付]"
	xStr = xStr & ",[内容変更フラグ]"
	xStr = xStr & ",[ユーザID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " [仕入先CD]"
	xStr = xStr & ",'" & vstrNewEstimateNo & "' AS [見積書番号]"
	xStr = xStr & ",[表示行番号] AS [行番号]"
	xStr = xStr & ",[国分商品コード]"
	xStr = xStr & ",[見積先商品コード]"
	xStr = xStr & ",[ＪＡＮコード]"
	xStr = xStr & ",[商品名称]"
	xStr = xStr & ",[規格]"
	xStr = xStr & ",[入数]"
	xStr = xStr & ",[単位]"
	xStr = xStr & ",[温度帯]"
	xStr = xStr & ",[賞味期間]"
	xStr = xStr & ",[賞味期間単位]"
	xStr = xStr & ",[配送ロット数]"
	xStr = xStr & ",[配送ロット数単位]"
	xStr = xStr & ",[PBNBサイン]"
	xStr = xStr & ",[配送形態]"
	xStr = xStr & ",[メーカーコード]"
	xStr = xStr & ",[メーカー表示名称]"
	xStr = xStr & ",[仕入先コード]"
	xStr = xStr & ",[仕入先表示名称]"
	xStr = xStr & ",[生販単価]"
	xStr = xStr & ",[納価]"
	xStr = xStr & ",[仕入割戻区分]"
	xStr = xStr & ",[仕入割戻]"
	xStr = xStr & ",[売上割戻区分]"
	xStr = xStr & ",[売上割戻]"
	xStr = xStr & ",[仕入条件１区分]"
	xStr = xStr & ",[仕入条件１]"
	xStr = xStr & ",[約定条件１区分]"
	xStr = xStr & ",[約定条件１]"
	xStr = xStr & ",[仕入条件２区分]"
	xStr = xStr & ",[仕入条件２]"
	xStr = xStr & ",[約定条件２区分]"
	xStr = xStr & ",[約定条件２]"
	xStr = xStr & ",[役務収益区分]"
	xStr = xStr & ",[役務収益]"
	xStr = xStr & ",[物流費区分]"
	xStr = xStr & ",[物流費]"
	'売上総利益 ＝（納価 - 売上割戻） - （生販単価 - 仕入割戻 - 仕入条件① - 仕入条件② - 約定条件① - 約定条件②）
	xStr = xStr & ",CASE WHEN ([生販単価] IS NULL OR [納価] IS NULL)"
	xStr = xStr & " THEN NULL"
	xStr = xStr & " ELSE"
	xStr = xStr & " (([納価]"
	xStr = xStr & " - (CASE WHEN [売上割戻区分] = 2 THEN ISNULL([売上割戻], 0) ELSE ISNULL([納価] * [売上割戻] / 100, 0) END))"
	xStr = xStr & " - ([生販単価]"
	xStr = xStr & " - (CASE WHEN [仕入割戻区分] = 2 THEN ISNULL([仕入割戻], 0) ELSE ISNULL([生販単価] * [仕入割戻] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [仕入条件１区分] = 2 THEN ISNULL([仕入条件１], 0) ELSE ISNULL([生販単価] * [仕入条件１] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [仕入条件２区分] = 2 THEN ISNULL([仕入条件２], 0) ELSE ISNULL([生販単価] * [仕入条件２] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [約定条件１区分] = 2 THEN ISNULL([約定条件１], 0) ELSE ISNULL([納価] * [約定条件１] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [約定条件２区分] = 2 THEN ISNULL([約定条件２], 0) ELSE ISNULL([納価] * [約定条件２] / 100, 0) END)))"
	xStr = xStr & " END AS [売上総利益]"
	'売上総利益率 ＝（売上総利益 / 納価） * 100
	xStr = xStr & ",CASE WHEN ([生販単価] IS NULL OR ISNULL([納価], 0) = 0)"
	xStr = xStr & " THEN NULL"
	xStr = xStr & " ELSE"
	xStr = xStr & " (([納価]"
	xStr = xStr & " - (CASE WHEN [売上割戻区分] = 2 THEN ISNULL([売上割戻], 0) ELSE ISNULL([納価] * [売上割戻] / 100, 0) END))"
	xStr = xStr & " - ([生販単価]"
	xStr = xStr & " - (CASE WHEN [仕入割戻区分] = 2 THEN ISNULL([仕入割戻], 0) ELSE ISNULL([生販単価] * [仕入割戻] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [仕入条件１区分] = 2 THEN ISNULL([仕入条件１], 0) ELSE ISNULL([生販単価] * [仕入条件１] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [仕入条件２区分] = 2 THEN ISNULL([仕入条件２], 0) ELSE ISNULL([生販単価] * [仕入条件２] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [約定条件１区分] = 2 THEN ISNULL([約定条件１], 0) ELSE ISNULL([納価] * [約定条件１] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [約定条件２区分] = 2 THEN ISNULL([約定条件２], 0) ELSE ISNULL([納価] * [約定条件２] / 100, 0) END))) / [納価] * 100"
	xStr = xStr & " END AS [売上総利益率]"
	'限界利益 ＝ 売上総利益 + 役務収益 - 物流費
	xStr = xStr & ",CASE WHEN ([生販単価] IS NULL OR [納価] IS NULL)"
	xStr = xStr & " THEN NULL"
	xStr = xStr & " ELSE"
	xStr = xStr & " ((([納価]"
	xStr = xStr & " - (CASE WHEN [売上割戻区分] = 2 THEN ISNULL([売上割戻], 0) ELSE ISNULL([納価] * [売上割戻] / 100, 0) END))"
	xStr = xStr & " - ([生販単価]"
	xStr = xStr & " - (CASE WHEN [仕入割戻区分] = 2 THEN ISNULL([仕入割戻], 0) ELSE ISNULL([生販単価] * [仕入割戻] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [仕入条件１区分] = 2 THEN ISNULL([仕入条件１], 0) ELSE ISNULL([生販単価] * [仕入条件１] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [仕入条件２区分] = 2 THEN ISNULL([仕入条件２], 0) ELSE ISNULL([生販単価] * [仕入条件２] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [約定条件１区分] = 2 THEN ISNULL([約定条件１], 0) ELSE ISNULL([納価] * [約定条件１] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [約定条件２区分] = 2 THEN ISNULL([約定条件２], 0) ELSE ISNULL([納価] * [約定条件２] / 100, 0) END)))"
	xStr = xStr & " + (CASE WHEN [役務収益区分] = 2 THEN ISNULL([役務収益], 0) ELSE ISNULL([納価] * [役務収益] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [物流費区分] = 2 THEN ISNULL([物流費], 0) ELSE ISNULL([納価] * [物流費] / 100, 0) END))"
	xStr = xStr & " END AS [限界利益]"
	'限界利益率 ＝（限界利益 / 納価） * 100
	xStr = xStr & ",CASE WHEN ([生販単価] IS NULL OR ISNULL([納価], 0) = 0)"
	xStr = xStr & " THEN NULL"
	xStr = xStr & " ELSE"
	xStr = xStr & " ((([納価]"
	xStr = xStr & " - (CASE WHEN [売上割戻区分] = 2 THEN ISNULL([売上割戻], 0) ELSE ISNULL([納価] * [売上割戻] / 100, 0) END))"
	xStr = xStr & " - ([生販単価]"
	xStr = xStr & " - (CASE WHEN [仕入割戻区分] = 2 THEN ISNULL([仕入割戻], 0) ELSE ISNULL([生販単価] * [仕入割戻] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [仕入条件１区分] = 2 THEN ISNULL([仕入条件１], 0) ELSE ISNULL([生販単価] * [仕入条件１] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [仕入条件２区分] = 2 THEN ISNULL([仕入条件２], 0) ELSE ISNULL([生販単価] * [仕入条件２] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [約定条件１区分] = 2 THEN ISNULL([約定条件１], 0) ELSE ISNULL([納価] * [約定条件１] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [約定条件２区分] = 2 THEN ISNULL([約定条件２], 0) ELSE ISNULL([納価] * [約定条件２] / 100, 0) END)))"
	xStr = xStr & " + (CASE WHEN [役務収益区分] = 2 THEN ISNULL([役務収益], 0) ELSE ISNULL([納価] * [役務収益] / 100, 0) END)"
	xStr = xStr & " - (CASE WHEN [物流費区分] = 2 THEN ISNULL([物流費], 0) ELSE ISNULL([納価] * [物流費] / 100, 0) END)) / [納価] * 100"
	xStr = xStr & " END AS [限界利益率]"
	xStr = xStr & ",[備考]"
	xStr = xStr & ",[キーワード]"
	xStr = xStr & ",[初回入庫日]"
	xStr = xStr & ",[初回在庫数]"
	xStr = xStr & ",[在庫先]"
	xStr = xStr & ",[出庫単位]"
	xStr = xStr & ",[返品可否]"
	xStr = xStr & ",[返品可否コメント]"
	xStr = xStr & ",[規格書取得有無]"
	xStr = xStr & ",[規格書取得有無コメント]"
	xStr = xStr & ",[採用情報]"
	xStr = xStr & ",[採用情報コメント]"
	xStr = xStr & ",[採用日付]"
	xStr = xStr & ",[内容変更フラグ]"
	xStr = xStr & ",'" & apstrLogonUserId & "' AS [ユーザID]"
	xStr = xStr & ",'" & cfSetDatetime() & "' AS [更新日付]"
	xStr = xStr & " FROM [WUR_K見積書MF]"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [仕入先CD] = '" & vstrShiiresakiCd & "'"
	xStr = xStr & " AND [見積書番号] = '" & vstrEstimateNo & "'"
	Call asOutputDebugModeSqlLogTxt("afInsertMeisaiByWorkData(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertMeisaiByWorkData(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertMeisaiByWorkData = True
	
End Function

Function afUpdateDeleteFlg(ByVal vstrShiiresakiCd, ByVal vstrEstimateNo)
'************************************************************************
'*  関数名      : Function afUpdateDeleteFlg
'*  機能概要    : UR_K見積書HFの削除フラグ更新処理（論理削除）
'*  引数        : ByVal vstrShiiresakiCd :仕入先CD(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateDeleteFlg = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "UPDATE [UR_K見積書HF] SET"
	xStr = xStr & " [削除フラグ] = 1"
	xStr = xStr & ",[ユーザID] = '" & apstrLogonUserId & "'"
	xStr = xStr & ",[更新日付] = '" & cfSetDatetime() & "'"
	xStr = xStr & " WHERE [仕入先CD] = " & vstrShiiresakiCd
	xStr = xStr & " AND [見積書番号] = '" & vstrEstimateNo & "'"
	Call asOutputDebugModeSqlLogTxt("afUpdateDeleteFlg(default_Control.asp)", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateDeleteFlg(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateDeleteFlg = True
	
End Function



'************************************************************************
'*----- 帳票作成用の関数
'************************************************************************

Function afGetPrintEstimateList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetPrintEstimateList
'*  機能概要    : 見積書出力テンプレートリストの取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	afGetPrintEstimateList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [ﾃﾝﾌﾟﾚｰﾄID]"
	xStr = xStr & ",[ﾃﾝﾌﾟﾚｰﾄ名]"
	xStr = xStr & " FROM [MNT_DFSカタログ出力テンプレート] WITH (NOLOCK)"
	xStr = xStr & " WHERE [出力区分] = 2"
	If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then
		xStr = xStr & " AND [ﾌｧｲﾙ名称] like '%.xml'"
	End If
	Call asOutputDebugModeSqlLogTxt("afGetPrintEstimateList(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetPrintEstimateList(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetPrintEstimateList = True
	
End Function

Function afGetPrintFileName(ByVal vintTemplateId, ByRef rValue)
'************************************************************************
'*  関数名      : Function afGetPrintFileName
'*  機能概要    : テンプレートファイル名の取得処理
'*  引数        : ByVal vintTemplateId   :ﾃﾝﾌﾟﾚｰﾄID(IN)
'*              : ByRef rValue           :ﾌｧｲﾙ名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	afGetPrintFileName = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [ﾌｧｲﾙ名称]"
	xStr = xStr & " FROM [MNT_DFSカタログ出力テンプレート] WITH (NOLOCK)"
	xStr = xStr & " WHERE [ﾃﾝﾌﾟﾚｰﾄID] = " & vintTemplateId
	Call asOutputDebugModeSqlLogTxt("afGetPrintFileName(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetPrintFileName(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetPrintFileName = True
	
End Function

Function afInsertWorkPrintEstimate(ByVal vintPrintMode, ByVal vstrEstimateNo, ByVal vstrWkCreateDate)
'************************************************************************
'*  関数名      : Function afInsertWorkPrintEstimate
'*  機能概要    : 見積書出力用のワーク作成処理
'*  引数        : ByVal vintPrintMode    :処理モード（0:見積入力、1:見積検索(見積一覧)、2:見積検索(商品一覧)）(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByVal vstrWkCreateDate :作成日時(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 配送ロット数を文字型許可に変更 by 吉村
'************************************************************************
Dim xRecCnt
	
	afInsertWorkPrintEstimate = False
	
	'データ存在チェック
	If Not(afIsExistMeisaiPrintEstimate(vintPrintMode, vstrEstimateNo, vstrWkCreateDate)) Then
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [SVUR_K見積書]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[見積書番号]"
	xStr = xStr & ",[行番号]"
	xStr = xStr & ",[見積先]"
	xStr = xStr & ",[見積先担当者]"
	xStr = xStr & ",[提出日]"
	xStr = xStr & ",[見積有効期限]"
	xStr = xStr & ",[納品場所]"
	xStr = xStr & ",[支払条件]"
	xStr = xStr & ",[見積者住所１]"
	xStr = xStr & ",[見積者住所２]"
	xStr = xStr & ",[見積者名]"
	xStr = xStr & ",[見積者TEL]"
	xStr = xStr & ",[見積者FAX]"
	xStr = xStr & ",[見積者メールアドレス]"
	xStr = xStr & ",[摘要]"
	xStr = xStr & ",[見積先商品コード]"
	xStr = xStr & ",[見積先商品コード1]"
	xStr = xStr & ",[見積先商品コード2]"
	xStr = xStr & ",[国分商品コード]"
	xStr = xStr & ",[メーカー表示名称]"
	xStr = xStr & ",[メーカー表示名称1]"
	xStr = xStr & ",[メーカー表示名称2]"
	xStr = xStr & ",[メーカー表示名称3]"
	xStr = xStr & ",[メーカー表示名称4]"
	xStr = xStr & ",[商品名]"
	xStr = xStr & ",[商品名1]"
	xStr = xStr & ",[商品名2]"
	xStr = xStr & ",[規格]"
	xStr = xStr & ",[入数]"
	xStr = xStr & ",[納価]"
	xStr = xStr & ",[納価1]"
	xStr = xStr & ",[納価2]"
	xStr = xStr & ",[単位名]"
	xStr = xStr & ",[温度帯名]"
	xStr = xStr & ",[PBNBサイン名]"
	xStr = xStr & ",[賞味期間]"
	xStr = xStr & ",[配送ロット数]"
	xStr = xStr & ",[配送ロット数1]"
	xStr = xStr & ",[配送ロット数2]"
	xStr = xStr & ",[配送ロット数3]"
	xStr = xStr & ",[備考]"
	xStr = xStr & ",[備考1]"
	xStr = xStr & ",[備考2]"
	xStr = xStr & ",[備考3]"
	xStr = xStr & ",[備考4]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "' AS SESSIONID"
	xStr = xStr & ",'" & apstrCreateDate & "' AS 作成日時"
	xStr = xStr & ",[UR_K見積書HF].[見積書番号]"
	xStr = xStr & ",[UR_K見積書MF].[行番号]"
	xStr = xStr & ",[UR_K見積書HF].[得意先表示名] AS 見積先"
	xStr = xStr & ",[UR_K見積書HF].[得意先担当者名] AS 見積先担当者"
	xStr = xStr & ",[UR_K見積書HF].[提出日]"
	xStr = xStr & ",[UR_K見積書HF].[見積有効期限]"
	xStr = xStr & ",[UR_K見積書HF].[納品場所]"
	xStr = xStr & ",[UR_K見積書HF].[支払条件]"
	xStr = xStr & ",[UR_K見積書HF].[見積者住所１]"
	xStr = xStr & ",[UR_K見積書HF].[見積者住所２]"
	xStr = xStr & ",[UR_K見積書HF].[見積者名]"
	xStr = xStr & ",[UR_K見積書HF].[見積者TEL]"
	xStr = xStr & ",[UR_K見積書HF].[見積者FAX]"
	xStr = xStr & ",[UR_K見積書HF].[見積者メールアドレス]"
	xStr = xStr & ",REPLACE([UR_K見積書HF].[摘要], NCHAR(10), NCHAR(13) + NCHAR(10)) AS 摘要"
	xStr = xStr & ",[UR_K見積書MF].[見積先商品コード]"
	xStr = xStr & ",CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(17), [UR_K見積書MF].[見積先商品コード]) = [UR_K見積書MF].[見積先商品コード] THEN [UR_K見積書MF].[見積先商品コード]"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END AS 見積先商品コード1"
	xStr = xStr & ",CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(17), [UR_K見積書MF].[見積先商品コード]) = [UR_K見積書MF].[見積先商品コード] THEN ''"
	xStr = xStr & " ELSE [UR_K見積書MF].[見積先商品コード]"
	xStr = xStr & " END AS 見積先商品コード2"
	xStr = xStr & ",[UR_K見積書MF].[国分商品コード]"
	xStr = xStr & ",[UR_K見積書MF].[メーカー表示名称]"
	xStr = xStr & ",CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(16), [UR_K見積書MF].[メーカー表示名称]) = [UR_K見積書MF].[メーカー表示名称] THEN [UR_K見積書MF].[メーカー表示名称]"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END AS メーカー表示名称1"
	xStr = xStr & ",CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(16), [UR_K見積書MF].[メーカー表示名称]) = [UR_K見積書MF].[メーカー表示名称] THEN ''"
	xStr = xStr & " WHEN CONVERT(VARCHAR(32), [UR_K見積書MF].[メーカー表示名称]) = [UR_K見積書MF].[メーカー表示名称] THEN [UR_K見積書MF].[メーカー表示名称]"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END AS メーカー表示名称2"
	xStr = xStr & ",CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(32), [UR_K見積書MF].[メーカー表示名称]) = [UR_K見積書MF].[メーカー表示名称] THEN ''"
	xStr = xStr & " WHEN CONVERT(VARCHAR(48), [UR_K見積書MF].[メーカー表示名称]) = [UR_K見積書MF].[メーカー表示名称] THEN [UR_K見積書MF].[メーカー表示名称]"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END AS メーカー表示名称3"
	xStr = xStr & ",CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(48), [UR_K見積書MF].[メーカー表示名称]) = [UR_K見積書MF].[メーカー表示名称] THEN ''"
	xStr = xStr & " ELSE [UR_K見積書MF].[メーカー表示名称]"
	xStr = xStr & " END AS メーカー表示名称4"
	xStr = xStr & ",[UR_K見積書MF].[商品名称] AS 商品名"
	xStr = xStr & ",CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(32), [UR_K見積書MF].[商品名称]) = [UR_K見積書MF].[商品名称] THEN [UR_K見積書MF].[商品名称]"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END AS 商品名1"
	xStr = xStr & ",CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(32), [UR_K見積書MF].[商品名称]) = [UR_K見積書MF].[商品名称] THEN ''"
	xStr = xStr & " ELSE [UR_K見積書MF].[商品名称]"
	xStr = xStr & " END AS 商品名2"
	xStr = xStr & ",[UR_K見積書MF].[規格]"
	xStr = xStr & ",[UR_K見積書MF].[入数]"
	xStr = xStr & ",[UR_K見積書MF].[納価]"
	xStr = xStr & ",CASE"
	xStr = xStr & " WHEN (CONVERT(VARCHAR(10), [dbo].[fn_FormatMoney]([UR_K見積書MF].[納価])) = [dbo].[fn_FormatMoney]([UR_K見積書MF].[納価])) THEN [UR_K見積書MF].[納価]"
	xStr = xStr & " ELSE NULL"
	xStr = xStr & " END AS 納価1"
	xStr = xStr & ",CASE"
	xStr = xStr & " WHEN (CONVERT(VARCHAR(10), [dbo].[fn_FormatMoney]([UR_K見積書MF].[納価])) = [dbo].[fn_FormatMoney]([UR_K見積書MF].[納価])) THEN NULL"
	xStr = xStr & " ELSE [UR_K見積書MF].[納価]"
	xStr = xStr & " END AS 納価2"
	xStr = xStr & ",CASE [UR_K見積書MF].[単位]"
	xStr = xStr & " WHEN 1 THEN 'バラ'"
	xStr = xStr & " WHEN 2 THEN 'ＰＣ'"
	xStr = xStr & " WHEN 3 THEN 'ＣＳ'"
	xStr = xStr & " WHEN 4 THEN '甲'"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END AS 単位名"
	xStr = xStr & ",CASE [UR_K見積書MF].[温度帯]"
	xStr = xStr & " WHEN 1 THEN '常温'"
	xStr = xStr & " WHEN 2 THEN '冷蔵'"
	xStr = xStr & " WHEN 3 THEN '冷凍'"
	xStr = xStr & " WHEN 4 THEN '冷チル'"
	xStr = xStr & " WHEN 5 THEN '超冷凍'"
	xStr = xStr & " WHEN 9 THEN 'その他'"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END AS 温度帯名"
	xStr = xStr & ",CASE [UR_K見積書MF].[PBNBサイン]"
	xStr = xStr & " WHEN 1 THEN 'ＰＢ'"
	xStr = xStr & " WHEN 2 THEN 'ＮＢ'"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END AS PBNBサイン名"
	xStr = xStr & ",[dbo].[fn_FormatMoney]([UR_K見積書MF].[賞味期間]) +"
	xStr = xStr & " CASE [UR_K見積書MF].[賞味期間単位]"
	xStr = xStr & " WHEN 1 THEN '年'"
	xStr = xStr & " WHEN 2 THEN 'ヶ月'"
	xStr = xStr & " WHEN 3 THEN '日'"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END AS 賞味期間"
	xStr = xStr & ",CASE [UR_K見積書MF].[配送ロット数単位]"
	xStr = xStr & " WHEN 1 THEN [UR_K見積書MF].[配送ロット数] + 'バラ'"
	xStr = xStr & " WHEN 2 THEN [UR_K見積書MF].[配送ロット数] + 'ＰＣ'"
	xStr = xStr & " WHEN 3 THEN [UR_K見積書MF].[配送ロット数] + 'ＣＳ'"
	xStr = xStr & " WHEN 4 THEN [UR_K見積書MF].[配送ロット数] + '甲'"
	xStr = xStr & " ELSE '' END AS 配送ロット数"
	xStr = xStr & ",CASE [UR_K見積書MF].[配送ロット数単位]"
	xStr = xStr & " WHEN 1 THEN "
	xStr = xStr & "(CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(6), [UR_K見積書MF].[配送ロット数]) = [UR_K見積書MF].[配送ロット数] THEN [UR_K見積書MF].[配送ロット数] + 'バラ'"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END)"
	xStr = xStr & " WHEN 2 THEN "
	xStr = xStr & "(CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(6), [UR_K見積書MF].[配送ロット数]) = [UR_K見積書MF].[配送ロット数] THEN [UR_K見積書MF].[配送ロット数] + 'ＰＣ'"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END)"
	xStr = xStr & " WHEN 3 THEN "
	xStr = xStr & "(CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(6), [UR_K見積書MF].[配送ロット数]) = [UR_K見積書MF].[配送ロット数] THEN [UR_K見積書MF].[配送ロット数] + 'ＣＳ'"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END)"
	xStr = xStr & " WHEN 4 THEN "
	xStr = xStr & "(CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(8), [UR_K見積書MF].[配送ロット数]) = [UR_K見積書MF].[配送ロット数] THEN [UR_K見積書MF].[配送ロット数] + '甲'"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END)"
	xStr = xStr & " ELSE '' END AS 配送ロット数1"
	xStr = xStr & ",CASE [UR_K見積書MF].[配送ロット数単位]"
	xStr = xStr & " WHEN 1 THEN "
	xStr = xStr & "(CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(6), [UR_K見積書MF].[配送ロット数]) = [UR_K見積書MF].[配送ロット数] THEN ''"
	xStr = xStr & " WHEN CONVERT(VARCHAR(14), [UR_K見積書MF].[配送ロット数]) = [UR_K見積書MF].[配送ロット数] THEN [UR_K見積書MF].[配送ロット数] + 'バラ'"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END)"
	xStr = xStr & " WHEN 2 THEN "
	xStr = xStr & "(CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(6), [UR_K見積書MF].[配送ロット数]) = [UR_K見積書MF].[配送ロット数] THEN ''"
	xStr = xStr & " WHEN CONVERT(VARCHAR(14), [UR_K見積書MF].[配送ロット数]) = [UR_K見積書MF].[配送ロット数] THEN [UR_K見積書MF].[配送ロット数] + 'ＰＣ'"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END)"
	xStr = xStr & " WHEN 3 THEN "
	xStr = xStr & "(CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(6), [UR_K見積書MF].[配送ロット数]) = [UR_K見積書MF].[配送ロット数] THEN ''"
	xStr = xStr & " WHEN CONVERT(VARCHAR(14), [UR_K見積書MF].[配送ロット数]) = [UR_K見積書MF].[配送ロット数] THEN [UR_K見積書MF].[配送ロット数] + 'ＣＳ'"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END)"
	xStr = xStr & " WHEN 4 THEN "
	xStr = xStr & "(CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(8), [UR_K見積書MF].[配送ロット数]) = [UR_K見積書MF].[配送ロット数] THEN ''"
	xStr = xStr & " WHEN CONVERT(VARCHAR(16), [UR_K見積書MF].[配送ロット数]) = [UR_K見積書MF].[配送ロット数] THEN [UR_K見積書MF].[配送ロット数] + '甲'"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END)"
	xStr = xStr & " ELSE '' END AS 配送ロット数2"
	xStr = xStr & ",CASE [UR_K見積書MF].[配送ロット数単位]"
	xStr = xStr & " WHEN 1 THEN "
	xStr = xStr & "(CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(14), [UR_K見積書MF].[配送ロット数]) = [UR_K見積書MF].[配送ロット数] THEN ''"
	xStr = xStr & " ELSE [UR_K見積書MF].[配送ロット数] + 'バラ'"
	xStr = xStr & " END)"
	xStr = xStr & " WHEN 2 THEN "
	xStr = xStr & "(CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(14), [UR_K見積書MF].[配送ロット数]) = [UR_K見積書MF].[配送ロット数] THEN ''"
	xStr = xStr & " ELSE [UR_K見積書MF].[配送ロット数] + 'ＰＣ'"
	xStr = xStr & " END)"
	xStr = xStr & " WHEN 3 THEN "
	xStr = xStr & "(CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(14), [UR_K見積書MF].[配送ロット数]) = [UR_K見積書MF].[配送ロット数] THEN ''"
	xStr = xStr & " ELSE [UR_K見積書MF].[配送ロット数] + 'ＣＳ'"
	xStr = xStr & " END)"
	xStr = xStr & " WHEN 4 THEN "
	xStr = xStr & "(CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(16), [UR_K見積書MF].[配送ロット数]) = [UR_K見積書MF].[配送ロット数] THEN ''"
	xStr = xStr & " ELSE [UR_K見積書MF].[配送ロット数] + '甲'"
	xStr = xStr & " END)"
	xStr = xStr & " ELSE '' END AS 配送ロット数3"
	xStr = xStr & ",[UR_K見積書MF].[備考]"
	xStr = xStr & ",CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(24), [UR_K見積書MF].[備考]) = [UR_K見積書MF].[備考] THEN [UR_K見積書MF].[備考]"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END AS 備考1"
	xStr = xStr & ",CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(24), [UR_K見積書MF].[備考]) = [UR_K見積書MF].[備考] THEN ''"
	xStr = xStr & " WHEN CONVERT(VARCHAR(48), [UR_K見積書MF].[備考]) = [UR_K見積書MF].[備考] THEN [UR_K見積書MF].[備考]"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END AS 備考2"
	xStr = xStr & ",CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(48), [UR_K見積書MF].[備考]) = [UR_K見積書MF].[備考] THEN ''"
	xStr = xStr & " WHEN CONVERT(VARCHAR(72), [UR_K見積書MF].[備考]) = [UR_K見積書MF].[備考] THEN [UR_K見積書MF].[備考]"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END AS 備考3"
	xStr = xStr & ",CASE"
	xStr = xStr & " WHEN CONVERT(VARCHAR(72), [UR_K見積書MF].[備考]) = [UR_K見積書MF].[備考] THEN ''"
	xStr = xStr & " ELSE [UR_K見積書MF].[備考]"
	xStr = xStr & " END AS 備考4"
	If vintPrintMode = 0 Then
		'見積入力
		xStr = xStr & " FROM [UR_K見積書HF] WITH (NOLOCK)"
		xStr = xStr & " LEFT JOIN [UR_K見積書MF] WITH (NOLOCK)"
		xStr = xStr & " ON [UR_K見積書MF].[仕入先CD] = [UR_K見積書HF].[仕入先CD]"
		xStr = xStr & " AND [UR_K見積書MF].[見積書番号] = [UR_K見積書HF].[見積書番号]"
		xStr = xStr & " WHERE [UR_K見積書HF].[見積書番号] = '" & vstrEstimateNo & "'"
	ElseIf vintPrintMode = 1 Then
		'見積検索(見積一覧)
		xStr = xStr & " FROM [WUR_K_見積検索結果]"
		xStr = xStr & " LEFT JOIN [UR_K見積書HF] WITH (NOLOCK)"
		xStr = xStr & " ON [UR_K見積書HF].[見積書番号] = [WUR_K_見積検索結果].[見積書番号]"
		xStr = xStr & " LEFT JOIN [UR_K見積書MF] WITH (NOLOCK)"
		xStr = xStr & " ON [UR_K見積書MF].[見積書番号] = [WUR_K_見積検索結果].[見積書番号]"
		xStr = xStr & " WHERE [WUR_K_見積検索結果].[SESSIONID] = '" & apstrSessionId & "'"
		xStr = xStr & " AND [WUR_K_見積検索結果].[作成日時] = '" & vstrWkCreateDate & "'"
		xStr = xStr & " AND [WUR_K_見積検索結果].[行番号] = 0"
		xStr = xStr & " AND [WUR_K_見積検索結果].[選択ﾌﾗｸﾞ] = 1"
	ElseIf vintPrintMode = 2 Then
		'見積検索(商品一覧)
		xStr = xStr & " FROM [WUR_K_見積検索結果]"
		xStr = xStr & " LEFT JOIN [UR_K見積書HF] WITH (NOLOCK)"
		xStr = xStr & " ON [UR_K見積書HF].[見積書番号] = [WUR_K_見積検索結果].[見積書番号]"
		xStr = xStr & " LEFT JOIN [UR_K見積書MF] WITH (NOLOCK)"
		xStr = xStr & " ON [UR_K見積書MF].[見積書番号] = [WUR_K_見積検索結果].[見積書番号]"
		xStr = xStr & " AND [UR_K見積書MF].[行番号] = [WUR_K_見積検索結果].[行番号]"
		xStr = xStr & " WHERE [WUR_K_見積検索結果].[SESSIONID] = '" & apstrSessionId & "'"
		xStr = xStr & " AND [WUR_K_見積検索結果].[作成日時] = '" & vstrWkCreateDate & "'"
		xStr = xStr & " AND [WUR_K_見積検索結果].[行番号] > 0"
		xStr = xStr & " AND [WUR_K_見積検索結果].[選択ﾌﾗｸﾞ] = 1"
	Else
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkPrintEstimate(default_Control.asp):" & err.Description & " 不正なパラメータが指定されました 【PrintMode】" & vintPrintMode
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	xStr = xStr & " AND [UR_K見積書HF].[削除フラグ] = 0"
	Call asOutputDebugModeSqlLogTxt("afInsertWorkPrintEstimate(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'帳票作成開始時にエラーが発生しました。
		apstrMessage = MSG_ERR028
		apstrDetail = "afInsertWorkPrintEstimate(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	If xRecCnt = 0 Then
		'指定された見積書は既に削除されています。
		apstrMessage = MSG_ERR044
		apstrDetail = "afInsertWorkPrintEstimate(default_Control.asp):NO DATA【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertWorkPrintEstimate = True
	
End Function

Function afIsExistMeisaiPrintEstimate(ByVal vintPrintMode, ByVal vstrEstimateNo, ByVal vstrWkCreateDate)
'************************************************************************
'*  関数名      : Function afIsExistMeisaiPrintEstimate
'*  機能概要    : 見積書出力用のワーク作成処理用の明細存在チェック関数
'*  引数        : ByVal vintPrintMode    :処理モード（0:見積入力、1:見積検索(見積一覧)、2:見積検索(商品一覧)）(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByVal vstrWkCreateDate :作成日時(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xListTbl()
Dim xListCnt
	
	afIsExistMeisaiPrintEstimate = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [UR_K見積書MF].[見積書番号]"
	xStr = xStr & " FROM [UR_K見積書MF] WITH (NOLOCK)"
	xStr = xStr & " LEFT JOIN [UR_K見積書HF] WITH (NOLOCK)"
	xStr = xStr & " ON [UR_K見積書HF].[仕入先CD] = [UR_K見積書MF].[仕入先CD]"
	xStr = xStr & " AND [UR_K見積書HF].[見積書番号] = [UR_K見積書MF].[見積書番号]"
	If vintPrintMode = 0 Then
		'見積入力
		xStr = xStr & " WHERE [UR_K見積書MF].[見積書番号] = '" & vstrEstimateNo & "'"
	ElseIf vintPrintMode = 1 Then
		'見積検索(見積一覧)
		xStr = xStr & " LEFT JOIN [WUR_K_見積検索結果]"
		xStr = xStr & " ON [WUR_K_見積検索結果].[見積書番号] = [UR_K見積書MF].[見積書番号]"
		xStr = xStr & " WHERE [WUR_K_見積検索結果].[SESSIONID] = '" & apstrSessionId & "'"
		xStr = xStr & " AND [WUR_K_見積検索結果].[作成日時] = '" & vstrWkCreateDate & "'"
		xStr = xStr & " AND [WUR_K_見積検索結果].[行番号] = 0"
		xStr = xStr & " AND [WUR_K_見積検索結果].[選択ﾌﾗｸﾞ] = 1"
	ElseIf vintPrintMode = 2 Then
		'見積検索(商品一覧)
		xStr = xStr & " LEFT JOIN [WUR_K_見積検索結果]"
		xStr = xStr & " ON [WUR_K_見積検索結果].[見積書番号] = [UR_K見積書MF].[見積書番号]"
		xStr = xStr & " AND [WUR_K_見積検索結果].[行番号] = [UR_K見積書MF].[行番号]"
		xStr = xStr & " WHERE [WUR_K_見積検索結果].[SESSIONID] = '" & apstrSessionId & "'"
		xStr = xStr & " AND [WUR_K_見積検索結果].[作成日時] = '" & vstrWkCreateDate & "'"
		xStr = xStr & " AND [WUR_K_見積検索結果].[行番号] > 0"
		xStr = xStr & " AND [WUR_K_見積検索結果].[選択ﾌﾗｸﾞ] = 1"
	Else
		apstrMessage = MSG_ERR001
		apstrDetail = "afIsExistMeisaiPrintEstimate(default_Control.asp):" & err.Description & " 不正なパラメータが指定されました 【PrintMode】" & vintPrintMode
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	xStr = xStr & " AND [UR_K見積書HF].[削除フラグ] = 0"
	Call asOutputDebugModeSqlLogTxt("afIsExistMeisaiPrintEstimate(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afIsExistMeisaiPrintEstimate(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = "出力対象のデータがありません"
		apstrDetail = "afIsExistMeisaiPrintEstimate(default_Control.asp): SQL_DATA_NONE【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afIsExistMeisaiPrintEstimate = True
	
End Function

Function afGetSQL_PrintEstimatePdf()
'************************************************************************
'*  関数名      : Function afGetSQL_PrintEstimatePdf
'*  機能概要    : PDF出力用のSQL取得処理
'*  引数        : なし
'*  戻り値      : PDF出力用のSQL
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
	
	xStr = "SELECT * FROM [SVUR_K見積書] WITH (NOLOCK)"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & " ORDER BY [見積書番号],[行番号]"
	
	afGetSQL_PrintEstimatePdf = xStr
	
End Function

Function afUpdateHakkoKubun(ByVal vstrPrintDateTime)
'************************************************************************
'*  関数名      : Function afUpdateHakkoKubun
'*  機能概要    : UR_K見積書HFの発行区分更新処理
'*  引数        : ByVal vstrPrintDateTime:印刷用ワーク作成日時(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afUpdateHakkoKubun = False
	
	If Not(cfEqDeviceType(G_CON_DEVICE_PC)) Then
		afUpdateHakkoKubun = True
		Exit Function
	End If
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "UPDATE [UR_K見積書HF] SET"
	xStr = xStr & " [発行区分] = 1"
	xStr = xStr & ",[ユーザID] = '" & apstrLogonUserId & "'"
	xStr = xStr & ",[更新日付] = '" & cfSetDatetime() & "'"
	xStr = xStr & " WHERE EXISTS"
	xStr = xStr & "(SELECT * FROM [SVUR_K見積書]"
	xStr = xStr & " WHERE [SVUR_K見積書].[見積書番号] = [UR_K見積書HF].[見積書番号]"
	xStr = xStr & " AND [SVUR_K見積書].[SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & " AND [SVUR_K見積書].[作成日時] = '" & vstrPrintDateTime & "'"
	xStr = xStr & ")"
	Call asOutputDebugModeSqlLogTxt("afUpdateHakkoKubun(default_Control.asp)", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateHakkoKubun(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateHakkoKubun = True
	
End Function

Function afInsertWorkPrintRenrakuHyo(ByVal vintPrintMode, ByVal vstrEstimateNo, ByVal vstrWkCreateDate)
'************************************************************************
'*  関数名      : Function afInsertWorkPrintRenrakuHyo
'*  機能概要    : 連絡票出力用のワーク作成処理
'*  引数        : ByVal vintPrintMode    :処理モード（0:見積入力、1:見積検索(見積一覧)、2:見積検索(商品一覧)、3:見積入力(連絡票絞り込みあり)）(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByVal vstrWkCreateDate :作成日時(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 配送ロット数を文字型許可に変更、見積情報更新後リンクを追加 by 吉村
'************************************************************************
Dim xRecCnt
	
	afInsertWorkPrintRenrakuHyo = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [SVUR_K見積書]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[見積書番号]"
	xStr = xStr & ",[行番号]"
	xStr = xStr & ",[商品名]"
	xStr = xStr & ",[規格]"
	xStr = xStr & ",[入数]"
	xStr = xStr & ",[単位名]"
	xStr = xStr & ",[温度帯名]"
	xStr = xStr & ",[賞味期間]"
	xStr = xStr & ",[配送ロット数]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "' AS [SESSIONID]"
	xStr = xStr & ",'" & apstrCreateDate & "' AS [作成日時]"
	xStr = xStr & ",[UR_K見積書HF].[見積書番号]"
	xStr = xStr & ",[UR_K見積書MF].[行番号]"
	xStr = xStr & ",[UR_K見積書MF].[商品名称] AS 商品名"
	xStr = xStr & ",[UR_K見積書MF].[規格]"
	xStr = xStr & ",[UR_K見積書MF].[入数]"
	xStr = xStr & ",CASE [UR_K見積書MF].[単位]"
	xStr = xStr & " WHEN 1 THEN 'バラ'"
	xStr = xStr & " WHEN 2 THEN 'ＰＣ'"
	xStr = xStr & " WHEN 3 THEN 'ＣＳ'"
	xStr = xStr & " WHEN 4 THEN '甲'"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END AS 単位名"
	xStr = xStr & ",CASE [UR_K見積書MF].[温度帯]"
	xStr = xStr & " WHEN 1 THEN '常温'"
	xStr = xStr & " WHEN 2 THEN '冷蔵'"
	xStr = xStr & " WHEN 3 THEN '冷凍'"
	xStr = xStr & " WHEN 4 THEN '冷チル'"
	xStr = xStr & " WHEN 5 THEN '超冷凍'"
	xStr = xStr & " WHEN 9 THEN 'その他'"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END AS 温度帯名"
	xStr = xStr & ",[dbo].[fn_FormatMoney]([UR_K見積書MF].[賞味期間]) +"
	xStr = xStr & " CASE [UR_K見積書MF].[賞味期間単位]"
	xStr = xStr & " WHEN 1 THEN '年'"
	xStr = xStr & " WHEN 2 THEN 'ヶ月'"
	xStr = xStr & " WHEN 3 THEN '日'"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END AS 賞味期間"
	xStr = xStr & ",[UR_K見積書MF].[配送ロット数] +"
	xStr = xStr & " CASE [UR_K見積書MF].[配送ロット数単位]"
	xStr = xStr & " WHEN 1 THEN 'バラ'"
	xStr = xStr & " WHEN 2 THEN 'ＰＣ'"
	xStr = xStr & " WHEN 3 THEN 'ＣＳ'"
	xStr = xStr & " WHEN 4 THEN '甲'"
	xStr = xStr & " ELSE ''"
	xStr = xStr & " END AS 配送ロット数"
	If vintPrintMode = 0 Or vintPrintMode = 3 Then
		'見積入力
		xStr = xStr & " FROM [UR_K見積書HF] WITH (NOLOCK)"
		xStr = xStr & " LEFT JOIN [UR_K見積書MF] WITH (NOLOCK)"
		xStr = xStr & " ON [UR_K見積書MF].[仕入先CD] = [UR_K見積書HF].[仕入先CD]"
		xStr = xStr & " AND [UR_K見積書MF].[見積書番号] = [UR_K見積書HF].[見積書番号]"
		xStr = xStr & " WHERE [UR_K見積書HF].[見積書番号] = '" & vstrEstimateNo & "'"
	ElseIf vintPrintMode = 1 Then
		'見積検索(見積一覧)
		xStr = xStr & " FROM [WUR_K_見積検索結果]"
		xStr = xStr & " LEFT JOIN [UR_K見積書HF] WITH (NOLOCK)"
		xStr = xStr & " ON [UR_K見積書HF].[見積書番号] = [WUR_K_見積検索結果].[見積書番号]"
		xStr = xStr & " LEFT JOIN [UR_K見積書MF] WITH (NOLOCK)"
		xStr = xStr & " ON [UR_K見積書MF].[見積書番号] = [WUR_K_見積検索結果].[見積書番号]"
		xStr = xStr & " WHERE [WUR_K_見積検索結果].[SESSIONID] = '" & apstrSessionId & "'"
		xStr = xStr & " AND [WUR_K_見積検索結果].[作成日時] = '" & vstrWkCreateDate & "'"
		xStr = xStr & " AND [WUR_K_見積検索結果].[行番号] = 0"
		xStr = xStr & " AND [WUR_K_見積検索結果].[選択ﾌﾗｸﾞ] = 1"
	ElseIf vintPrintMode = 2 Then
		'見積検索(商品一覧)
		xStr = xStr & " FROM [WUR_K_見積検索結果]"
		xStr = xStr & " LEFT JOIN [UR_K見積書HF] WITH (NOLOCK)"
		xStr = xStr & " ON [UR_K見積書HF].[見積書番号] = [WUR_K_見積検索結果].[見積書番号]"
		xStr = xStr & " LEFT JOIN [UR_K見積書MF] WITH (NOLOCK)"
		xStr = xStr & " ON [UR_K見積書MF].[見積書番号] = [WUR_K_見積検索結果].[見積書番号]"
		xStr = xStr & " AND [UR_K見積書MF].[行番号] = [WUR_K_見積検索結果].[行番号]"
		xStr = xStr & " WHERE [WUR_K_見積検索結果].[SESSIONID] = '" & apstrSessionId & "'"
		xStr = xStr & " AND [WUR_K_見積検索結果].[作成日時] = '" & vstrWkCreateDate & "'"
		xStr = xStr & " AND [WUR_K_見積検索結果].[行番号] > 0"
		xStr = xStr & " AND [WUR_K_見積検索結果].[選択ﾌﾗｸﾞ] = 1"
	Else
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkPrintRenrakuHyo(default_Control.asp):" & err.Description & " 不正なパラメータが指定されました 【PrintMode】" & vintPrintMode
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	xStr = xStr & " AND [UR_K見積書MF].[採用情報] = 1"
	If vintPrintMode = 3 Then
		xStr = xStr & " AND [UR_K見積書MF].[内容変更フラグ] = 1"
	End If
	xStr = xStr & " AND [UR_K見積書HF].[削除フラグ] = 0"
	Call asOutputDebugModeSqlLogTxt("afInsertWorkPrintRenrakuHyo(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'帳票作成開始時にエラーが発生しました。
		apstrMessage = MSG_ERR028
		apstrDetail = "afInsertWorkPrintRenrakuHyo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	If xRecCnt = 0 Then
		apstrMessage = "出力対象のデータがありません<br />（採用情報が&quot;採用&quot;のデータのみ出力します）"
		apstrDetail = "afInsertWorkPrintRenrakuHyo(default_Control.asp):NO DATA【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertWorkPrintRenrakuHyo = True
	
End Function

Function afGetDownloadMaxCount(ByVal vintPrintMode, ByVal vstrEstimateNo, ByVal vstrWkCreateDate, ByVal vSaiyouFlg, ByRef rCount)
'************************************************************************
'*  関数名      : Function afGetDownloadMaxCount
'*  機能概要    : ダウンロード最大件数の取得処理
'*  引数        : ByVal vintPrintMode    :処理モード（0:見積入力、1:見積検索(見積一覧)、2:見積検索(商品一覧)、3:見積入力(連絡票絞り込みあり)）(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByVal vstrWkCreateDate :作成日時(IN)
'*              : ByVal vSaiyouFlg       :採用フラグ(採用情報=1の条件を True:つける False:つけない)(IN)
'*              : ByRef rCount           :件数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 12.10.26 新規作成 by 神田
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 見積情報更新後リンクを追加 by 吉村
'************************************************************************

	afGetDownloadMaxCount = False
	
	'SQL文
	xStr = ""
	xStr = xStr & "SELECT COUNT([UR_K見積書MF].[見積書番号]) AS 件数"
	If vintPrintMode = 0 Or vintPrintMode = 3 Then
		'見積入力
		xStr = xStr & " FROM [UR_K見積書HF] WITH (NOLOCK)"
		xStr = xStr & " LEFT JOIN [UR_K見積書MF] WITH (NOLOCK)"
		xStr = xStr & " ON [UR_K見積書MF].[仕入先CD] = [UR_K見積書HF].[仕入先CD]"
		xStr = xStr & " AND [UR_K見積書MF].[見積書番号] = [UR_K見積書HF].[見積書番号]"
		xStr = xStr & " WHERE [UR_K見積書HF].[見積書番号] = '" & vstrEstimateNo & "'"
	ElseIf vintPrintMode = 1 Then
		'見積検索(見積一覧)
		xStr = xStr & " FROM [WUR_K_見積検索結果]"
		xStr = xStr & " LEFT JOIN [UR_K見積書HF] WITH (NOLOCK)"
		xStr = xStr & " ON [UR_K見積書HF].[見積書番号] = [WUR_K_見積検索結果].[見積書番号]"
		xStr = xStr & " LEFT JOIN [UR_K見積書MF] WITH (NOLOCK)"
		xStr = xStr & " ON [UR_K見積書MF].[見積書番号] = [WUR_K_見積検索結果].[見積書番号]"
		xStr = xStr & " WHERE [WUR_K_見積検索結果].[SESSIONID] = '" & apstrSessionId & "'"
		xStr = xStr & " AND [WUR_K_見積検索結果].[作成日時] = '" & vstrWkCreateDate & "'"
		xStr = xStr & " AND [WUR_K_見積検索結果].[行番号] = 0"
		xStr = xStr & " AND [WUR_K_見積検索結果].[選択ﾌﾗｸﾞ] = 1"
	ElseIf vintPrintMode = 2 Then
		'見積検索(商品一覧)
		xStr = xStr & " FROM [WUR_K_見積検索結果]"
		xStr = xStr & " LEFT JOIN [UR_K見積書HF] WITH (NOLOCK)"
		xStr = xStr & " ON [UR_K見積書HF].[見積書番号] = [WUR_K_見積検索結果].[見積書番号]"
		xStr = xStr & " LEFT JOIN [UR_K見積書MF] WITH (NOLOCK)"
		xStr = xStr & " ON [UR_K見積書MF].[見積書番号] = [WUR_K_見積検索結果].[見積書番号]"
		xStr = xStr & " AND [UR_K見積書MF].[行番号] = [WUR_K_見積検索結果].[行番号]"
		xStr = xStr & " WHERE [WUR_K_見積検索結果].[SESSIONID] = '" & apstrSessionId & "'"
		xStr = xStr & " AND [WUR_K_見積検索結果].[作成日時] = '" & vstrWkCreateDate & "'"
		xStr = xStr & " AND [WUR_K_見積検索結果].[行番号] > 0"
		xStr = xStr & " AND [WUR_K_見積検索結果].[選択ﾌﾗｸﾞ] = 1"
	Else
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetDownloadMaxCount(default_Control.asp):" & err.Description & " 不正なパラメータが指定されました 【PrintMode】" & vintPrintMode
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	xStr = xStr & " AND [UR_K見積書HF].[削除フラグ] = 0"
	If vSaiyouFlg Then
		xStr = xStr & " AND [UR_K見積書MF].[採用情報] = 1"
	End If
	If vintPrintMode = 3 Then
		xStr = xStr & " AND [UR_K見積書MF].[内容変更フラグ] = 1"
	End If
	Call asOutputDebugModeSqlLogTxt("afGetDownloadMaxCount(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rCount, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetDownloadMaxCount(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rCount = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetDownloadMaxCount = True
	
End Function

Function afCheckDownloadMaxCount(ByVal vintPrintMode, ByVal vstrEstimateNo, ByVal vstrWkCreateDate, ByVal vSaiyouFlg, ByRef rCountFlag)
'************************************************************************
'*  関数名      : Function afCheckDownloadMaxCount
'*  機能概要    : ダウンロード最大件数のチェック処理
'*  引数        : ByVal vintPrintMode    :処理モード（0:見積入力、1:見積検索(見積一覧)、2:見積検索(商品一覧)、3:見積入力(連絡票絞り込みあり)）(IN)
'*              : ByVal vstrEstimateNo   :見積書番号(IN)
'*              : ByVal vstrWkCreateDate :作成日時(IN)
'*              : ByVal vSaiyouFlg       :採用フラグ(採用情報=1の条件を True:つける False:つけない)(IN)
'*              : ByRef rCountFlag       :チェック結果(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 12.10.26 新規作成 by 神田
'************************************************************************
Dim xDownloadCount

	afCheckDownloadMaxCount = False
	rCountFlag = False
	
	'対象件数を取得
	If Not afGetDownloadMaxCount(vintPrintMode, vstrEstimateNo, vstrWkCreateDate, vSaiyouFlg, xDownloadCount) Then
		Exit Function
	End If
	
	'件数チェック
	If xDownloadCount > P_CON_MAX_DOWNLOAD_COUNT Then
		apstrMessage = "出力可能最大数をオーバーしています"
		afCheckDownloadMaxCount = True
		Exit Function
	End If

	rCountFlag = True
	afCheckDownloadMaxCount = True
	
End Function

Function afGetDownloadList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetDownloadList
'*  機能概要    : ダウンロードテンプレートリストの取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*              : Rev 13.9.17  No.13_017 国分(商品検索改修) 国分グループ外ユーザ対応 by 吉村
'************************************************************************
	
	afGetDownloadList = False
	
	'SQL文
	xStr = ""
	xStr = xStr & "SELECT ﾊﾟﾀｰﾝID"
	xStr = xStr & "     , ﾊﾟﾀｰﾝ名"
	xStr = xStr & "  FROM MNT_DFSCSV出力パターン WITH (NOLOCK)"
	xStr = xStr & " WHERE 企業区分 = 2"
	xStr = xStr & "   AND (   企業CD = " & Session("wk_ComCd")
	xStr = xStr & "        OR 企業CD = 0"
	xStr = xStr & "       )"
	xStr = xStr & "   AND 出力区分 = 2 "
	If Session("KokubuGroupType") = "1" Then
		xStr = xStr & " AND [ASP区分] = 1"
	Else
		xStr = xStr & " AND [ASP区分] = 0"
	End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & "       ﾊﾟﾀｰﾝID"
	Call asOutputDebugModeSqlLogTxt("afGetDownloadList(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetDownloadList(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetDownloadList = True
	
End Function

Function afInsertWorkDownload(ByVal vstrEstimateNo)
'************************************************************************
'*  関数名      : Function afInsertWorkDownload
'*  機能概要    : ダウンロード用のワーク作成処理
'*  引数        : ByVal vstrEstimateNo   :見積書番号(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afInsertWorkDownload = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = ""
	xStr = xStr & "DELETE "
	xStr = xStr & "  FROM [WUR_K_見積検索結果]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & "   AND [作成日時]  = '" & apstrCreateDate & "'"
	Call asOutputDebugModeSqlLogTxt("afInsertWorkDownload(default_Control.asp)", xStr)
	'DELETE実行
	objConn.execute xStr, xRecCnt
	If err<>0 Then
		'帳票作成開始時にエラーが発生しました。
		apstrMessage = MSG_ERR028
		apstrDetail = "afInsertWorkPrintRenrakuHyo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	xStr = "INSERT INTO [WUR_K_見積検索結果]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[見積書番号]"
	xStr = xStr & ",[行番号]"
	xStr = xStr & ",[選択フラグ]"
	xStr = xStr & ")"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & apstrSessionId & "' AS [SESSIONID]"
	xStr = xStr & ",'" & apstrCreateDate & "' AS [作成日時]"
	xStr = xStr & ", [UR_K見積書HF].[見積書番号]"
	xStr = xStr & ", 0 AS [行番号]"
	xStr = xStr & ", 1 AS [選択フラグ]"
	xStr = xStr & "  FROM [UR_K見積書HF] WITH (NOLOCK)"
	xStr = xStr & " WHERE [UR_K見積書HF].[見積書番号] = '" & vstrEstimateNo & "'"
	xStr = xStr & "   AND [UR_K見積書HF].[削除フラグ] = 0"
	Call asOutputDebugModeSqlLogTxt("afInsertWorkDownload(default_Control.asp)", xStr)
	'INSERT実行
	objConn.execute xStr, xRecCnt
	If err<>0 Then
		'帳票作成開始時にエラーが発生しました。
		apstrMessage = MSG_ERR028
		apstrDetail = "afInsertWorkPrintRenrakuHyo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	If xRecCnt = 0 Then
		'指定された見積書は既に削除されています。
		apstrMessage = MSG_ERR044
		apstrDetail = "afInsertWorkPrintRenrakuHyo(default_Control.asp):NO DATA【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertWorkDownload = True
	
End Function

Function afDeleteWKShoriJokyou(ByVal vSessionId, ByVal vCreateDate)
'************************************************************************
'*  関数名      : Function afDeleteWKShoriJokyou
'*  機能概要    : WT_処理状況2の削除処理
'*  引数        : ByVal vSessionId  :SESSIONID
'*              : ByVal vCreateDate :作成日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 神田
'************************************************************************
Dim xRecCnt
	
	afDeleteWKShoriJokyou = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = ""
	xStr = xStr & "DELETE "
	xStr = xStr & "  FROM WT_処理状況2"
	xStr = xStr & " WHERE SESSIONID = '" & vSessionId & "'"
	xStr = xStr & "   AND 作成日時  = '" & vCreateDate & "'"
	Call asOutputDebugModeSqlLogTxt("afDeleteWKShoriJokyou(default_Control.asp)", xStr)
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'帳票作成開始時にエラーが発生しました。
		apstrMessage = MSG_ERR028
		apstrDetail = "afInsertWorkPrintRenrakuHyo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afDeleteWKShoriJokyou = True
	
End Function

Function afInsertWKShoriJokyou(ByVal vSessionId, ByVal vCreateDate)
'************************************************************************
'*  関数名      : Function afInsertWKShoriJokyou
'*  機能概要    : WT_処理状況2の登録処理
'*  引数        : ByVal vSessionId  :SESSIONID
'*              : ByVal vCreateDate :作成日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 神田
'************************************************************************
Dim xRecCnt
	
	afInsertWKShoriJokyou = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = ""
	xStr = xStr & "INSERT INTO WT_処理状況2"
	xStr = xStr & "     ( SESSIONID"
	xStr = xStr & "     , 作成日時"
	xStr = xStr & "     , 処理率"
	xStr = xStr & "     , ﾌｧｲﾙ名"
	xStr = xStr & "     , 保存先ﾊﾟｽ"
	xStr = xStr & "     ) "
	xStr = xStr & "VALUES "
	xStr = xStr & "     ( '" & vSessionId & "'"
	xStr = xStr & "     , '" & vCreateDate & "'"
	xStr = xStr & "     , 0"
	xStr = xStr & "     , NULL"
	xStr = xStr & "     , '" & RPT_OUTPUT_PATH & "'"
	xStr = xStr & "     ) "
	Call asOutputDebugModeSqlLogTxt("afInsertWKShoriJokyou(default_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'帳票作成開始時にエラーが発生しました。
		apstrMessage = MSG_ERR028
		apstrDetail = "afInsertWorkPrintRenrakuHyo(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertWKShoriJokyou = True
	
End Function

Function afSelecctWKShoriJokyou(ByVal vSessionId, ByVal vCreateDate, ByRef rShoriRitu, ByRef rFileName)
'************************************************************************
'*  関数名      : Function afSelecctWKShoriJokyou
'*  機能概要    : WT_処理状況2の登録処理
'*  引数        : ByVal vSessionId  :SESSIONID
'*              : ByVal vCreateDate :作成日時
'*              : ByRef rShoriRitu  :処理率
'*              : ByRef rFileName   :ファイル名
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 神田
'************************************************************************
Dim xListCnt
Dim xListTbl()
	
	afSelecctWKShoriJokyou = False
	
	'SQL文
	xStr = ""
	xStr = xStr & "SELECT 処理率"
	xStr = xStr & "     , ﾌｧｲﾙ名"
	xStr = xStr & "  FROM WT_処理状況2"
	xStr = xStr & " WHERE SESSIONID = '" & vSessionId & "'"
	xStr = xStr & "   AND 作成日時  = '" & vCreateDate & "'"
	Call asOutputDebugModeSqlLogTxt("afSelecctWKShoriJokyou(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afSelecctWKShoriJokyou(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afSelecctWKShoriJokyou(default_Control.asp):WT_処理状況2にデータが存在しませんでした【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
		rShoriRitu = xListTbl(0, 0)
		rFileName  = xListTbl(1, 0)
	End Select
	
	afSelecctWKShoriJokyou = True
	
End Function


'************************************************************************
'*----- 以下は無条件で用意した汎用関数(default_Common.asp変数にのみ依存)
'************************************************************************

Function afGetKigyoName(ByVal vstrKigyoCd, ByRef rValue)
'************************************************************************
'*  関数名      : Function afGetKigyoName
'*  機能概要    : 企業名称の取得処理
'*  引数        : ByVal vstrKigyoCd  :企業CD(IN)
'*              : ByRef rValue       :企業名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : ファイルの新規作成に準じる
'************************************************************************
	
	afGetKigyoName = False
	
	If vstrKigyoCd = "0" Then
		rValue = ""
		afGetKigyoName = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " 企業名称"
	xStr = xStr & " FROM M_企業 WITH (NOLOCK)"
	xStr = xStr & " WHERE 企業CD = " & vstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGetKigyoName(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKigyoName(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rValue = ""
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKigyoName = True
	
End Function


Function afGetKigyoAbbr(ByVal vstrKigyoCd, ByRef rValue)
'************************************************************************
'*  関数名      : Function afGetKigyoAbbr
'*  機能概要    : 企業略称の取得処理
'*  引数        : ByVal vstrKigyoCd  :企業CD(IN)
'*              : ByRef rValue       :企業名称(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : ファイルの新規作成に準じる
'************************************************************************
	
	afGetKigyoAbbr = False
	
	If vstrKigyoCd = "0" Then
		rValue = ""
		afGetKigyoAbbr = True
		Exit Function
	End If
	
	If vstrKigyoCd = apstrLogonKigyoCd Then
		rValue = "(自企業)"
		afGetKigyoAbbr = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " CAST(企業CD AS VARCHAR) + ' ' + 企業略称"
	xStr = xStr & " FROM M_企業 WITH (NOLOCK)"
	xStr = xStr & " WHERE 企業CD = " & vstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGetKigyoAbbr(default_Control.asp)", xStr)
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKigyoAbbr(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rValue = ""
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKigyoAbbr = True
	
End Function

Function afGetTenpoName(ByVal vstrTenpoIndex, ByVal vstrHeitenKitenDay, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetTenpoName
'*  機能概要    : 店舗名リストの取得処理
'*  引数        : ByVal vstrTenpoIndex    :店舗INDEX(IN)
'*              : ByVal vstrHeitenKitenDay:閉店起点日(yyyy/MM/dd)(IN)
'*              : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : ファイルの新規作成に準じる
'************************************************************************
	
	afGetTenpoName = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " TMP_店舗.表示順"
	xStr = xStr & ",M_店舗.店舗名称"
	xStr = xStr & " FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") AS TMP_店舗"
	xStr = xStr & " LEFT JOIN M_店舗"
	xStr = xStr & "  ON M_店舗.企業CD=TMP_店舗.企業CD"
	xStr = xStr & " AND M_店舗.店舗CD=TMP_店舗.店舗CD"
	If (apintFcMode = 0 And (apstrLogonComType = CON_TENPO)) Then
		xStr = xStr & " WHERE TMP_店舗.店舗CD = " & apstrLogonTenpoCd
	Else
		If vstrTenpoIndex = "0" Then
			xStr = xStr & " WHERE TMP_店舗.表示切替日 >= '" & vstrHeitenKitenDay & "'"
		Else
			xStr = xStr & " WHERE TMP_店舗.表示順 IN (" & vstrTenpoIndex & ")"
		End IF
	End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & " TMP_店舗.表示順"
	Call asOutputDebugModeSqlLogTxt("afGetTenpoName(default_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetTenpoName(default_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetTenpoName = True
	
End Function


Sub asCheckNoSelect(ByRef rstrList)
'************************************************************************
'*  関数名      : Sub asCheckNoSelect
'*  機能概要    : カンマ区切りリスト文字列が"0"を含む時、"0"にする。
'*  引数        : ByRef rstrList :カンマ区切りリスト文字列(INOUT)
'*  備考        :
'*  更新履歴    : ファイルの新規作成に準じる
'************************************************************************
Dim xTmpArr
Dim xTmp
	xTmpArr = Split(rstrList, ",")
	For Each xTmp In xTmpArr
		If Trim(xTmp) = "0" Then
			rstrList = "0"
			Exit For
		End If
	Next
End Sub

Function afFormatListToString(ByVal vListTbl(), ByVal vstrSeparator, ByVal vintMaxCount)
'************************************************************************
'*  関数名      : Function asFormatListToString
'*  機能概要    : リストのフォーマット処理
'*  引数        : ByVal vListTbl      :リストデータ(IN)
'*              : ByVal vstrSeparator :セパレータ文字列(IN)
'*              : ByVal vintMaxCount  :最大数（0は無制限）(IN)
'*  戻り値      : フォーマット済文字列
'*  備考        :
'*  更新履歴    : ファイルの新規作成に準じる
'************************************************************************
Dim xResult
Dim xCnt
Dim xExtCnt
Dim xTmp
	xResult = ""
	xCnt = 0
	xExtCnt = 0
	For Each xTmp In vListTbl
		If Not(IsNull(xTmp)) And xTmp <> "" Then
			If vintMaxCount = 0 Or xCnt < vintMaxCount Then
				xResult = xResult & vstrSeparator & xTmp
				xCnt = xCnt + 1
			Else
				xExtCnt = xExtCnt + 1
			End If
		End If
	Next
	If xExtCnt > 0 Then
		xResult = xResult & vstrSeparator & "その他" & xExtCnt & "項目"
	End If
	If xResult = "" Then
		afFormatListToString = ""
	Else
		afFormatListToString = Mid(xResult, Len(vstrSeparator)+1)
	End If
End Function

Function afFormatNengappiName(ByVal vstrYear, ByVal vstrMonth, ByVal vstrDay)
'************************************************************************
'*  関数名      : Function afFormatNengappiName
'*  機能概要    : 年月日の曜日取得とフォーマット処理
'*  引数        : ByVal vstrYear     :年(IN)
'*              : ByVal vstrMonth    :月(IN)
'*              : ByVal vstrDay      :日(IN)
'*  戻り値      : フォーマット済年月日
'*  備考        :
'*  更新履歴    : ファイルの新規作成に準じる
'************************************************************************
On Error Resume Next
	
	afFormatNengappiName = vstrYear & "年" & vstrMonth & "月" & vstrDay & "日"
	afFormatNengappiName = afFormatNengappiName & "(" & WeekDayName(Weekday(DateSerial(CInt(vstrYear), CInt(vstrMonth), CInt(vstrDay))), True) & ")"
	
End Function

Function afFormatKingaku(ByVal vKingaku, ByVal vintKeta)
'************************************************************************
'*  関数名      : Function afFormatKingaku
'*  機能概要    : 金額用のフォーマット処理（カンマ区切りで小数点以下は0なら消す）
'*  引数        : ByVal vKingaku     :フォーマット対象金額値(IN)
'*              : ByVal vintKeta     :小数点以下桁数(IN)
'*  戻り値      : フォーマット済文字列
'*  備考        :
'*  更新履歴    : ファイルの新規作成に準じる
'************************************************************************
Dim xTmp
Dim xIdx
On Error Resume Next
	vintKeta = cfTryCInt(vintKeta, 0)
	
	xTmp = FormatNumber(vKingaku, vintKeta, -1, 0, -1)
	If vintKeta > 0 Then
		For xIdx = 0 To vintKeta
			If xIdx = vintKeta Then
				If Right(xTmp, 1) = "." Then
					xTmp = Left(xTmp, Len(xTmp) - 1)
				End If
			Else
				If Right(xTmp, 1) = "0" Then
					xTmp = Left(xTmp, Len(xTmp) - 1)
				Else
					Exit For
				End If
			End If
		Next
	End If
	afFormatKingaku = xTmp
	
End Function
%>
