<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<%'▽▽▽▽▽ 仕入先発注セレクトボックス ▽▽▽▽▽%>
<!--#INCLUDE FILE="../../tn/common/gyosha_dai_bunrui/GyoshaDaiBunruiSelect.asp"-->                               <%' 業者食材大分類 %>
<!--#INCLUDE FILE="../../tn/common/gyosha_dai_bunrui/GyoshaDaiBunruiSelect_js.asp"-->                            <%' 業者食材大分類JavaScript %>
<!--#INCLUDE FILE="../../tn/common/gyosha_chu_bunrui/GyoshaChuBunruiSelect.asp"-->                               <%' 業者食材中分類 %>
<!--#INCLUDE FILE="../../tn/common/gyosha_chu_bunrui/GyoshaChuBunruiSelect_js.asp"-->                            <%' 業者食材中分類JavaScript %>
<!--#INCLUDE FILE="../../tn/common/gyosha_sho_bunrui/GyoshaShoBunruiSelect.asp"-->                               <%' 業者食材小分類 %>
<!--#INCLUDE FILE="../../tn/common/gyosha_sho_bunrui/GyoshaShoBunruiSelect_js.asp"-->                            <%' 業者食材小分類JavaScript %>
<!--#INCLUDE FILE="../../tn/common/hacchu_saki_shiiresaki/HacchuSakiShiiresakiText_js.asp"-->                    <%' 発注先仕入先テキストJavaScript %>
<!--#INCLUDE FILE="../../tn/common/hacchu_saki_shiiresaki/HacchuSakiShiiresakiSearch.asp"-->                     <%' 発注先仕入先 %>
<!--#INCLUDE FILE="../../tn/common/hacchu_saki_shiiresaki/HacchuSakiShiiresakiSearch_js.asp"-->                  <%' 発注先仕入先JavaScript %>

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf720/const.asp"-->
<!--#INCLUDE FILE="../tmf720/default_html.asp"-->
<!--#INCLUDE FILE="../tmf720/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf720/foodInfo_layer_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : foodInfo_layer_ajax.asp
'*  機能概要    : 食材情報設定レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'*              : Rev 20.7.9   No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	'■変数宣言
	Dim apintSearchMode				'検索モード
	Dim apstrWorkCreateDate			'ワーク作成日時
	Dim aplngShiiresakiCode			'仕入先CD
	Dim apstrKaikeiTani				'会計単位
	Dim apstrShokuzaiCode			'食材コード
	Dim apstrShokuzaiName			'食材名
	Dim apstrShokuzaiKanaName		'食材ｶﾅ名
	Dim apstrKikaku					'規格
	Dim apcurIrisu					'入数
	Dim apintDaiBunrui				'大分類
	Dim apintChuBunrui				'中分類
	Dim apintShoBunrui				'小分類
	Dim apstrOldShiiresakiCd_Aspit	'仕入先CD(旧発注先)（Aspitコード）
	Dim apstrNewShiiresakiCd_Aspit	'仕入先CD(新発注先)（Aspitコード）
	Dim apstrOldShiiresakiCode		'仕入先コード(旧発注先)（自社管理コード）
	Dim apstrNewShiiresakiCode		'仕入先コード(新発注先)（自社管理コード）
	Dim apstrNewShiiresakiBeginDate	'新発注先仕入先開始日
	Dim apintChokuKuraKubun			'直倉区分
	Dim apstrKeyword				'検索用キーワード
	Dim apstrBikou					'発注入力時備考
	Dim apstrDisconDate				'取扱終了日
	Dim aplngHacchuShiireStringKbn	'発注先仕入先紐付項目区分
	Dim apstrShohin_ShokuzaiName			'(商品情報)食材名
	Dim apstrShohin_ShokuzaiKanaName		'(商品情報)食材ｶﾅ名
	Dim apstrShohin_Kikaku					'(商品情報)規格
	Dim apcurShohin_Irisu					'(商品情報)入数
	Dim apintShohin_DaiBunruiName			'(商品情報)大分類名称
	Dim apintShohin_ChuBunruiName			'(商品情報)中分類名称
	Dim apintShohin_ShoBunruiName			'(商品情報)小分類名称
	Dim apstrShohin_OldShiiresaki			'(商品情報)仕入先(旧発注先)
	Dim apstrShohin_NewShiiresaki			'(商品情報)仕入先(新発注先)
	Dim apstrShohin_NewShiiresakiBeginDate	'(商品情報)新仕入先開始日
    Dim apstrDispShiiresaki                 '発注先仕入先表示CD(旧発注先)
    Dim apstrDispShiiresaki_New             '発注先仕入先表示CD(新発注先)
    Dim apstrHacchusakiShiiresaki           '画面で入力された仕入先(旧発注先)
    Dim apstrHacchusakiShiiresaki_New       '画面で入力された仕入先(新発注先)
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	'POSTされた値を取得
	'--------------------------------------------------
	apstrLogName		            = cfRequestToCStr("strLogName")
	apintSearchMode		            = cfRequestToCInt("intSearchMode", P_CON_SEARCH_MODE_UPDATE)
	apstrWorkCreateDate	            = cfRequestToCStr("strWorkCreateDate")
	apstrShokuzaiCode	            = cfRequestToCStr("strShokuzaiCode")
	apstrDispShiiresaki	            = cfRequestToCStr("lngShiiresaki_Disp_Code")
	apstrDispShiiresaki_New         = cfRequestToCStr("lngShiiresaki_Disp_Code_New")
	apstrHacchusakiShiiresaki	    = cfRequestToCStr("lngHacchusakiShiiresaki")
	apstrHacchusakiShiiresaki_New	= cfRequestToCStr("lngHacchusakiShiiresaki_New")
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain_FoodInfo_layer()
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	If apintDefault_ErrCd = 0 Then
		Call asCreateHtml_FoodInfo_layer()
	Else
		%>
		<!--#INCLUDE FILE="./error.asp"-->
		<%
	End If
	
Sub asMain_FoodInfo_layer()
'************************************************************************
'*  関数名      : Sub asMain_FoodInfo_layer()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Exit Sub
	End If
	

	'仕入先CD・会計単位取得処理
	If Not afGetShiiresakiInfo(aplngShiiresakiCode, aplngHacchuShiireStringKbn, apstrKaikeiTani) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	'ワークデータ取得処理
	If Not afGetWorkData() Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------
	' DB接続(国分用商品情報DB)
	'--------------------------------------------------
	If cfConnectDatabaseSecond = False Then
		Exit Sub
	End If
	
	'マスタデータ取得処理
	If Not afGetMasterData() Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
End Sub

Function afGetWorkData()
'************************************************************************
'*  関数名      : Function afGetWorkData()
'*  機能概要    : ワークデータ取得処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetWorkData = False

	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [WTM_業者食材].[食材名]"				'0
	xSql = xSql & ",[WTM_業者食材].[食材ｶﾅ名]"				'1
	xSql = xSql & ",[WTM_業者食材].[規格]"					'2
	xSql = xSql & ",[WTM_業者食材].[入数]"					'3
	xSql = xSql & ",[WTM_業者食材].[大分類CD]"				'4
	xSql = xSql & ",[WTM_業者食材].[中分類CD]"				'5
	xSql = xSql & ",[WTM_業者食材].[小分類CD]"				'6
	xSql = xSql & ",[WTM_業者食材].[旧発注先仕入先CD]"		'7
	xSql = xSql & ",[WTM_業者食材].[新発注先仕入先CD]"		'8
	xSql = xSql & ",ISNULL(旧発注先仕入先_自社管理情報.[取引仕入先自社管理CD],[WTM_業者食材].[旧発注先仕入先CD])"
	xSql = xSql & ",ISNULL(新発注先仕入先_自社管理情報.[取引仕入先自社管理CD],[WTM_業者食材].[新発注先仕入先CD])"
	xSql = xSql & ",[WTM_業者食材].[新発注先仕入先開始日]"	'11
	xSql = xSql & ",[WTM_業者食材].[直倉区分]"				'12
	xSql = xSql & ",[WTM_業者食材].[検索用キーワード]"		'13
	xSql = xSql & ",[WTM_業者食材].[発注入力時表示備考]"	'14
	xSql = xSql & ",[WTM_業者食材].[取扱終了日]"			'15
	xSql = xSql & " FROM [WTM_業者食材]"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先]"
	xSql = xSql & " AS 旧発注先仕入先_自社管理情報"
	xSql = xSql & " ON 旧発注先仕入先_自社管理情報.[仕入先CD] = [WTM_業者食材].[仕入先CD]"
	xSql = xSql & " AND 旧発注先仕入先_自社管理情報.[取引仕入先CD] = [WTM_業者食材].[旧発注先仕入先CD]"
	xSql = xSql & " LEFT JOIN [M_自社管理情報_仕入先ﾕｰｻﾞ_取引仕入先]"
	xSql = xSql & " AS 新発注先仕入先_自社管理情報"
	xSql = xSql & " ON 新発注先仕入先_自社管理情報.[仕入先CD] = [WTM_業者食材].[仕入先CD]"
	xSql = xSql & " AND 新発注先仕入先_自社管理情報.[取引仕入先CD] = [WTM_業者食材].[新発注先仕入先CD]"
	xSql = xSql & " WHERE [WTM_業者食材].[SESSIONID] = ?"
	xSql = xSql & " AND [WTM_業者食材].[作成日時] = ?"
	xSql = xSql & " AND [WTM_業者食材].[仕入先CD] = ?"
	xSql = xSql & " AND [WTM_業者食材].[仕入先食材CD] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8, 0)	'仕入先CD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrShokuzaiCode, 20)			'仕入先食材CD, varchar(20)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetWorkData(foodInfo_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetWorkData(foodInfo_layer_ajax.asp)", xSql, xParameterList)
		apintDefault_ErrCd = 3
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		apstrShokuzaiName			 = xTempTbl(0, 0)
		apstrShokuzaiKanaName		 = xTempTbl(1, 0)
		apstrKikaku					 = xTempTbl(2, 0)
		apcurIrisu					 = xTempTbl(3, 0)
		apintDaiBunrui				 = xTempTbl(4, 0)
		apintChuBunrui				 = xTempTbl(5, 0)
		apintShoBunrui				 = xTempTbl(6, 0)
		apstrOldShiiresakiCd_Aspit	 = xTempTbl(7, 0)
		apstrNewShiiresakiCd_Aspit	 = xTempTbl(8, 0)
        If apstrDispShiiresaki = "" Then
		    apstrOldShiiresakiCode		 = xTempTbl(9, 0)
        Else
		    apstrOldShiiresakiCode		 = apstrDispShiiresaki
		    apstrOldShiiresakiCd_Aspit	 = apstrHacchusakiShiiresaki
        End If
        If apstrDispShiiresaki_New = "" Then
		    apstrNewShiiresakiCode		 = xTempTbl(10, 0)
        Else
		    apstrNewShiiresakiCode		 = apstrDispShiiresaki_New
		    apstrNewShiiresakiCd_Aspit	 = apstrHacchusakiShiiresaki_New
        End If
		apstrNewShiiresakiBeginDate	 = xTempTbl(11, 0)
		apintChokuKuraKubun			 = xTempTbl(12, 0)
		apstrKeyword				 = xTempTbl(13, 0)
		apstrBikou					 = xTempTbl(14, 0)
		apstrDisconDate				 = xTempTbl(15, 0)
	End Select
	Set xParameterList = Nothing
	
	afGetWorkData = True
	
End Function


Function afGetMasterData()
'************************************************************************
'*  関数名      : Function afGetMasterData()
'*  機能概要    : マスタデータ取得処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'*              : Rev 20.7.9   No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afGetMasterData = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [UM_K商品マスタ基本属性部].[商品名漢字]"		'0
	xSql = xSql & ",[UM_K商品マスタ基本属性部].[正式商品名カナ]"	'1
	xSql = xSql & ",[UM_K商品マスタ基本属性部].[規格漢字]"			'2
	xSql = xSql & ",[UM_K商品マスタ基本属性部].[入数]"				'3
	xSql = xSql & ",大分類.[分類名称] AS 大分類名称"				'4
	xSql = xSql & ",中分類.[分類名称] AS 中分類名称"				'5
	xSql = xSql & ",小分類.[分類名称] AS 小分類名称"				'6

    If aplngHacchuShiireStringKbn = P_CON_HACCHU_SIIRE_KUBUN_MAKER Then
	    xSql = xSql & ",[UM_K商品マスタ基本属性部].[メーカーコード]"	                                '7
	    xSql = xSql & ",[UM_Kメーカーマスタ].[メーカー漢字名称]"		                                '8
	    xSql = xSql & ",''"                                     		                                '9
	    xSql = xSql & ",''"                                     		                                '10
	    xSql = xSql & ",''"                                     		                                '11
    Else
	    xSql = xSql & ",商品マスタ仕入先属性部.[旧_仕入先コード]"	                                    '7
	    xSql = xSql & ",旧_仕入先名.[検索用仕入先名漢字名]"		                                        '8
	    xSql = xSql & ",商品マスタ仕入先属性部.[新_仕入先コード]"		                                '9
	    xSql = xSql & ",新_仕入先名.[検索用仕入先名漢字名]"		                                        '10
	    xSql = xSql & ",CONVERT(varchar(10), CONVERT(datetime, 新_仕入先名.[新_適用開始日]), 111)"		'11
    End If

	xSql = xSql & " FROM [UM_K商品マスタ基本属性部] WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN [MNT_DFS商品カテゴリ] AS 大分類 WITH(NOLOCK)"
	xSql = xSql & " ON 大分類.[レコード種別] = '1'"
	xSql = xSql & " AND 大分類.[カテゴリコード_大] = [UM_K商品マスタ基本属性部].[カテゴリーコード大]"
	xSql = xSql & " LEFT JOIN [MNT_DFS商品カテゴリ] AS 中分類 WITH(NOLOCK)"
	xSql = xSql & " ON 中分類.[レコード種別] = '2'"
	xSql = xSql & " AND 中分類.[カテゴリコード_大] = [UM_K商品マスタ基本属性部].[カテゴリーコード大]"
	xSql = xSql & " AND 中分類.[カテゴリコード_中] = [UM_K商品マスタ基本属性部].[カテゴリーコード中]"
	xSql = xSql & " LEFT JOIN [MNT_DFS商品カテゴリ] AS 小分類 WITH(NOLOCK)"
	xSql = xSql & " ON 小分類.[レコード種別] = '3'"
	xSql = xSql & " AND 小分類.[カテゴリコード_大] = [UM_K商品マスタ基本属性部].[カテゴリーコード大]"
	xSql = xSql & " AND 小分類.[カテゴリコード_中] = [UM_K商品マスタ基本属性部].[カテゴリーコード中]"
	xSql = xSql & " AND 小分類.[カテゴリコード_小] = [UM_K商品マスタ基本属性部].[カテゴリーコード小]"

    If aplngHacchuShiireStringKbn = P_CON_HACCHU_SIIRE_KUBUN_MAKER Then
	    xSql = xSql & " LEFT JOIN [UM_Kメーカーマスタ] WITH(NOLOCK)"
	    xSql = xSql & " ON [UM_Kメーカーマスタ].[仕入先CD]        = [UM_K商品マスタ基本属性部].[仕入先CD]"
	    xSql = xSql & " AND [UM_Kメーカーマスタ].[メーカーコード] = [UM_K商品マスタ基本属性部].[メーカーコード]"
    Else
	    xSql = xSql & " LEFT JOIN [UM_K商品マスタ仕入先別属性部] AS 商品マスタ仕入先属性部 WITH(NOLOCK)"
	    xSql = xSql & " ON 商品マスタ仕入先属性部.[仕入先CD]  = [UM_K商品マスタ基本属性部].[仕入先CD]"
	    xSql = xSql & " AND 商品マスタ仕入先属性部.[JIコード] = [UM_K商品マスタ基本属性部].[JIコード]"
	    xSql = xSql & " AND 商品マスタ仕入先属性部.[会計単位] = ?"
	    Call xParameterList.AddVarchar(apstrKaikeiTani, 2)		    '会計単位, varchar(2)
	    xSql = xSql & " LEFT JOIN [UM_K仕入先マスタ] AS 旧_仕入先名 WITH(NOLOCK)"
	    xSql = xSql & " ON 旧_仕入先名.[仕入先CD]      = 商品マスタ仕入先属性部.[仕入先CD]"
	    xSql = xSql & " AND 旧_仕入先名.[仕入先コード] = 商品マスタ仕入先属性部.[旧_仕入先コード]"
	    xSql = xSql & " AND 旧_仕入先名.[会計単位]     = 商品マスタ仕入先属性部.[会計単位]"
	    xSql = xSql & " LEFT JOIN [UM_K仕入先マスタ] AS 新_仕入先名 WITH(NOLOCK)"
	    xSql = xSql & " ON 新_仕入先名.[仕入先CD]      = 商品マスタ仕入先属性部.[仕入先CD]"
	    xSql = xSql & " AND 新_仕入先名.[仕入先コード] = 商品マスタ仕入先属性部.[新_仕入先コード]"
	    xSql = xSql & " AND 新_仕入先名.[会計単位]     = 商品マスタ仕入先属性部.[会計単位]"
    End If

	xSql = xSql & " WHERE [UM_K商品マスタ基本属性部].[仕入先CD] = ?"
	Call xParameterList.AddNumeric(aplngShiiresakiCode, 8, 0)		'仕入先CD, numeric(8, 0)
	xSql = xSql & " AND [UM_K商品マスタ基本属性部].[グループコード] = (SELECT グループコード FROM [UM_K会計単位マスタ] WITH(NOLOCK) WHERE [仕入先CD] = ? AND [会計単位] = ?)"
	Call xParameterList.AddNumeric(aplngShiiresakiCode, 8, 0)		'仕入先CD, numeric(8, 0)
	Call xParameterList.AddVarchar(apstrKaikeiTani, 2)			    '会計単位, varchar(2)
	xSql = xSql & " AND [UM_K商品マスタ基本属性部].[国分商品コード] = ?"
	Call xParameterList.AddVarchar(apstrShokuzaiCode, 7)			'国分商品コード, varchar(7)

    '2017/01/27 [注意]
    '[UM_K商品マスタ基本属性部].[国分商品コード]varchar(7) と 条件の食材コード[M_業者食材].[仕入先食材CD]varchar(20)
    'の桁数が違うため、【apstrShokuzaiCode】に7桁以上の桁数が指定された場合、以下のエラーが発生する。
    '≪-2147467259  構文エラーまたはアクセス違反です。≫
    '対処法は、パラメータ化しない、または桁数を一致させる だが、本番環境では起こり得ない現象のため、今の時点では修正なし
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetMasterData(foodInfo_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apintDefault_ErrCd = 9999
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afGetMasterData(foodInfo_layer_ajax.asp)", xSql, xParameterList)
		apintDefault_ErrCd = 4
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		apstrShohin_ShokuzaiName			= xTempTbl(0, 0)
		apstrShohin_ShokuzaiKanaName		= xTempTbl(1, 0)
		apstrShohin_Kikaku					= xTempTbl(2, 0)
		apcurShohin_Irisu					= xTempTbl(3, 0)
		apintShohin_DaiBunruiName			= xTempTbl(4, 0)
		apintShohin_ChuBunruiName			= xTempTbl(5, 0)
		apintShohin_ShoBunruiName			= xTempTbl(6, 0)
        If aplngHacchuShiireStringKbn = P_CON_HACCHU_SIIRE_KUBUN_MAKER Then
		    If cfNullToDefault(xTempTbl(7, 0),"") = "" And cfNullToDefault(xTempTbl(8, 0),"") = "" Then
			    apstrShohin_OldShiiresaki		= ""
		    Else
			    apstrShohin_OldShiiresaki		= xTempTbl(7, 0) & ":" & xTempTbl(8, 0)
		    End If
			apstrShohin_NewShiiresaki		    = ""
			apstrShohin_NewShiiresakiBeginDate	= ""
        Else
		    If cfNullToDefault(xTempTbl(7, 0),"") = "" And cfNullToDefault(xTempTbl(8, 0),"") = "" Then
			    apstrShohin_OldShiiresaki		= ""
		    Else
			    apstrShohin_OldShiiresaki		= xTempTbl(7, 0) & ":" & xTempTbl(8, 0)
		    End If
		    If cfNullToDefault(xTempTbl(9, 0),"") = "" And cfNullToDefault(xTempTbl(10, 0),"") = "" Then
			    apstrShohin_NewShiiresaki		    = ""
			    apstrShohin_NewShiiresakiBeginDate	= ""
		    Else
			    apstrShohin_NewShiiresaki		    = xTempTbl(9, 0) & ":" & xTempTbl(10, 0)
			    apstrShohin_NewShiiresakiBeginDate	= xTempTbl(11, 0)
		    End If
        End If
	End Select
	Set xParameterList = Nothing
	
	afGetMasterData = True
	
End Function


Sub asCreateHtml_FoodInfo_layer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_FoodInfo_layer()
'*  機能概要    : レイヤ内HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
'************************************************************************
Dim xIdx
Dim xRowSpan

%>
<div id="idFoodInfoLayerMessage" class="nodisp" style="width:760px;">
</div>
<table class="tbl_radius tbl_shadow tbl_border">
<colgroup>
	<col width="160px">
	<col width="300px">
</colgroup>
<tr>
	<td class="sub_cell_header cell_left">
		食材コード
	</td>
	<td class="sub_cell_field cell_left">
		<% = cfHtmlEncode(apstrShokuzaiCode) %>
	</td>
</tr>
</table>

<table class="tbl_radius tbl_shadow tbl_border" style="margin-top: 15px; border:0">
<colgroup>
	<col width="160px">
	<col width="300px">
	<col width="300px">
</colgroup>
<tr>
	<td></td>
	<td class="sub_cell_header cell_center">
		食材マスタ
	</td>
	<td class="sub_cell_header cell_center">
		商品情報
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_left">
		食材名
	</td>
	<td class="sub_cell_field cell_left">
		<input type="text" id="txtShokuzaiName_FoodInfo" class="txt_100per" maxlength="50"
		 value="<% = apstrShokuzaiName %>" />
	</td>
	<td class="sub_cell_field cell_left">
		<% = cfHtmlEncode(apstrShohin_ShokuzaiName) %>
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_left">
		食材ｶﾅ名
	</td>
	<td class="sub_cell_field cell_left">
		<input type="text" id="txtShokuzaiKanaName_FoodInfo" class="txt_100per" maxlength="50"
		 value="<% = apstrShokuzaiKanaName %>" />
	</td>
	<td class="sub_cell_field cell_left">
		<% = cfHtmlEncode(apstrShohin_ShokuzaiKanaName) %>
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_left">
		規格
	</td>
	<td class="sub_cell_field cell_left">
		<input type="text" id="txtKikaku_FoodInfo" class="txt_100per" maxlength="20"
		 value="<% = apstrKikaku %>" />
	</td>
	<td class="sub_cell_field cell_left">
		<% = cfHtmlEncode(apstrShohin_Kikaku) %>
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_left">
		入数
	</td>
	<td class="sub_cell_field cell_left">
		<input type="text" id="txtIrisu_FoodInfo" class="txtNum8" maxlength="8"
		 value="<% = apcurIrisu %>" />
	</td>
	<td class="sub_cell_field cell_left">
		<% = cfHtmlEncode(apcurShohin_Irisu) %>
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_left">
		大分類
	</td>
	<td class="sub_cell_field cell_left">
		<select id="selDaiBunrui_FoodInfo" class="sel_100per">
		</select>
		<input type="hidden" id="selDaiBunrui_FoodInfo_InitValue" value="<% = apintDaiBunrui %>">
	</td>
	<td class="sub_cell_field cell_left">
		<% = cfHtmlEncode(apintShohin_DaiBunruiName) %>
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_left">
		中分類
	</td>
	<td class="sub_cell_field cell_left">
		<select id="selChuBunrui_FoodInfo" class="sel_100per">
		</select>
		<input type="hidden" id="selChuBunrui_FoodInfo_InitValue"   value="<% = apintChuBunrui %>">
		<input type="hidden" id="selChuBunrui_FoodInfo_IdDaiBunrui" value="selDaiBunrui_FoodInfo">
	</td>
	<td class="sub_cell_field cell_left">
		<% = cfHtmlEncode(apintShohin_ChuBunruiName) %>
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_left">
		小分類
	</td>
	<td class="sub_cell_field cell_left">
		<select id="selShoBunrui_FoodInfo" class="sel_100per">
		</select>
		<input type="hidden" id="selShoBunrui_FoodInfo_InitValue"   value="<% = apintShoBunrui %>">
		<input type="hidden" id="selShoBunrui_FoodInfo_IdDaiBunrui" value="selDaiBunrui_FoodInfo">
		<input type="hidden" id="selShoBunrui_FoodInfo_IdChuBunrui" value="selChuBunrui_FoodInfo">
	</td>
	<td class="sub_cell_field cell_left">
		<% = cfHtmlEncode(apintShohin_ShoBunruiName) %>
	</td>
</tr>
<tr>
	<td class="cell_header_search HacchuSakiShiiresakiSearchAreaOpenerSecond_TN">
		<span class="LayerTitle">旧発注先仕入先</span>
		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		<input type="hidden" class="Id_TextField" value="txtOldShiiresakiCode_FoodInfo" />
		<input type="hidden" class="LayerTop" value="" />
		<input type="hidden" class="LayerLeft" value="" />
	</td>
	<td class="sub_cell_field cell_left">
		<table width="100%">
		<tr>
			<td width="125px">
				<input type="text" id="txtOldShiiresakiCode_FoodInfo" maxlength="20" class="txtAlphabet" style="width: 120px;"
				 value="<% = apstrOldShiiresakiCode %>" />
				<input type="hidden" aspitignore="true" id="txtOldShiiresakiCode_FoodInfo_IdLabel"   value="txtOldShiiresakiCode_FoodInfo_Label">
				<input type="hidden" aspitignore="true" id="txtOldShiiresakiCode_FoodInfo_IdSelect"  value="selOldShiiresakiCode_FoodInfo">
				<input type="hidden" aspitignore="true" id="txtOldShiiresakiCode_FoodInfo_InitValue" value="<% = apstrOldShiiresakiCd_Aspit %>">
			</td>
			<td>
				<span id="txtOldShiiresakiCode_FoodInfo_Label"></span>
				<select id="selOldShiiresakiCode_FoodInfo" style="display:none;width:100%">
					<option value=""></option>
				</select>
			</td>
		</tr>
		</table>
	</td>
    <%
    xRowSpan = 1
    If aplngHacchuShiireStringKbn = P_CON_HACCHU_SIIRE_KUBUN_MAKER Then
        xRowSpan = 3
    End If
    %>
	<td class="sub_cell_field cell_left" rowspan="<%=xRowSpan %>" style="vertical-align:top; padding-top: 7px;">
		<% = cfHtmlEncode(apstrShohin_OldShiiresaki) %>
	</td>
</tr>
<tr>
	<td class="cell_header_search HacchuSakiShiiresakiSearchAreaOpenerSecond_TN">
		<span class="LayerTitle">新発注先仕入先</span>
		<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" width="20px" height="20px" style="vertical-align: middle;">
		<input type="hidden" class="Id_TextField" value="txtNewShiiresakiCode_FoodInfo" />
		<input type="hidden" class="LayerTop" value="" />
		<input type="hidden" class="LayerLeft" value="" />
	</td>
	<td class="sub_cell_field cell_left">
		<table width="100%">
		<tr>
			<td width="125px">
				<input type="text" id="txtNewShiiresakiCode_FoodInfo" maxlength="20" class="txtAlphabet" style="width: 120px;"
				 value="<% = apstrNewShiiresakiCode %>" />
				<input type="hidden" aspitignore="true" id="txtNewShiiresakiCode_FoodInfo_IdLabel"   value="txtNewShiiresakiCode_FoodInfo_Label">
				<input type="hidden" aspitignore="true" id="txtNewShiiresakiCode_FoodInfo_IdSelect"  value="selNewShiiresakiCode_FoodInfo">
				<input type="hidden" aspitignore="true" id="txtNewShiiresakiCode_FoodInfo_InitValue" value="<% = apstrNewShiiresakiCd_Aspit %>">
			</td>
			<td>
				<span id="txtNewShiiresakiCode_FoodInfo_Label"></span>
				<select id="selNewShiiresakiCode_FoodInfo" style="display:none;width:100%">
					<option value=""></option>
				</select>
			</td>
		</tr>
		</table>
	</td>
    <%
    If aplngHacchuShiireStringKbn = P_CON_HACCHU_SIIRE_KUBUN_SIIRESAKI Then
    %>
	<td class="sub_cell_field cell_left" style="vertical-align:top; padding-top: 7px;">
		<% = cfHtmlEncode(apstrShohin_NewShiiresaki) %>
	</td>
    <%
    End If
    %>
</tr>
<tr>
	<td class="sub_cell_header cell_left">
		新発注先仕入先開始日
	</td>
	<td class="sub_cell_field cell_left">
		<input type="text" id="txtNewShiiresakiBeginDate_Y" class="txtNum4" maxlength="4" value="<% = Replace(cfYear(apstrNewShiiresakiBeginDate), "9999", "") %>"
		 style="vertical-align:middle;" />年
		<select id="selNewShiiresakiBeginDate_M">
			<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrNewShiiresakiBeginDate), "99") %>
		</select>月
		<select id="selNewShiiresakiBeginDate_D">
			<% Call csMakeNumberList(1, 31, 2, cfDay(apstrNewShiiresakiBeginDate), "99") %>
		</select>日
		<span id="idNewShiiresakiBeginDate_Weekday">　</span>
		<img name="imgNewShiiresakiBeginDate_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
	</td>
    <%
    If aplngHacchuShiireStringKbn = P_CON_HACCHU_SIIRE_KUBUN_SIIRESAKI Then
    %>
	<td class="sub_cell_field cell_left" style="vertical-align:top; padding-top: 7px;">
		<% = cfHtmlEncode(apstrShohin_NewShiiresakiBeginDate) %>
	</td>
    <%
    End If
    %>
</tr>
<tr>
	<td class="sub_cell_header cell_left">
		直倉区分
	</td>
	<td class="sub_cell_field cell_left">
		<select id="selChokuKuraKubun_FoodInfo">
			<option value="<% = P_CON_CHOKU_KURA_KUBUN_CHOKUSOU %>" <% = cfCompareToSelected(apintChokuKuraKubun, P_CON_CHOKU_KURA_KUBUN_CHOKUSOU) %>>直送</option>
			<option value="<% = P_CON_CHOKU_KURA_KUBUN_KURADASHI %>" <% = cfCompareToSelected(apintChokuKuraKubun, P_CON_CHOKU_KURA_KUBUN_KURADASHI) %>>倉出</option>
		</select>
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_left">
		検索用キーワード
	</td>
	<td class="sub_cell_field cell_left">
		<input type="text" id="txtKeyword_FoodInfo" class="txt_100per" maxlength="50"
		 value="<% = apstrKeyword %>" />
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_left">
		発注入力時備考
	</td>
	<td class="sub_cell_field cell_left">
		<input type="text" id="txtBikou_FoodInfo" class="txt_100per" maxlength="50"
		 value="<% = apstrBikou %>" />
	</td>
</tr>
<tr>
	<td class="sub_cell_header cell_left">
		取扱終了日
	</td>
	<td class="sub_cell_field cell_left">
		<select id="selDisconDate_Y">
			<% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apstrDisconDate), "9999") %>
		</select>年
		<select id="selDisconDate_M">
			<% Call csMakeNumberList(1, 12, 2, cfMonth(apstrDisconDate), "99") %>
		</select>月
		<select id="selDisconDate_D">
			<% Call csMakeNumberList(1, 31, 2, cfDay(apstrDisconDate), "99") %>
		</select>日
		<span id="idDisconDate_Weekday">　</span>
		<img name="imgDisconDate_Calender" src="<%= G_CON_IMG_CALENDER%>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
	</td>
</tr>
</table>
<% If apintSearchMode = P_CON_SEARCH_MODE_NEW Then %>
	<img src="<% = G_CON_IMG_BTN_SUB_TEMPSAVE %>" name="imgSave_FoodInfoLayer" class="img_button img_right" style="margin: 10px 10px 0px 0px;"
	 alt="一時保存" title="一時保存" />
<% Else %>
	<img src="<% = G_CON_IMG_BTN_SUB_UPDATE %>" name="imgUpdate_FoodInfoLayer" class="img_button img_right" style="margin: 10px 10px 0px 0px;"
	 alt="更新" title="更新" />
<% End If %>
<%
	'JavaScriptを出力
	Call asCreateJavascriptHtml_FoodInfo_Layer()
End Sub


Function afFormatShohin_NewShiiresakiBeginDate(ByVal vDate)
	If IsNull(vDate) Or vDate = "99999999" Then
		afFormatShohin_NewShiiresakiBeginDate = "&nbsp;"
	Else
		afFormatShohin_NewShiiresakiBeginDate = Mid(vDate, 1, 4) & "年" & Mid(vDate, 5, 2) & "月" & Mid(vDate, 7, 2) & "日"
	End If
End Function
%>
