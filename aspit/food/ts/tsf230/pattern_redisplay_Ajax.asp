<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->

<!--#INCLUDE FILE="../tsf230/common_vbs.asp"-->
<!--#INCLUDE FILE="../tsf230/common_js.asp"-->

<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->


<!--#INCLUDE FILE="../defaultConnection.asp"-->


<%
'************************************************************************
'*  ファイル名  : meisai_ajax_redisplay.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.12.3 新規作成 by 末永
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************
	Dim apRequestDataMap
	Set apRequestDataMap = New RequestDataMap
	Dim apstrLogName
	Dim apstrKitenDay
	Dim apintResultCode
	Dim apintPatternCd
	Dim aplngKigyoCd
	Dim apintKeihiKbnFlg 
	Dim apintShiiresakiFlg
	Dim apintFcOwnerFlg 
	Dim apintTenpoFlg
	Dim aparrJokenTbl()
    Dim apintSeikyusyoSystemSyoninzumiDataTyusyutsuHyoziFlg
    Dim xLogonKigyoCd
	
	apstrLogName = SESSION("PROCID")
	apstrKitenDay = apRequestDataMap.GetStr("strKitenDay")
	aplngKigyoCd = apRequestDataMap.GetLng("lngKigyoCd",0)
	apintPatternCd = apRequestDataMap.GetInt("intPatternCd",0)
	apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    'パラメータ取得
    xLogonKigyoCd		= Session("wk_ComCd") 'ログオン企業CD
	
	

	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	

    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_registLayer()	

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Call asCreateJSON()
    Set apRequestDataMap = Nothing

Sub asMain_registLayer()
'************************************************************************
'*  関数名      : Sub asMain_registLayer()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************
    
    '--------------------------------------------------------
    ' データ取得処理が何かあれば
    '--------------------------------------------------------
    'とりあえずエラー判定入れておく
    If apRequestDataMap.GetBool("blnIsError") Then
        apintResultCode = G_CON_RESULT_CODE_NG
    End If

    '--------------------------------------------------------
    ' 画面制御用のフラグを取得
    '--------------------------------------------------------
	If Not afGetControlFlg() Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If

    '--------------------------------------------------------
    ' M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ、M_ﾒﾆｭｰ管理、M_ユーザより必要情報を取得
    '--------------------------------------------------------
	If Not afGetModuleUserKigyo() Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If
    
    '--------------------------------------------------------
    ' 検索条件を取得
    '--------------------------------------------------------
	If Not afGetKensakuJoken() Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Sub
	End If

End Sub

Function afGetControlFlg()
'************************************************************************
'*  関数名      : Sub afGetControlFlg()
'*  機能概要    : 選択DLパターンの画面制御ﾌﾗｸﾞを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.6.18 新規作成 by 末永
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************
	Dim xSql 
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()

	afGetControlFlg = False
	
	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " 経費区分表示ﾌﾗｸﾞ"
	xSql = xSql & ",仕入先表示ﾌﾗｸﾞ"
	xSql = xSql & ",FC企業表示ﾌﾗｸﾞ"
	xSql = xSql & ",店舗表示ﾌﾗｸﾞ"
    xSql = xSql & ",請求書ｼｽﾃﾑ承認済ﾃﾞｰﾀ抽出表示ﾌﾗｸﾞ"
	xSql = xSql & " FROM M_会計連携DLﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE 企業CD = ?"
	xSql = xSql & " AND ﾊﾟﾀｰﾝCD = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd,8,0)   '企業CD
	Call xParameterList.AddNumeric(apintPatternCd,4,0)	'ﾊﾟﾀｰﾝCD
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetControlFlg(afGetControlFlg.asp)", apstrLogName, apblnDegugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	Case SQL_DATA_NONE
		apintKeihiKbnFlg = 0
		apintShiiresakiFlg = 0 
		apintFcOwnerFlg = 0
		apintTenpoFlg = 0
        apintSeikyusyoSystemSyoninzumiDataTyusyutsuHyoziFlg = 0
	Case Else
		'SQL_SUCCESS
		apintKeihiKbnFlg = xTempTbl(0,0)
		apintShiiresakiFlg = xTempTbl(1,0)
		apintFcOwnerFlg = xTempTbl(2,0)
		apintTenpoFlg = xTempTbl(3,0)
        apintSeikyusyoSystemSyoninzumiDataTyusyutsuHyoziFlg = xTempTbl(4,0)
	End Select
	
	Set xParameterList = Nothing
	

	afGetControlFlg = True

End Function

Function afGetModuleUserKigyo()
'************************************************************************
'*  関数名      : Function afGetModuleUserKigyo
'*  機能概要    : M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ、M_ﾒﾆｭｰ管理、M_ユーザより必要情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetModuleUserKigyo = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT COUNT(*) FROM [M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ] WITH(NOLOCK) " 
    xSql = xSql & " LEFT JOIN [M_ﾒﾆｭｰ管理] ON [M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ].[ﾒﾆｭｰ番号] = [M_ﾒﾆｭｰ管理].[ﾒﾆｭｰ番号] "
    xSql = xSql & " LEFT JOIN [M_ユーザ]  ON [M_ﾒﾆｭｰ管理].[企業CD] = [M_ユーザ].[企業CD] AND [M_ﾒﾆｭｰ管理].[ﾕｰｻﾞID] = [M_ユーザ].[ﾕｰｻﾞID] "           
    xSql = xSql & " WHERE [M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ].[ｼｽﾃﾑID] = " & P_CON_SEIKYUSYSTEMMODULE 
    xSql = xSql & "   AND [M_ﾒﾆｭｰ管理].[企業CD] = ? "
    xSql = xSql & "   AND [M_ユーザ].[利用者区分] IN (3,4) "
    Call xParameterList.AddNumeric(xLogonKigyoCd,8,0)   '企業CD
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apModuleUserKigyo_Setting, "afGetModuleUserKigyo(pattern_redisplay_Ajax.asp)", apstrLogName, apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    
    Case SQL_DATA_NONE
        Erase apModuleUserKigyo_Setting
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
		apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetModuleUserKigyo = True
    
End Function

Function afGetKensakuJoken()
'************************************************************************
'*  関数名      : Sub afGetKensakuJoken()
'*  機能概要    : 選択DLパターンの検索条件を取得する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.6.18 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt

	afGetKensakuJoken = False

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " M_会計連携DLﾊﾟﾀｰﾝ.DLﾌｧｲﾙ名"
	xSql = xSql & ",M_会計連携DLﾊﾟﾀｰﾝ.圧縮形式"
	xSql = xSql & ",M_会計連携DLﾊﾟﾀｰﾝ抽出条件.経費区分"
	xSql = xSql & ",M_会計連携DLﾊﾟﾀｰﾝ抽出条件.対象仕入先選択区分"
	xSql = xSql & ",M_会計連携DLﾊﾟﾀｰﾝ抽出条件.対象FC企業選択区分"
	xSql = xSql & ",M_会計連携DLﾊﾟﾀｰﾝ抽出条件.対象店舗選択区分"
	xSql = xSql & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR(選択仕入先CD)),8) + ' '"
	xSql = xSql & "		FROM M_会計連携DLﾊﾟﾀｰﾝ対象仕入先"
	xSql = xSql & "		WHERE M_会計連携DLﾊﾟﾀｰﾝ対象仕入先.企業CD = M_会計連携DLﾊﾟﾀｰﾝ.企業CD"
	xSql = xSql & "		AND M_会計連携DLﾊﾟﾀｰﾝ対象仕入先.ﾊﾟﾀｰﾝCD = M_会計連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD FOR XML PATH(''))),' ', ',') AS 選択仕入先CD_CSV"
	'--- ｼﾞｰﾛｸﾞｵﾝ時
	If Right(Session("PROCID"), 1) = "1" Then
		xSql = xSql & ",REPLACE(RTRIM((SELECT LTRIM(STR(選択企業CD)) + ' '"
	Else
		xSql = xSql & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR(企業CD)),8) + RIGHT('00000000' + LTRIM(STR(選択企業CD)),8) + ' '"
	End If
	xSql = xSql & "		FROM M_会計連携DLﾊﾟﾀｰﾝ対象FC企業"
	xSql = xSql & "		WHERE M_会計連携DLﾊﾟﾀｰﾝ対象FC企業.企業CD = M_会計連携DLﾊﾟﾀｰﾝ.企業CD" 
	xSql = xSql & "		AND M_会計連携DLﾊﾟﾀｰﾝ対象FC企業.ﾊﾟﾀｰﾝCD = M_会計連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD FOR XML PATH(''))),' ', ',') AS 選択企業CD_CSV"
	xSql = xSql & ",REPLACE(RTRIM((SELECT LTRIM(STR(表示順)) + ' '"
	xSql = xSql & "		FROM M_会計連携DLﾊﾟﾀｰﾝ対象店舗"
	xSql = xSql & "		INNER JOIN"
	xSql = xSql & "		("
	xSql = xSql & cfGetTenpoSelectSqlSubQuery_Param(Right(Session("PROCID"),1), Session("wk_ComCd"), Session("LogonID"),xParameterList)
	xSql = xSql & "		) WK_店舗"
	xSql = xSql & "		ON M_会計連携DLﾊﾟﾀｰﾝ対象店舗.選択店舗CD = WK_店舗.店舗CD"
	xSql = xSql & "		WHERE M_会計連携DLﾊﾟﾀｰﾝ対象店舗.企業CD = M_会計連携DLﾊﾟﾀｰﾝ.企業CD" 
	xSql = xSql & "		AND M_会計連携DLﾊﾟﾀｰﾝ対象店舗.ﾊﾟﾀｰﾝCD = M_会計連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD FOR XML PATH(''))),' ', ',') AS 選択店舗CD_CSV"
	xSql = xSql & " FROM M_会計連携DLﾊﾟﾀｰﾝ"
	xSql = xSql & " LEFT JOIN M_会計連携DLﾊﾟﾀｰﾝ抽出条件"
	xSql = xSql & " ON M_会計連携DLﾊﾟﾀｰﾝ抽出条件.ﾊﾟﾀｰﾝCD = M_会計連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	xSql = xSql & " AND M_会計連携DLﾊﾟﾀｰﾝ抽出条件.企業CD = M_会計連携DLﾊﾟﾀｰﾝ.企業CD"
	xSql = xSql & " WHERE M_会計連携DLﾊﾟﾀｰﾝ.企業CD = ?"
	xSql = xSql & " AND M_会計連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = ?"
	xSql = xSql & ""


	Call xParameterList.AddNumeric(aplngKigyoCd,8,0)   '企業CD
	Call xParameterList.AddNumeric(apintPatternCd,4,0)	'ﾊﾟﾀｰﾝCD

	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, aparrJokenTbl, "afGetControlFlg(afGetControlFlg.asp)", apstrLogName, apblnDegugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		apintResultCode = G_CON_RESULT_CODE_NG		
		Exit Function
	Case SQL_DATA_NONE
		Set xParameterList = Nothing
		apintResultCode = G_CON_RESULT_CODE_NG
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	Set xParameterList = Nothing

	afGetKensakuJoken  = True

End Function

Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : DLパターンの検索条件を出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.6.18 新規作成 by 末永
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

	if apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
%>
{
 "intResultCode"			: <% cwStr(apintResultCode) %>
,"intKeihiKbnFlg"			: "<% cwStr(apintKeihiKbnFlg) %>"
,"intShiiresakiFlg"			: "<% cwStr(apintShiiresakiFlg) %>"
,"intFcOwnerFlg"			: "<% cwStr(apintFcOwnerFlg) %>"
,"intTenpoFlg"				: "<% cwStr(apintTenpoFlg) %>"
,"intSeikyusyoSystemSyoninzumiDataTyusyutsuHyoziFlg" : "<% cwStr(apintSeikyusyoSystemSyoninzumiDataTyusyutsuHyoziFlg) %>"
,"intModuleUserKigyo_Setting": "<% cwStr(apModuleUserKigyo_Setting) %>"
,"strDLFileName"			: "<% cwStr(aparrJokenTbl(0,0)) %>"
,"intAsshukuKbn"			: "<% cwStr(cfNullToDefault(cfIIf(aparrJokenTbl(1,0) = "2","3",aparrJokenTbl(1,0)),"3")) %>"
,"intKeihiKbn"				: "<% cwStr(cfNullToDefault(aparrJokenTbl(2,0),"9")) %>"
,"intSelectKbn_Shiiresaki"	: "<% cwStr(cfNullToDefault(aparrJokenTbl(3,0),"0")) %>"
,"intSelectKbn_FcOwner"		: "<% cwStr(cfNullToDefault(aparrJokenTbl(4,0),"0")) %>"
,"intSelectKbn_Tenpo"		: "<% cwStr(cfNullToDefault(aparrJokenTbl(5,0),"0")) %>"
,"strShiiresakiCdList"		: "<% cwStr(cfNullToDefault(aparrJokenTbl(6,0),"0")) %>"
,"strFcOwnerCdList"			: "<% cwStr(cfNullToDefault(aparrJokenTbl(7,0),"0")) %>"
,"strTenpoCdList"			: "<% cwStr(cfNullToDefault(aparrJokenTbl(8,0),"0")) %>"
,"intReturnFlg"				: "<% cwStr(apRequestDataMap.GetInt("intReturnFlg",0)) %>"
}
<%
	Else
%>
{
 "intResultCode"			: <% cwStr(apintResultCode) %>
}
<%
	End If
End Sub
%>

 