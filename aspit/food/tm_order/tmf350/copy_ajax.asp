<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->
<!--#INCLUDE FILE="../tmf350/const.asp"-->
<!--#INCLUDE FILE="../tmf350/copy_html.asp"-->
<!--#INCLUDE FILE="../tmf350/copy_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : copy_ajax.asp
'*  機能概要    : 複写登録画面の再表示ajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************
	'■変数宣言
		
	Dim apTenpoListTbl()
	Dim apMotoListTbl()
	Dim apSakiListTbl()
	Dim apTuikaKensuListTbl
	Dim apSakujoKensuListTbl
	Dim apintHukusyaMotoTenpo	'複写元店舗
	Dim apintShiborikomi		'絞り込み条件
	Dim apstrHukusyaSakiTenpo	'複写先店舗
	DIm apstrHukusyaSakiTiku	'複写先地区
	Dim apstrHukusyaSakiGyoutai	'複写先業態
	Dim apintHyoujiJoken		'表示条件
	Dim apintResult				'SQL実行結果
	Dim apstrKitenDay			'起点日
	Dim apintModeFlug			'0:検索実行、1:更新
	Dim apintHukusyaKensu		'複写先表示件数
	Dim apstrTenpoCdList		'複写先表示店舗CD
	Dim apstrSentakuList		'表示複写選択

	Dim apTenpoSentaku
	
	'POSTされた値を取得
	On Error Resume Next
	Set objBASP 				= Server.CreateObject("BASP21")
	apstrLogName     			= cfRequestToCStr("strLogName")
	apintHukusyaMotoTenpo		= cfRequestToCInt("intHukusyaMotoTenpo", 0)
	apintShiborikomi			= cfRequestToCInt("intShiborikomi", 0)
	apstrHukusyaSakiTenpo		= cfRequestToCStr("strHukusyaSakiTenpo")
	apstrHukusyaSakiTiku		= cfRequestToCStr("strHukusyaSakiTiku")
	apstrHukusyaSakiGyoutai		= cfRequestToCStr("strHukusyaSakiGyoutai")
	apintHyoujiJoken			= cfRequestToCInt("intHyoujiJoken", 0)
	apstrKitenDay				= cfRequestToCStr("strKitenDay")
	apintModeFlug       		= cfRequestToCInt("intModeFlug", 0)	
	apintHukusyaKensu 			= cfRequestToCInt("intHukusyaKensu", 0)
	apstrTenpoCdList			= cfRequestToCStr("strTenpoCdList")
	apstrSentakuList			= cfRequestToCStr("strSentakuList")
	Set objBASP = Nothing
	On Error GoTo 0
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	
	Select Case apintModeFlug
	Case 0	'◆◆検索実行ボタン押下時◆◆
	
		If Left(apstrHukusyaSakiTenpo,1) = "0" Then
			apTenpoSentaku = 0
		Else
			apTenpoSentaku = 1
		End If
		
		If Not(afHyouji_Tenpo_Moto()) Then      	'複写元店舗CD取得
	   		Call asSetErrResult()	
		End If
		
		If Not(afHukusyaMoto_Search()) Then      	'複写元
	   		Call asSetErrResult()	
		End If
	
		
		If Not(afHyouji_Tenpo_Saki()) Then      '複写先店舗CD取得
	   		Call asSetErrResult()	
		End If
			
		If apintShiborikomi = 1 Then
			apstrHukusyaSakiTiku 	 	= split(apstrHukusyaSakiTiku,",")		        
	   		apstrHukusyaSakiGyoutai 	= split(apstrHukusyaSakiGyoutai,",")
		End If

		If Not(afHukusyaSaki_Search()) Then     	'複写先
	   		Call asSetErrResult()	
		End If
	
		If Not(afHukusyaSaki_Kensu()) Then      	'複写先追加・削除予定件数取得
	   		Call asSetErrResult()	
		End If
		
		Response.Clear()
		Call asCreateHtml_Meisai_Search()			'明細表示
	
	Case 1	'◆◆更新ボタン押下時◆◆
		'WK更新対象データを配列に変換
		apstrTenpoCdList 	 = split(apstrTenpoCdList,",")		        
		apstrSentakuList 	 = split(apstrSentakuList,",")

		 '▼▼▼トランザクション開始▼▼▼
		objConn.BeginTrans
		If Not(afMeisai_Backup()) Then      	'複写先データのバックアップ
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			Call asSetErrResult()	
		End If
		'***** ｺﾐｯﾄ *****
		objConn.CommitTrans
		'▲▲▲トランザクション終了▲▲▲
		
		 '▼▼▼トランザクション開始▼▼▼
		objConn.BeginTrans
		If Not(afHukusyasaki_Delete()) Then     '既存データの削除
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
	   		Call asSetErrResult()	
		End If
		'***** ｺﾐｯﾄ *****
		objConn.CommitTrans
		'▲▲▲トランザクション終了▲▲▲
		
		 '▼▼▼トランザクション開始▼▼▼
		objConn.BeginTrans
		If Not(afHukusya()) Then      			'複写元データを複写先へ登録
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
	   		Call asSetErrResult()	
		End If
		'***** ｺﾐｯﾄ *****
		objConn.CommitTrans
		'▲▲▲トランザクション終了▲▲▲
	End Select

	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
%>

<%
Sub asSetErrResult()
'************************************************************************
'*  関数名　　: Sub asSetErrResult()
'*  機能概要　: エラー時の画面表示セット
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************

	Select Case apintResult
	Case SQL_NG 'エラー発生
		Response.Clear()
		Response.Write("err")
		Call cfCloseDatabase
		Response.End
	Case SQL_DATA_NONE,SQL_DATA_DEL  '検索結果無し
		Response.Clear()
		Response.Write("data_none")
		Call cfCloseDatabase
		Response.End
	End Select

End Sub
%>

<%
function afHyouji_Tenpo_Moto()
'************************************************************************
'*  関数名      : function afHyouji_Tenpo_Moto()
'*  機能概要    : 複写元店舗CD取得
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************	

	afHyouji_Tenpo_Moto = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql

	Set xParameterList = New ParameterList
	xParameterList.Clear()

    xSql = ""
    xSql = xSql & "SELECT"
	xSql = xSql & " 	 WK_店舗.店舗CD"
	xSql = xSql & "		,[M_店舗].[店舗名称]"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apintHukusyaMotoTenpo, xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " ON 	WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"

	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apTenpoListTbl, "afHyouji_Tenpo_Moto(copy_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	
	If apintResult = SQL_NG or apintResult = SQL_DATA_NONE Then	
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	afHyouji_Tenpo_Moto = true

End function
%>

<%
function afHyouji_Tenpo_Saki()
'************************************************************************
'*  関数名      : function afHyouji_Tenpo_Saki()
'*  機能概要    : 複写先店舗コード取得
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************	

	afHyouji_Tenpo_Saki = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql

	Set xParameterList = New ParameterList
	xParameterList.Clear()
	
    xSql = ""
    xSql = xSql & "SELECT"
	xSql = xSql & " 	 WK_店舗.店舗CD"
	xSql = xSql & "		,[M_店舗].[店舗名称]"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	If apintShiborikomi = 0 Then
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, apstrHukusyaSakiTenpo, xParameterList)
	Else
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, "0", xParameterList)
	End If
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " ON  WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"

	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apTenpoListTbl, "afHyouji_Tenpo_Saki(copy_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	If apintResult = SQL_NG or apintResult = SQL_DATA_NONE Then	
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	afHyouji_Tenpo_Saki = true
End function
%>


<%
function afHukusyaMoto_Search()
'************************************************************************
'*  関数名      : function afHukusyaMoto_Search()
'*  機能概要    : 複写元紐付いている仕入先件数取得
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************	

	afHukusyaMoto_Search = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql

	Set xParameterList = New ParameterList
	xParameterList.Clear()

    xSql = ""
    xSql = xSql & "SELECT"
	xSql = xSql & "      M_店舗.店舗CD"
	xSql = xSql & "		,M_店舗.店舗名称"
	xSql = xSql & "		,IsNull(TMP_店舗仕入先選択.設定件数,0) "
	xSql = xSql & " FROM M_店舗"
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " 		(SELECT 企業CD,店舗CD,COUNT(仕入先CD) 設定件数 "
	xSql = xSql & "			   FROM M_店舗仕入先選択 "
	xSql = xSql & "			  WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "			GROUP BY 企業CD,店舗CD "
	xSql = xSql & "									)TMP_店舗仕入先選択 "
	xSql = xSql & "	ON  M_店舗.企業CD = TMP_店舗仕入先選択.企業CD "
	xSql = xSql & "	AND M_店舗.店舗CD = TMP_店舗仕入先選択.店舗CD "
	
	xSql = xSql & " WHERE M_店舗.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " AND   M_店舗.店舗CD = ? "
		Call xParameterList.AddNumeric(apTenpoListTbl(P_CON_SELECT_TENPO_CD,P_CON_FIRST_DATE), 4, 0)

	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apMotoListTbl, "afHukusyaMoto_Search(copy_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	If apintResult = SQL_NG or apintResult = SQL_DATA_NONE Then	
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	afHukusyaMoto_Search = true
End function
%>

<%
function afHukusyaSaki_Search()
'************************************************************************
'*  関数名      : function afHukusyaSaki_Search()
'*  機能概要    : 複写先現行登録件数取得
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************	

	afHukusyaSaki_Search = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xIdx
	Dim xPara

	Set xParameterList = New ParameterList
	xParameterList.Clear()

    xSql = ""
    xSql = xSql & "SELECT"
	xSql = xSql & "      M_店舗.店舗CD"
	xSql = xSql & "		,M_店舗.店舗名称"
	xSql = xSql & "		,IsNull(TMP_店舗仕入先選択.設定件数,0) "
	xSql = xSql & "     ,削除否対象.企業CD "
	xSql = xSql & " FROM M_店舗"
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " 		(SELECT 企業CD,店舗CD,COUNT(仕入先CD) 設定件数 "
	xSql = xSql & "			   FROM M_店舗仕入先選択 "
	xSql = xSql & "			  WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "			GROUP BY 企業CD,店舗CD "
	xSql = xSql & "									)TMP_店舗仕入先選択 "
	xSql = xSql & "	ON  M_店舗.企業CD = TMP_店舗仕入先選択.企業CD "
	xSql = xSql & "	AND M_店舗.店舗CD = TMP_店舗仕入先選択.店舗CD "
	xSql = xSql & "  LEFT JOIN ( "
    xSql = xSql & "				SELECT "
    xSql = xSql & "					    企業CD "
    xSql = xSql & "					  , 店舗CD "
    xSql = xSql & "				FROM "
    xSql = xSql & "					  	S_仕入伝票HF "
    xSql = xSql & "				WHERE "
    xSql = xSql & "  					企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "  			GROUP BY "
	xSql = xSql & "  					企業CD "
    xSql = xSql & "  	 			  , 店舗CD "
    xSql = xSql & "			UNION "
    xSql = xSql & "				SELECT "
    xSql = xSql & "   				 	企業CD "
    xSql = xSql & "  				  , 店舗CD "
    xSql = xSql & "				FROM "
    xSql = xSql & "  					H_発注F "
    xSql = xSql & "				WHERE "
    xSql = xSql & "  					企業CD = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "  			GROUP BY "
	xSql = xSql & "  					企業CD "
    xSql = xSql & "  				  , 店舗CD "
  	xSql = xSql & "									) 削除否対象 "
    xSql = xSql & "ON  TMP_店舗仕入先選択.企業CD = 削除否対象.企業CD "
    xSql = xSql & "AND TMP_店舗仕入先選択.店舗CD = 削除否対象.店舗CD "
	xSql = xSql & " WHERE M_店舗.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " AND   M_店舗.店舗CD <> ? "
		Call xParameterList.AddNumeric(apMotoListTbl( P_CON_SELECT_TENPO_CD,P_CON_FIRST_DATE), 4, 0)

	'◆◆店舗先コード◆◆
	xPara = ""
	For xIdx = 0 To ubound(apTenpoListTbl, 2)
	    If (xIdx = 0) Then
	        xPara = "?"
	    Else
	        xPara = xPara & ",?"
	    End If
	    Call xParameterList.AddNumeric(apTenpoListTbl(P_CON_SELECT_TENPO_CD,xIdx), 4, 0)
	Next
	xSql = xSql & " AND M_店舗.店舗CD In (" & xPara & ")"		
	
	If apintShiborikomi = 1 Then
		'◆◆地区コード◆◆
		If apstrHukusyaSakiTiku(P_CON_FIRST_DATE) <> 0 Then
		xPara = ""
			For xIdx = 0 To ubound(apstrHukusyaSakiTiku)
			    If (xIdx = 0) Then
			        xPara = "?"
			    Else
			        xPara = xPara & ",?"
			    End If
			    Call xParameterList.AddNumeric(apstrHukusyaSakiTiku(xIdx), 4, 0)
			Next
			xSql = xSql & " AND (M_店舗.地区CD IN (" & xPara & ")"
		End If
		'◆◆業態コード◆◆
		If apstrHukusyaSakiGyoutai(P_CON_FIRST_DATE) <> 0 Then
		xPara = ""
			For xIdx = 0 To ubound(apstrHukusyaSakiGyoutai)
			    If (xIdx = 0) Then
			        xPara = "?"
			    Else
			        xPara = xPara & ",?"
			    End If
			    Call xParameterList.AddNumeric(apstrHukusyaSakiGyoutai(xIdx), 4, 0)
			Next
			If apstrHukusyaSakiTiku(P_CON_FIRST_DATE) = 0 Then
				xSql = xSql & " AND M_店舗.業態CD IN (" & xPara & ")"
			Else
				xSql = xSql & " OR M_店舗.業態CD IN (" & xPara & ")"
			End If
		End If
		If apstrHukusyaSakiTiku(P_CON_FIRST_DATE) <> 0 Then
			xSql = xSql & ")"
		End If
	End If
	
	If apintHyoujiJoken = 0 Then
	
	xSql = xSql & " AND IsNull(TMP_店舗仕入先選択.設定件数,0) = 0 "
	End If

	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apSakiListTbl, "afHukusyaSaki_Search(copy_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	If apintResult = SQL_NG or apintResult = SQL_DATA_NONE Then	
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	afHukusyaSaki_Search = true

End function
%>

<%
function afHukusyaSaki_Kensu()
'************************************************************************
'*  関数名      : function afHukusyaSaki_Kensu()
'*  機能概要    : 複写先複写後追加/削除予定件数
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************	

	afHukusyaSaki_Kensu = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xIdx
	Dim xKensuListTbl()
	Dim xPara
	
	Set xParameterList = New ParameterList
	
	For xIdx = 0 To ubound(apSakiListTbl, 2)
	xParameterList.Clear()

    xSql = ""
    xSql = xSql & "SELECT"
	xSql = xSql & "      追加予定件数.件数"
	xSql = xSql & "		,削除予定件数.件数"
	xSql = xSql & " FROM "
	xSql = xSql & "		(SELECT COUNT(*) AS 件数 "
	xSql = xSql & "		 FROM "
	xSql = xSql & " 		(SELECT 企業CD,仕入先CD "
	xSql = xSql & "			   FROM M_店舗仕入先選択 "
	xSql = xSql & "			  WHERE M_店舗仕入先選択.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "			    AND M_店舗仕入先選択.店舗CD = ? "
		Call xParameterList.AddNumeric(apMotoListTbl( P_CON_SELECT_TENPO_CD,P_CON_FIRST_DATE), 4, 0)
	xSql = xSql & "				EXCEPT "
	xSql = xSql & "			 		SELECT 企業CD "
	xSql = xSql & "			    		  ,仕入先CD "
	xSql = xSql & "					FROM 	M_店舗仕入先選択 "
	xSql = xSql & "					WHERE	M_店舗仕入先選択.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "					AND 	M_店舗仕入先選択.店舗CD = ? "
		Call xParameterList.AddNumeric(apSakiListTbl( P_CON_SELECT_TENPO_CD,xIdx), 4, 0)
	xSql = xSql & "													) TMP_差集合 "
	xSql = xSql & "																) 追加予定件数, "
	xSql = xSql & "			(SELECT COUNT(*) AS 件数 "
	xSql = xSql & "			   FROM "
	xSql = xSql & "					(SELECT 企業CD "
	xSql = xSql & "					       ,仕入先CD "
	xSql = xSql & "					  FROM 	M_店舗仕入先選択 "
	xSql = xSql & "				 	  WHERE	M_店舗仕入先選択.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "					  AND   M_店舗仕入先選択.店舗CD = ? "
		Call xParameterList.AddNumeric(apSakiListTbl(P_CON_SELECT_TENPO_CD,xIdx), 4, 0)
	xSql = xSql & "					  EXCEPT "
	xSql = xSql & "						SELECT 企業CD "
	xSql = xSql & "							  ,仕入先CD "
	xSql = xSql & "						FROM M_店舗仕入先選択 "
	xSql = xSql & "						WHERE M_店舗仕入先選択.企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "						AND M_店舗仕入先選択.店舗CD = ? "
		Call xParameterList.AddNumeric(apMotoListTbl( P_CON_SELECT_TENPO_CD,P_CON_FIRST_DATE), 4, 0)
	xSql = xSql & "														) TMP_差集合 "
	xSql = xSql & "																	) 削除予定件数 "

	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xKensuListTbl, "afHukusyaSaki_Kensu(copy_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	If apintResult = SQL_NG or apintResult = SQL_DATA_NONE Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	If (xIdx = 0) Then
	    apSakujoKensuListTbl = xKensuListTbl( P_CON_SAKUJO_KENSU,P_CON_FIRST_DATE)
	    apTuikaKensuListTbl = xKensuListTbl( P_CON_TUIKA_KENSU,P_CON_FIRST_DATE)
	Else
		apSakujoKensuListTbl = apSakujoKensuListTbl & "," & xKensuListTbl( P_CON_SAKUJO_KENSU,P_CON_FIRST_DATE)
		apTuikaKensuListTbl = apTuikaKensuListTbl & "," & xKensuListTbl( P_CON_TUIKA_KENSU,P_CON_FIRST_DATE)
	End If
			    
	Next
	
	apSakujoKensuListTbl 	 = split(apSakujoKensuListTbl,",")		        
	apTuikaKensuListTbl 	 = split(apTuikaKensuListTbl,",")
	
	Set xParameterList = Nothing
	afHukusyaSaki_Kensu = true

End function
%>

<%
function afMeisai_Backup()
'************************************************************************
'*  関数名      : function afMeisai_Backup()
'*  機能概要    : 複写先データのバックアップ
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************	

	afMeisai_Backup = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate
	Dim xIdx
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()
	Set xParameterList = New ParameterList
	
	For xIdx = 0 To apintHukusyaKensu
	xParameterList.Clear()
	
	xSql = ""
    xSql = xSql & "insert into MK_店舗仕入先選択("
    xSql = xSql & "				 削除日時"
    xSql = xSql & "				,削除ユーザID"
    xSql = xSql & "				,企業CD"
    xSql = xSql & "				,店舗CD"
    xSql = xSql & "				,仕入先CD"
    xSql = xSql & "				,優先順位"
    xSql = xSql & "				,OB表改ページ有無"
    xSql = xSql & "				,OB表出力有無"
    xSql = xSql & "				,自動検品区分"
    xSql = xSql & "				,取引終了日"
    xSql = xSql & "				,ユーザID"
    xSql = xSql & "				,更新日付) "

	xSql = xSql & "SELECT "
	xSql = xSql & "			? "
		Call xParameterList.AddVarchar(xstrSysDate,19)
	xSql = xSql & "			,? "
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & "			,企業CD "
	xSql = xSql & "			,店舗CD "
	xSql = xSql & "			,仕入先CD "
	xSql = xSql & "			,優先順位 "
	xSql = xSql & "			,OB表改ページ有無 "
	xSql = xSql & "			,OB表出力有無 "
	xSql = xSql & "			,自動検品区分 "
	xSql = xSql & "			,取引終了日 "
	xSql = xSql & "			,ユーザID "
	xSql = xSql & "			,更新日付 "
	xSql = xSql & "FROM "
	xSql = xSql & "		M_店舗仕入先選択 "
	xSql = xSql & "WHERE "
	xSql = xSql & "		企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " AND 店舗CD = ? "
		Call xParameterList.AddNumeric(apstrTenpoCdList(xIdx), 4, 0)

	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afMeisai_Backup(copy_ajax.asp)", apstrLogName, apblnConst_DebugMode)) Then
		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		Exit function
	Else
		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xListCnt)
	End If
	
	Next
	Set xParameterList = Nothing   
	afMeisai_Backup = true

End function
%>

<%
function afHukusyasaki_Delete()
'************************************************************************
'*  関数名      : function afHukusyasaki_Delete()
'*  機能概要    : 変更データの削除
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************	

	afHukusyasaki_Delete = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate
	Dim xIdx

	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()
	Set xParameterList = New ParameterList

	For xIdx = 0 To apintHukusyaKensu
		xParameterList.Clear()
		If apstrSentakuList(xIdx) = 1 Then
			xSql = ""
    		xSql = xSql & "DELETE FROM M_店舗仕入先選択 "
			xSql = xSql & "WHERE "
			xSql = xSql & "		企業CD = ? "
				Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
			xSql = xSql & " AND 店舗CD = ? "
				Call xParameterList.AddNumeric(apstrTenpoCdList(xIdx), 4, 0)
		
			If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afHukusyasaki_Delete(copy_ajax.asp)", apstrLogName, apblnConst_DebugMode)) Then
				call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
				Set xParameterList = Nothing   
				apintResult = SQL_NG
				Exit function
			Else
				call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xListCnt)
			End If
		End If
	Next
	Set xParameterList = Nothing   
	afHukusyasaki_Delete = true

End function
%>


<%
function afHukusya()
'************************************************************************
'*  関数名      : function afHukusya()
'*  機能概要    : 複写処理
'*  引数        : なし
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'************************************************************************	

	afHukusya = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate
	Dim xIdx

	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()
	Set xParameterList = New ParameterList
	
	For xIdx = 0 To apintHukusyaKensu
		xParameterList.Clear()
		If apstrSentakuList(xIdx) = 1 Then
	
			xSql = ""
    		xSql = xSql & "insert into M_店舗仕入先選択("
    		xSql = xSql & "				 企業CD"
    		xSql = xSql & "				,店舗CD"
    		xSql = xSql & "				,仕入先CD"
    		xSql = xSql & "				,優先順位"
		    xSql = xSql & "				,OB表改ページ有無"
		    xSql = xSql & "				,OB表出力有無"
		    xSql = xSql & "				,自動検品区分"
		    xSql = xSql & "				,取引終了日"
		    xSql = xSql & "				,ユーザID"
		    xSql = xSql & "				,更新日付) "

			xSql = xSql & "SELECT "
			xSql = xSql & "			企業CD "
			xSql = xSql & "			,? "
				Call xParameterList.AddNumeric(apstrTenpoCdList(xIdx), 4, 0)
			xSql = xSql & "			,仕入先CD "
			xSql = xSql & "			,優先順位 "
			xSql = xSql & "			,OB表改ページ有無 "
			xSql = xSql & "			,OB表出力有無 "
			xSql = xSql & "			,自動検品区分 "
			xSql = xSql & "			,取引終了日 "
			xSql = xSql & "			,? "
				Call xParameterList.AddVarchar(apstrLogonUserId, 8)
			xSql = xSql & "			,? "
				Call xParameterList.AddVarchar(xstrSysDate, 19)
			xSql = xSql & "FROM "
			xSql = xSql & "		M_店舗仕入先選択 "
			xSql = xSql & "WHERE "
			xSql = xSql & "		企業CD = ? "
				Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
			xSql = xSql & " AND 店舗CD = ? "
				Call xParameterList.AddNumeric(apintHukusyaMotoTenpo, 4, 0)

			If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afHukusya(copy_ajax.asp)", apstrLogName, apblnConst_DebugMode)) Then
				call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
				Set xParameterList = Nothing   
				apintResult = SQL_NG
				Exit function
			Else
				call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xListCnt)
			End If
		End If
	Next
	Set xParameterList = Nothing   
	afHukusya = true
End function
%>


<%
Sub asCreateHtml_Meisai_Search()
'************************************************************************
'*明細表示
'************************************************************************	

'検索処理結果HTMLを作成
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"

Dim xIdx
%>

<div id="divMeisaiMain" class="divMeisaiMain">
<form name="frmMeisai" id="idFrmMeisai">
<table width = "100%">
	<tr><td class="cell_center">
		<table class="tbl_radius tbl_shadow tbl_border" style="width:600px;">
			<colgroup>
				<col width="80px">
				<col width="200px">
				<col width="150px">
				<col width="100px">
			</colgroup>
			<tr>
				<td class="cell_header cell_center"  colspan="4">
					複写元
				</td>
			</tr>
			<tr>
				<td class="cell_header cell_center">
					店舗名
				</td>
				<td class="cell_field cell_left">
					<%=apMotoListTbl(P_CON_SELECT_TENPO_NM,P_CON_FIRST_DATE)%>
				</td>
				<td class="cell_header cell_center">
					紐付いている仕入先件数
				</td>
				<td class="cell_field cell_center">
					<%=apMotoListTbl( P_CON_HIMO_SHIIRESAKI_CD,P_CON_FIRST_DATE)%>
				</td>
			</tr>
		</table>
	</td></tr>
	<tr><td class="cell_center">
		<img src="<% = P_CON_IMG_ARROW %>">
	</td></tr>
	<tr><td class="cell_center">
		<table class="tbl_radius tbl_shadow tbl_border" style="width:800px;">
			<colgroup>
				<col width="60px">
				<col width="240px">
				<col width="80px">
				<col width="130px">
				<col width="130px">
				<col width="60px">
			</colgroup>
			<tr>
				<td class="cell_header cell_center"  colspan="6">
					複写先
				</td>
			</tr>
			<tr>
				<td class="cell_header cell_center">
					店舗コード
				</td>
				<td class="cell_header cell_center">
					店舗名
				</td>
				<td class="cell_header cell_center">
					現行登録件数
				</td>
				<td class="cell_header cell_center">
					複写後追加予定件数
				</td>
				<td class="cell_header cell_center">
					複写後予定削除件数
				</td>
				<td class="cell_header cell_center">
					複写選択
				</td>
			</tr>
			<%For xIdx = 0 To ubound(apSakiListTbl, 2)%>
			<tr>
				<td class="cell_field cell_right">
					<%=apSakiListTbl( P_CON_SELECT_TENPO_CD,xIdx)%>
				</td>
				<td class="cell_field cell_left">
					<%=apSakiListTbl(P_CON_SELECT_TENPO_NM,xIdx)%>
				</td>
				<td class="cell_field cell_center">
					<%=apSakiListTbl( P_CON_HIMO_SHIIRESAKI_CD,xIdx)%>
				</td>
				<td class="cell_field cell_center">
					<%=apTuikaKensuListTbl(xIdx)%>
				</td>
				<td class="cell_field cell_center">
					<%=apSakujoKensuListTbl(xIdx)%>
				</td>
				<td class="cell_field cell_center">
				<%If IsNull(apSakiListTbl( P_CON_SAKUZYOHITAISYOU,xIdx)) Then %>
					<input type="checkbox" id="chkSentaku_<% = xIdx %>" class="chkSentaku_Flg" <% = cfCompareToChecked(apTenpoSentaku, 1) %>/>
				<%Else%>
					<input type="checkbox" id="chkSentaku_<% = xIdx %>" class="chkSentaku_Flg" disabled="disabled"/>
				<%End If%>
				</td>
			</tr>
			<input type="hidden" id="hidHukusyaSaki_<% = xIdx %>" value="<%= apSakiListTbl( P_CON_SELECT_TENPO_CD,xIdx)%>" />
			<%Next%>
			<input type="hidden" id="hidHukusyaMoto" value="<%=apMotoListTbl( P_CON_SELECT_TENPO_CD,P_CON_FIRST_DATE)%>" />
			<input type="hidden" id="hidHukusyaKensu" value="<%= ubound(apSakiListTbl, 2)%>" />
		</table>
	</td></tr>
</table>
</form>
</div>
<%
End Sub
%>
