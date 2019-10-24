<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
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
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../tmr270/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : title_ajax_selectbox.asp
'*  機能概要    : タイトルセレクトボックスの中身作成処理
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
	'■変数宣言
	Dim apintResult

	Dim xlngKigyoCode   '選択企業コード	
	Dim xintFcMode      'FCモード
	
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	
	Dim apKigyoList()
	Dim apKigyoCount
	
	'POSTされた値を取得
On Error Resume Next
	apstrLogName    = cfRequestToCStr("strLogName")
	xlngKigyoCode   = cfRequestToCLng("lngKigyoCode",0)
	xintFcMode      = cfRequestToCInt("intFcMode",0)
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
	Call asMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintResult
	Case P_CON_MEISAI_KENSAKU_ERROR		'エラー発生
		Response.Write("err")
	Case P_CON_MEISAI_KENSAKU_NONE		'検索結果無し
		Response.Write("data_none")
	Case Else	'検索成功
		Call asCreateHtml_TitleBox()
	End Select
	
'************************************************************************
'*  関数名　　: Sub asMain()
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : Rev 14.4.24 新規作成 by 原田
'************************************************************************
Sub asMain()
    
    '--------------------------------------------------------
	' タイトル取得
	'--------------------------------------------------------
	'①FCジー,FCザーの場合
	If xintFcMode = G_CON_FC_MODE_SEE OR xintFcMode = G_CON_FC_MODE_SER Then   
	    If Not cfGetTitle2() Then
		    Exit Sub
	    End If
	End If
	
	'②仕入先の場合
	If apstrComType = CON_SIIRE Then	
	    If Not cfGetTitle4() Then
             Exit Sub
        End If
	End If
	
End Sub

Function cfGetTitle2()
'************************************************************************
'*  関数名      : Sub cfGetTitle2() 
'*  機能概要    : タイトルのセレクト情報取得
'*  引数        : 選択企業CD
'*  備考        : ログインユーザが「FCジー」「FCザー」の場合
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
    Dim xParameterList
    Dim xSql
    
    cfGetTitle2 = false
    
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " RIGHT('00000000'+CONVERT(VARCHAR,企業CD),8) + RIGHT('0000'+CONVERT(VARCHAR,ﾀｲﾄﾙCD),4)" 
	xSql = xSql & " ,[ﾀｲﾄﾙCD] "
	xSql = xSql & " ,[ﾀｲﾄﾙ略称] "
	xSql = xSql & " FROM [M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ] "
	xSql = xSql & " WHERE [企業CD] = ? "
	xSql = xSql & " GROUP BY [企業CD],[ﾀｲﾄﾙCD],[ﾀｲﾄﾙ略称] "
	xSql = xSql & " ORDER BY [ﾀｲﾄﾙCD] "
	Call xParameterList.AddNumeric(xlngKigyoCode, 8, 0)			'選択企業CD:Numeric(8, 0)
	
	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, apKigyoCount, apKigyoList, "cfGetTitle2(meisai_js.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apintResult
	Case SQL_NG, SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		cfGetTitle2 = True
	End Select
	Set xParameterList = Nothing	
End Function
%>

<%
Function cfGetTitle4()
'************************************************************************
'*  関数名      : Sub cfGetTitle4() 
'*  機能概要    : タイトルのセレクト情報取得
'*  引数        : 無し
'*  備考        : ログインユーザが「仕入先」の場合
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
    Dim xParameterList
    Dim xSql
    
    cfGetTitle4 = false
    
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & " SELECT "	
	xSql = xSql & " RIGHT('00000000'+CONVERT(VARCHAR,[M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ].[企業CD]),8) + RIGHT('0000'+CONVERT(VARCHAR,[M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ].[ﾀｲﾄﾙCD]),4)" 
	xSql = xSql & ",[M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ].[ﾀｲﾄﾙCD] "
	xSql = xSql & ",[M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ].[ﾀｲﾄﾙ略称] "
	xSql = xSql & " FROM [M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ] "
	xSql = xSql & " INNER JOIN ( "
	xSql = xSql & "     SELECT [企業CD] "
	xSql = xSql & "           ,[仕入先CD] "	
	xSql = xSql & "     FROM [M_企業仕入先] "
	xSql = xSql & "     WHERE [仕入先CD] = ? "
	xSql = xSql & "      AND  [企業CD] = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'ﾛｸﾞｲﾝ企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(xlngKigyoCode, 8, 0)			'選択企業CD:Numeric(8, 0)
	xSql = xSql & "     ) AS WK_仕入先"
	xSql = xSql & " ON [M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ].[企業CD] = [WK_仕入先].[企業CD]"
	xSql = xSql & " ORDER BY [M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ].[企業CD],[M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ].[ﾀｲﾄﾙCD] "
	
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apKigyoCount, apKigyoList, "cfGetTitle4(meisai_js.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG, SQL_DATA_NONE
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		cfGetTitle4 = True
	End Select
	Set xParameterList = Nothing	
End Function
%>

<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_TitleBox()
'************************************************************************
'*  関数名      : Sub asCreateHtml_TitleBox()
'*  機能概要    : タイトルリスト表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
	Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"	
%>

<select id="selTitleList" class="sel_100per" >
    <option value="0" selected>標準タイトル</option>
    <% call csMakeList(apKigyoList,0,2,null,false,apKigyoCount) %>
</select>

<%
End Sub
%>
