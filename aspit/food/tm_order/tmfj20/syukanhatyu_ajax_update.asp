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
<!--#INCLUDE FILE="../tmfj20/const.asp"-->
<!--#INCLUDE FILE="../tmfj20/syukanhatyu_html.asp"-->
<!--#INCLUDE FILE="../tmfj20/syukanhatyu_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : syukanhatyu_ajax_update.asp
'*  機能概要    : 発注入力項目制御設定画面の再表示ajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'************************************************************************
	'■変数宣言
	Dim apstrHyojijunList		//表示順、項目ID用配列変数
	Dim apintHyojunKoumokuFlug	//0:表示項目、1:標準表示項目
	Dim xstrMessage				//メッセージ用変数
	Dim xstrObSetteiCheck		//OB設定メッセージ
	Dim apintKoumokuOB_Flug 	//OB設定登録表示項目選択有無
	Dim apintResult				//SQL実行結果用変数
	
	'POSTされた値を取得
	apstrLogName				= cfRequestToCStr("strLogName")
	apstrHyojijunList			= cfRequestToCStr("strHyojijunList")
	apintHyojunKoumokuFlug		= cfRequestToCInt("intHyojunKoumokuFlug", 0)
	
	apintKoumokuOB_Flug = 0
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
	' 更新処理
	'--------------------------------------------------
	'M_企業別週間発注表示項目設定の削除
	'▼▼▼トランザクション開始▼▼▼
	objConn.BeginTrans
	If Not(afSyukanHyoujiKoumoku_Delete()) Then	
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
  		Call asSetErrResult()
	End If
	
	'表示項目設定を行った場合
	If apintHyojunKoumokuFlug = 0 Then
		apstrHyojijunList 	 = split(apstrHyojijunList,",")	
		'M_企業別週間発注表示項目設定の登録
		If Not(afSyukanHyoujiKoumoku_Touroku()) Then
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans	
  			Call asSetErrResult()
		End If
	End If
	'***** ｺﾐｯﾄ *****
	objConn.CommitTrans
	'▲▲▲トランザクション終了▲▲▲
	
	'OB設定が選択されているとき(メッセージ用)
	If apintKoumokuOB_Flug = 1 Then	
		If Not(afOBSettei_Check()) Then	'ＯＢ設定チェック
  			Call asSetErrResult()
		End If
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	xstrMessage = MSG_INF003 + xstrObSetteiCheck
	
	%>
	<input type="hidden" id="hidstrMessage"      value="<% = xstrMessage %>" />
	<%
	
	Sub asSetErrResult()
'************************************************************************
'*  関数名　　: Sub asSetErrResult()
'*  機能概要　: エラー時の画面表示セット
'*  引数　　　: 
'*  備考　　　:
'*  更新履歴  : Rev 13.10.25 新規作成 by 安田
'************************************************************************

	Select Case apintResult
	Case SQL_NG 'エラー発生
		Response.Clear()
		Response.Write("err")
		Response.End
	Case SQL_DATA_NONE,SQL_DATA_DEL  '検索結果無し
		Response.Clear()
		Response.Write("data_none")
		Response.End
	End Select

End Sub

function afSyukanHyoujiKoumoku_Delete()
'************************************************************************
'*  関数名      : function afSyukanHyoujiKoumoku_Delete
'*  機能概要    : M_企業別週間発注表示項目設定の削除
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'************************************************************************	
	
	afSyukanHyoujiKoumoku_Delete = false
	
	Dim xParameterList
	Dim xListCnt
	Dim xSql

	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " Delete From  M_企業別週間発注表示項目設定 "
	xSql = xSql & "		   Where 企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afSyukanHyoujiKoumoku_Delete(syukanhatyu_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		'DBアクセスエラー
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		exit function
	End If

	Set xParameterList = Nothing   
	afSyukanHyoujiKoumoku_Delete = true
End function




function afSyukanHyoujiKoumoku_Touroku()
'************************************************************************
'*  関数名      : function afSyukanHyoujiKoumoku_Touroku
'*  機能概要    : M_企業別週間発注表示項目設定の登録
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'************************************************************************	
	
	afSyukanHyoujiKoumoku_Touroku = false
	
	Dim xParameterList
	Dim xIdx
	Dim xListCnt
	Dim xSql
	Dim xstrSysDate
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()
	
	Set xParameterList = New ParameterList
	
	for xIdx = 0 to ubound(apstrHyojijunList, 1)
	xParameterList.Clear()

	xSql = ""
	xSql = xSql & " Insert into  M_企業別週間発注表示項目設定( "
	xSql = xSql & "				 企業CD "
	xSql = xSql & "				,項目ID "
	xSql = xSql & "				,表示順 "
	xSql = xSql & "				,ﾕｰｻﾞID "
	xSql = xSql & "				,更新日付) "
	xSql = xSql & "	values ( "
	xSql = xSql & "				? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "				, ? "
	    Call xParameterList.AddNumeric(right(apstrHyojijunList(xIdx),2), 2, 0)
	xSql = xSql & "				, ?  "
	    Call xParameterList.AddNumeric(cint(xIdx) + 1, 2, 0)
	xSql = xSql & "				, ?  "
	    Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & "				, ?  )"
	    Call xParameterList.AddVarchar(xstrSysDate, 19)

	If Not(cfExecSql_Param(xSql, xParameterList, xListCnt, "afSyukanHyoujiKoumoku_Touroku(syukanhatyu_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)) Then
		'DBアクセスエラー
		Set xParameterList = Nothing   
		apintResult = SQL_NG
		exit function
	End If
	
	If cint(right(apstrHyojijunList(xIdx),2)) = P_CON_SYUUKAN_KOUMOKU_ID_OB Then
		apintKoumokuOB_Flug = 1
	End If
	Next
	
	Set xParameterList = Nothing   
	afSyukanHyoujiKoumoku_Touroku = true
End function


function afOBSettei_Check()
'************************************************************************
'*  関数名      : function afOBSettei_Check() 
'*  機能概要    : OB設定内容のチェック
'*  引数        : 
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'************************************************************************

	afOBSettei_Check = false
	
	Dim xParameterList
	Dim xSql
	Dim xarrListCnt
	Dim xarrList()
	

	'パラメータのクリア
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " 	 ｵｰﾀﾞｰﾌﾞｯｸ設定有無 "
	xSql = xSql & " FROM M_発注ｺﾝﾄﾛｰﾙ "
	xSql = xSql & "	 WHERE 企業CD = ? "
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)

	'SQL実行
	apintResult = cfMkArraySearchData_Param(xSql, xParameterList, xarrListCnt, xarrList, "afOBSettei_Check(syukanhatyu_ajax_update.asp)", apstrLogName, apblnConst_DebugMode)
	Select Case apintResult
		Case SQL_NG
			Set xParameterList = Nothing 
			Exit Function
		Case SQL_DATA_NONE	'正常
			xstrObSetteiCheck = ""
		Case SQL_SUCCESS	'正常(言葉あり)
			If cint(xarrList(0,0)) = 0 Then
				xstrObSetteiCheck = "<br>発注基本設定で「ｵｰﾀﾞｰﾌﾞｯｸ設定は行わない」が選択されているため、OB設定は利用できません。"
			Else
				xstrObSetteiCheck = ""
			End If
	End Select
	Set xParameterList = Nothing 
	afOBSettei_Check = true
End function

%>
