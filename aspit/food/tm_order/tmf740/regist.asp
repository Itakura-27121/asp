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
<!--#INCLUDE FILE="../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf740/default_html.asp"-->
<!--#INCLUDE FILE="../tmf740/const.asp"-->

<% '変数宣言・値セット %>
<%
'************************************************************************
'*  ファイル名  : regist.asp
'*  機能概要    : 進捗率ダウンロード処理
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
	'■変数宣言
	Dim xResult			    '処理結果
    
    Dim xIdx
    Dim xSql
    Dim xParameterList
    Dim xTempCnt
    Dim xTempTbl()    
        
    Dim xlngKigyoCd         '選択企業コード
    Dim xintUnit            '発注分類設定単位
    Dim xstrTenpoCd         '選択店舗コード（複数カンマ区切り）    
    Dim xstrGyotaiCd        '選択業態コード（複数カンマ区切り）
    Dim xstrHacchuCd        '発注分類コード（複数カンマ区切り）
    Dim xArrIntTenpoCd      '選択店舗コード（配列）    
    Dim xArrIntGyotaiCd     '選択業態コード（配列）
    Dim xArrIntHacchuCd     '発注分類コード（配列）    
    Dim xintStatus          '登録状況
    
	'POSTされた値を取得
On Error Resume Next
	apstrLogName  = cfRequestToCStr("hidD_LogName")
	xstrKitenDay  = cfRequestToCStr("hidD_KitenDay")
	xlngKigyoCd   = cfRequestToCLng("hidD_SelectKigyo", 0)
	xintUnit      = cfRequestToCLng("hidD_Unit", 0)
	xstrTenpoCd   = cfRequestToCStr("hidD_Tenpo")
	xstrGyotaiCd  = cfRequestToCStr("hidD_Gyotai")
	xstrHacchuCd  = cfRequestToCStr("hidD_Hacchu")
On Error GoTo 0
	
	'配列化
	xArrIntTenpoCd  = Split(xstrTenpoCd, ",")
	xArrIntGyotaiCd = Split(xstrGyotaiCd, ",")
	xArrIntHacchuCd = Split(xstrHacchuCd, ",")
	
	'値セット
	apstrSessionID = session.SessionID		'ｾｯｼｮﾝID
	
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
	Call asMeisai_Search_ajaxMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' エラー処理
	'--------------------------------------------------------
	Response.Clear()
	If xResult = false Then
	    'エラー発生
		Response.Write(MSG_ERR001)
    End If
    
	Response.end
%>

<% 'メイン処理 %>
<%	
Sub asMeisai_Search_ajaxMain()
'************************************************************************
'*  関数名　　: Sub asMeisai_Search_ajaxMain()
'*  機能概要　: データ取得処理を実行
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴  : Rev 14.2.13 新規作成 by 原田
'************************************************************************
    
    xResult = false
    '--------------------------------------------------
    ' バッチ処理進捗ワークテーブルの登録
    '--------------------------------------------------
    If Not afInsertWK() Then Exit Sub       
	
	'--------------------------------------------------
	' ダウンロード実行
	'--------------------------------------------------
	If Not afExecuteBatch() Then Exit Sub
	
    xResult = True
End Sub
%>


<!-- ワーク登録 -->
<%
Function afInsertWK()
'************************************************************************
'*  関数名      : Function afInsertWK
'*  機能概要    : W_処理状況
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************	
	
    afInsertWK = false
    
    Set xParameterList = New ParameterList
    
    xSql = " INSERT INTO W_処理状況 ("
    xSql = xSql & " SESSIONID "
    xSql = xSql & ",作成日時 "
    xSql = xSql & ",処理率 ) "
    xSql = xSql & " VALUES ( ? "
    Call xParameterList.AddVarchar(apstrSessionID,20)   'SESSONID：Varchar(20)
    xSql = xSql & ", ? "
	Call xParameterList.AddVarchar(cfSetDatetime(),19)  '作成日時…Varchar(19)
    xSql = xSql & ", 5 ) "
    
    '----------------------------------------------
	' INSERT実行
	'----------------------------------------------	
	If Not (cfExecSql_Param(xSql, xParameterList, xTempCnt, "afInsertWK(regist.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing
		Exit Function
	End If

	Set xParameterList = Nothing  
	afInsertWK = True
    
End Function
%>

<!-- ダウンロード実行 -->
<%
Function afExecuteBatch()
'************************************************************************
'*	関数名			: Function afExecuteBatch
'*	機能概要		: バッチ処理を実行する
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴        : Rev 14.2.13 新規作成 by 原田
'************************************************************************
	Dim xSql
	Dim xWshShell
	Dim xExe
	
On Error Resume Next
	
	afExecuteBatch = False
		
	'--------------------------------------------------
	' バッチ処理EXEを実行
	'   引数１. 企業コード
	'   引数２. セッションID
	'   引数３. 表示条件（業態：1 店舗：0）
	'   引数４. 業態選択値
	'   引数５. 店舗選択値
	'   引数６. 発注分類選択値
	'   引数７. 表示データ（未設定食材含む:ON 含まない：NULL)
	'   引数８. ログインユーザID
	'   引数９. ASPIT_TYPE
	'--------------------------------------------------
	xExe = ""
	xExe = xExe & SERVER_EXEPATH_ORDER & "TMP740.exe"
	
	xExe = xExe & " """ & xlngKigyoCd & """"
    xExe = xExe & " """ & apstrSessionID & """"
    xExe = xExe & " """ & cfSetDatetime() & """"
    xExe = xExe & " """ & xintUnit & """"
    xExe = xExe & " """ & xstrGyotaiCd & """"
    xExe = xExe & " """ & xstrTenpoCd & """"
    xExe = xExe & " """ & xstrHacchuCd & """"
    xExe = xExe & " """ & Null & """"
    xExe = xExe & " """ & CStr(Session("LogonID")) & """"
    xExe = xExe & " """ & Trim(Session("ComType")) & """"
	
	'EXE実行
	Set xWshShell = Server.CreateObject("WScript.Shell")
	xWshShell.Run xExe
	Set xWshShell = Nothing
	If err <> 0 Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afExecuteBatch(regist.asp):" & err.Description
		Call csOutputLogTxt(err.number, "afExecuteBatch(regist.asp):バッチ起動に失敗:" & apstrDetail, "Error",apstrLogName)
		Exit Function
	End If
	
	'正常終了
	afExecuteBatch = True
	
End Function
%>