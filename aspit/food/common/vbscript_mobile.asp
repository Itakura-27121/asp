<!-- Rev 13.10.28 vbscript -->
<%
'************************************************************************
'*  モジュール名    : vbScript汎用関数(携帯用）
'*  版数            : 001
'*  機能概要        : 
'*  備考            :
'*  更新履歴        : 2009/02/04 Rev 9.2.4  新規作成  by 大庭
'*                  : 2012/08/08 Rev 12.8.8 SVRﾛｸﾞｲﾝ対応 by 西野
'*                  : Rev 13.10.28 No.13_001 新受発注システム DB接続関数改修 by 吉村
'*                  :              ・cfConnectDatabase_mob()：共通グローバル変数「agintDefaultDBConnection」で指定された接続先に接続
'*                  :              ・cfConnectDatabaseStandard_mob()：通常用DBに接続
'*                  :              ・cfConnectDatabaseSecond_mob()：国分用DBに接続
'*                  :              ・cfConnectDatabaseForOrder_mob()：受発注用DBに接続
'************************************************************************
%>
<%
'データベースに接続
function cfConnectDatabase_mob()
'************************************************************************
'*  関数名      : function cfConnectDatabase_mob()
'*  版数        : 002
'*  機能概要    : データベースに接続（携帯用)
'*  引数        : 無し
'*  戻り値      : True 成功, False 失敗
'*  備考        :
'*  更新履歴    : 2009/02/04 Rev 9.2.4 新規作成  by 大庭
'*              : Rev 13.10.28 No.13_001 新受発注システム 共通グローバル変数「agintDefaultDBConnection」で指定された接続先に接続するように変更 by 吉村
'************************************************************************
	
	Select Case agintDefaultDBConnection
	Case G_CON_DBCONNECTION_STANDARD	'通常用接続
		cfConnectDatabase_mob = cfConnectDatabaseStandard_mob()
	Case G_CON_DBCONNECTION_EXTEND		'追加接続(国分用)
		cfConnectDatabase_mob = cfConnectDatabaseSecond_mob()
	Case G_CON_DBCONNECTION_FOR_ORDER	'受発注用接続
		cfConnectDatabase_mob = cfConnectDatabaseForOrder_mob()
	End Select
	
End Function

Function cfConnectDatabaseStandard_mob()
'************************************************************************
'*  関数名      : Function cfConnectDatabaseStandard_mob()
'*  機能概要    : データベースに接続(通常用DBに接続)
'*  引数        : 無し
'*  戻り値      : True 成功, False 失敗
'*  備考        :
'*  更新履歴    : Rev 13.10.28 No.13_001 新受発注システム 新規作成（cfConnectDatabase_mobのRev 9.2.4そのまま） by 吉村
'************************************************************************
	
On Error Resume Next
	
	Set objConn = CreateObject("ADODB.Connection")
	response.write err.description
	objConn.Provider = "SQLOLEDB"
	
	Session("DB_CONNECTSTRING_MSSQL")=DB_CONNECTSTRING_MSSQL
	objConn.ConnectionString = Session("DB_CONNECTSTRING_MSSQL")
	objConn.Open
	Set objRS=server.CreateObject ("ADODB.Recordset")
	
	If err = 0 Then
		cfConnectDatabaseStandard_mob = True
	Else
		cfConnectDatabaseStandard_mob = False
	End If
	
End Function

Function cfConnectDatabaseSecond_mob()
'************************************************************************
'*  関数名      : Function cfConnectDatabaseSecond_mob()
'*  機能概要    : データベースに接続(国分用DBに接続)
'*  引数        : 無し
'*  戻り値      : True 成功, False 失敗
'*  備考        :
'*  更新履歴    : Rev 13.10.28 No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	
On Error Resume Next
	
	Set objConn = CreateObject("ADODB.Connection")
	response.write err.description
	objConn.Provider = "SQLOLEDB"
	
	objConn.ConnectionString = DB_CONNECTSTRING_MSSQL_2ND
	objConn.Open
	Set objRS=server.CreateObject ("ADODB.Recordset")
	
	If err = 0 Then
		cfConnectDatabaseSecond_mob = True
	Else
		cfConnectDatabaseSecond_mob = False
	End If
	
End Function

Function cfConnectDatabaseForOrder_mob()
'************************************************************************
'*  関数名      : Function cfConnectDatabaseForOrder_mob()
'*  機能概要    : データベースに接続(受発注用DBに接続)
'*  引数        : 無し
'*  戻り値      : True 成功, False 失敗
'*  備考        :
'*  更新履歴    : Rev 13.10.28 No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	
On Error Resume Next
	
	Set objConn = CreateObject("ADODB.Connection")
	response.write err.description
	objConn.Provider = "SQLOLEDB"
	
	objConn.ConnectionString = DB_CONNECTSTRING_MSSQL_FOR_ORDER
	objConn.Open
	Set objRS=server.CreateObject ("ADODB.Recordset")
	
	If err = 0 Then
		cfConnectDatabaseForOrder_mob = True
	Else
		cfConnectDatabaseForOrder_mob = False
	End If
	
End Function
%>

<%
function cfSessionChk_mob(ByVal vSessionID,ByVal vWkTime, ByRef rSessionData(),ByVal vFlg)
'************************************************************************
'*  関数名　　: function cfSessionChk_mob()
'*  版数　　　: 001
'*  機能概要　: セッションチェック（携帯用)
'*  引数　　　: vSessionID　  ：ﾛｸﾞｲﾝ時のSESSIONID
'*  　　　　　: vWkTime　 　  ：ﾛｸﾞｲﾝ時の作成日時
'*  　　　　　: rSessionData()：（OUT）0:SESSIONID,1:作成日時,2:企業CD,3:ﾕｰｻﾞID,4:店舗CD
'*  　　　　　:                      　5:企業名称,6:店舗名称,7:利用者区分,8:ｷｬﾘｱ種別
'*  　　　　　: vFlg          ：遷移元階層判定用（0:ﾛｸﾞｲﾝ　1:ﾒﾆｭｰ　2:その他画面）
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: ※errmsg_mobile.asp がincludeされていることが前提です。
'*  　　　　　: ※DBは接続しておいてください。
'*  更新履歴　: 2009/02/04 Rev 9.2.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xTemp
Dim xTempArray()
Dim xSysTime
Dim xSessionTimeOut
Dim xSessionSpan

on error resume next
	
	cfSessionChk_mob = false

	'引継データなし
	if trim(vSessionID)="" or trim(vWkTime)="" then
		call cfErrHTML(8,vFlg)
		exit function
	end if
	
	'WZ_携帯ﾛｸﾞｲﾝ管理よりログイン情報チェック
	xSql ="SELECT SESSIONID,ﾛｸﾞｵﾝ日時,企業CD,ﾕｰｻﾞID,店舗CD,"
	xSql = xSql & " 企業名称,店舗名称,利用者区分,ｷｬﾘｱ種別,更新日付"
	xSql = xSql & " FROM WZ_携帯ﾛｸﾞｲﾝ管理"
	xSql = xSql & " WHERE SESSIONID ='" & vSessionID & "'"
	xSql = xSql & "   AND ﾛｸﾞｵﾝ日時  ='" & vWkTime & "'"
	
	select case cfMkArraySearchData(xSql,xTemp,xTempArray,false)	
	case SQL_NG				'エラー
		call cfErrHTML(99,vFlg)
		exit function		
	case SQL_DATA_NONE		'ログインデータなし
		call cfErrHTML(8,vFlg)
		exit function		
	case SQL_SUCCESS	
	end select
	
	'
	xSql = "SELECT SESSION保持時間 from M_携帯発注ｺﾝﾄﾛｰﾙ where REC_KEY=1"	
	select case cfGetSearchData(xSql,xSessionSpan,false)	
	case SQL_NG				'エラー
		call cfErrHTML(99,vFlg)
		exit function		
	case SQL_DATA_NONE		'ログインデータなし
		call cfErrHTML(22,vFlg)
		exit function		
	case SQL_SUCCESS	
	end select	
	
	
	'現在時刻
	xSysTime = cfSetDatetime()  
	'ｾｯｼｮﾝ切れ予定時刻
	xSessionTimeOut = format(dateadd("n",xSessionSpan,xTempArray(9,0)),"YYYY/MM/DD") & " " & _
						format(dateadd("n",xSessionSpan,xTempArray(9,0)),"hh:nn:ss") 
		
	if xSysTime > xSessionTimeOut then
		call cfErrHTML(98,vFlg)    'ｾｯｼｮﾝﾀｲﾑｱｳﾄ
		exit function			
	end if	
	
	'ｾｯｼｮﾝﾁｪｯｸOK→更新日付をUPDATE
	xSql ="UPDATE WZ_携帯ﾛｸﾞｲﾝ管理 SET 更新日付='" & xSysTime & "'"
	xSql = xSql & " WHERE SESSIONID ='" & vSessionID & "'"
	xSql = xSql & "   AND ﾛｸﾞｵﾝ日時  ='" & vWkTime & "'"
		
	objConn.execute(xSql)	
	
	if err <> 0 then
		call cfErrHTML(99,vFlg)
		exit function			
	end if
	
	'ﾛｸﾞｲﾝ情報を戻り値としてｾｯﾄ
	REDIM rSessionData(8)
	rSessionData(GCON_SESSIONID) = xTempArray(0,0)
	rSessionData(GCON_WKTIME) = xTempArray(1,0)
	rSessionData(GCON_COMCD) = xTempArray(2,0)
	rSessionData(GCON_LOGONID) = xTempArray(3,0)
	rSessionData(GCON_BRCCD) = xTempArray(4,0)
	rSessionData(GCON_COMNAME) = xTempArray(5,0)
	rSessionData(GCON_BRCNAME) = xTempArray(6,0)
	rSessionData(GCON_COMTYPE) = xTempArray(7,0)
	rSessionData(GCON_CAREERTYPE) = xTempArray(8,0)
	
	cfSessionChk_mob= true

End function

%>
<%
function cfSessionIns_mob(ByVal vSessionID,ByVal vWkTime,ByVal vUserID,ByVal vKigyoCD,ByVal vInputMode,ByRef vLogonDate)
'************************************************************************
'*  関数名　　: function cfSessionIns_mob()
'*  版数　　　: 001
'*  機能概要　: セッション情報登録（携帯用)
'*  引数　　　: vSessionID　  ：ﾛｸﾞｲﾝ時のSESSIONID
'*  　　　　　: vWkTime　 　  ：ﾛｸﾞｲﾝ時の作成日時
'*  　　　　　: vUserID  　   ：ﾕｰｻﾞID
'*  　　　　　: vKigyoCD 　   ：企業CD
'*  　　　　　: vInputMode    ：入力ﾓｰﾄﾞ(0：数値　1：英字)
'*  　　　　　: vLogonDate    ：（OUT）ﾛｸﾞｵﾝ日時(YYYYMMDDhhmmss)
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: ※errmsg_mobile.asp がincludeされていることが前提です。
'*  　　　　　: ※DBは接続しておいてください。
'*  更新履歴　: 2009/02/10 Rev 9.2.10 新規作成  by M.Iiduka
'*          　: 2012/08/08 Rev 12.8.8 SVRﾛｸﾞｲﾝ対応 by 西野
'************************************************************************
Dim xSql
Dim strAgentType        'ｷｬﾘｱ端末取得
Dim strType             'ｷｬﾘｱ判別

on error resume next
	
	cfSessionIns_mob = false

	'キャリア端末取得
	strAgentType = Request.ServerVariables("HTTP_USER_AGENT")
	'キャリア判別
	If (Instr(1, strAgentType, "DOCOMO", 1) <> 0) Then
  		strType=1
	ElseIf (Instr(1, strAgentType, "KDDI", 1) <> 0) Then
  		strType=2
	ElseIf (Instr(1, strAgentType, "J-PHONE", 1) <> 0) Then  'ソフトバンクの歴史を全部書きます
  		strType=3
	ElseIf (Instr(1, strAgentType, "Vodafone", 1) <> 0) Then
  		strType=3
	ElseIf (Instr(1, strAgentType, "SoftBank", 1) <> 0) Then 'Disneyモバイルもここ含まれます
  		strType=3
	ElseIf (Instr(1, strAgentType, "WILLCOM", 1) <> 0) Then
  		strType=4
	ElseIf (Instr(1, strAgentType, "emobile", 1) <> 0) Then 'モバイルブラウザモードのみ
  		strType=5
	Else    'その他、パソコンや、iphone、pcブラウザモード用
  		strType=0
	End If
	
	vLogonDate = replace(replace(replace(vWkTime,"/",""),":","")," ","")

    '携帯ﾛｸﾞｲﾝ管理登録
	xSql = "INSERT INTO WZ_携帯ﾛｸﾞｲﾝ管理 "
    xSql = xSql & " (SESSIONID,作成日時,ﾛｸﾞｵﾝ日時,企業CD,ﾕｰｻﾞID,店舗CD,企業名称,店舗名称,利用者区分,ｷｬﾘｱ種別,入力ﾓｰﾄﾞ,更新日付) "
    xSql = xSql & " SELECT '" & vSessionID & "','" & vWkTime & "','" & vLogonDate & "'"
    xSql = xSql & " ," & vKigyoCD & ",'" & vUserID & "',M_ﾕｰｻﾞ.店舗CD "
    xSql = xSql & " ,CASE WHEN M_ﾕｰｻﾞ.利用者区分=5 THEN M_ﾕｰｻﾞ.ﾕｰｻﾞ名 ELSE M_企業.企業略称 END "
    xSql = xSql & " ,M_ﾕｰｻﾞ.店舗名称,M_ﾕｰｻﾞ.利用者区分 "
    xSql = xSql & " ," & strType & " ," & vInputMode & ",'" & cfSetDatetime() & "'"
    xSql = xSql & " FROM M_ﾕｰｻﾞ "
    xSql = xSql & " INNER JOIN M_企業 ON M_ﾕｰｻﾞ.企業CD = M_企業.企業CD "
    xSql = xSql & " WHERE M_ﾕｰｻﾞ.ﾕｰｻﾞID = '" & vUserID & "'"
    xSql = xSql & " AND M_ﾕｰｻﾞ.企業CD = " & vKigyoCD

	objConn.execute(xSql)	
	
	if err <> 0 then
		call cfErrHTML(99,0)
		exit function			
	end if
	
	cfSessionIns_mob= true

End function
%>
<%
function cfSessionDel_mob(ByVal vSessionID,ByVal vWkTime)
'************************************************************************
'*  関数名　　: function cfSessionDel_mob()
'*  版数　　　: 001
'*  機能概要　: セッション情報登録（携帯用)
'*  引数　　　: vSessionID　  ：ﾛｸﾞｲﾝ時のSESSIONID
'*  　　　　　: vWkTime　 　  ：ﾛｸﾞｲﾝ時のﾛｸﾞｲﾝ日時
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: ※errmsg_mobile.asp がincludeされていることが前提です。
'*  　　　　　: ※DBは接続しておいてください。
'*  更新履歴　: 2009/02/10 Rev 9.2.10 新規作成  by M.Iiduka
'************************************************************************
Dim xSql

on error resume next
	
	cfSessionDel_mob = false

	'引継データなし
	if trim(vSessionID)="" or trim(vWkTime)="" then
		cfSessionDel_mob= true
		exit function
	end if
	
    '携帯ﾛｸﾞｲﾝ管理登録
	xSql = "DELETE FROM WZ_携帯ﾛｸﾞｲﾝ管理 "
    xSql = xSql & " WHERE SESSIONID = '" & vSessionID & "'"
    xSql = xSql & " AND ﾛｸﾞｵﾝ日時 = '" & vWkTime & "'"

	objConn.execute(xSql)	
	
	if err <> 0 then
		call cfErrHTML(99,0)
		exit function			
	end if
	
	cfSessionDel_mob= true

End function
%>

<%
function cfSrchWriteLog_mob(apbolDbCon,pWkTime,vSessionData())
'*************************************************************************************
'*  関数名　　: function cfSrchWriteLog_mob() 
'*  版数　　　: 001
'*  機能概要　: 操作監視履歴作成処理
'*  引数　　　: apbolDbCon	True=データベース接続解除あり, False=なし
'*      　　　: pWkTime　　 検索開始時刻
'*      　　　: vSessionData() ｾｯｼｮﾝ情報格納配列
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　: 
'*  更新履歴　: 2009/02/04 Rev 9.2.4 新規作成  by 大庭
'*************************************************************************************
    
    cfSrchWriteLog_mob = False      '関数の戻り値

	on error resume next

	'データベース接続
	if apbolDbCon = True then call cfConnectDatabase_mob

    '検索ボタン押下履歴データ作成
    xStr = "INSERT INTO WZ_操作監視履歴 "
	xStr = xStr & "(SESSIONID,作成日時,企業CD,店舗CD,ProgramId,ﾕｰｻﾞID) "
	xStr = xStr & " VALUES ("
    xStr = xStr & "'" & SESSION.SessionID   & "', "
    xStr = xStr & "'" & pWkTime & "', "
    xStr = xStr & ""  & vSessionData(GCON_COMCD) & ", "
    xStr = xStr & ""  & vSessionData(GCON_BRCCD) & ", "
    xStr = xStr & "'" & SESSION("PROCID")   & "', "
    xStr = xStr & "'" & vSessionData(GCON_LOGONID)  & "') "

	call cfExecSql(xStr)

	'データベース接続解除
	if apbolDbCon = True then call cfConnectDatabase_mob
	
	if err<>0 then
		On error goto 0
	end if

    cfSrchWriteLog_mob = True                 '関数の戻り値

End function
%>


<%
Sub csInsLog_mob(apSyoriKbn,Byval apstrSQL,aplngRecCnt,apstrStatus,apstrMSG,apLogonID,apbolDbCon)
'*******************************************************************************************************************
'*  関数名　　: function csInsLog()
'*  版数　　　: 001
'*  機能概要　: ログを書き込む
'*  引数　　　: apSyoriKbn	処理区分(IN)  0=参照,1=登録・更新・削除
'*  　　　　　: apstrSQL	実行SQL文(IN)
'*      　　　: aplngRecCnt	実行レコード数(IN)
'*      　　　: apstrStatus	実行結果(ERR.NUMBER)
'*      　　　: apstrMSG	実行結果(ERR.DESCRIPTION)
'*      　　　: apLogonID   ﾛｸﾞｵﾝﾕｰｻﾞID
'*      　　　: apbolDbCon	True=データベース接続解除あり, False=なし(IN)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/02/04 Rev 9.2.4 新規作成  by 大庭
'*******************************************************************************************************************
	DIM apstrMakeSQL

	on error resume next
	
	'追加　2000BYTEで切り捨て 2001/04/03 by yamamura
	apstrSQL = leftb(apstrSQL,2000)
	
	'データベース接続
	if apbolDbCon = True then call cfConnectDatabase_mob
	
	apstrMSG = replace(apstrMSG,"'",chr(34))
	apstrSQL = replace(apstrSQL,"'",chr(34))
	
	apstrMakeSQL = "Insert into L_ﾛｸﾞ(ﾕｰｻﾞID,処理ID,処理区分,処理ｽﾃｰﾀｽ,処理MSG,処理SQL,処理件数,処理日時) "
	apstrMakeSQL = apstrMakeSQL & "values ('" _
							& apLogonID & "', '"  _
							& SESSION("PROCID") & "'," _
							& apSyoriKbn & "," _ 							
							& apstrStatus & ",'" _ 
							& apstrMSG & "','" _
							& apstrSQL & "'," _
							& aplngRecCnt & ",'" _
							& cfSetDatetime() & "')"
	
	call cfExecSql(apstrMakeSQL)

	'データベース接続解除
	if apbolDbCon = True then call cfConnectDatabase_mob

End Sub 
%>