<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev22.12.13 copy_execute.asp -->

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<%
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名: copy_execute.asp
'*  機能概要　: 複写登録の実行処理
'*  備考　　　:
'*  更新履歴　: Rev11.10.15 新規作成 by 吉村
'*          　: Rev13.10.11 複写元店舗ｺｰﾄﾞを引数に追加 by 土井
'*            : Rev22.12.13 V2A9-405 レスポンス向上対応 第1フェーズ By 白水
'************************************************************************

'************************************************************************
' ■定数定義 
'************************************************************************
Const P_CON_SUBTITLE   = "複写登録"	'--- タイトル
CONST P_CON_PROGRAM_ID = "TMFG20"	'--- プログラムID

'************************************************************************
' ■変数宣言 
'************************************************************************
Dim apstrSessionID				'SESSIONID
Dim apstrSysDate				'システム日
Dim apstrLogonKigyoCd			'企業CD
Dim apstrPGID					'ﾌﾟﾛｸﾞﾗﾑID

Dim apblnDegugMode			'デバッグモード
'デバッグモード設定
	apblnDegugMode = False
'	apblnDegugMode = True

	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	call asMain

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain
'*	機能概要		: ﾒｲﾝ処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.10.25  新規作成 by 吉村
'************************************************************************
Dim xMotoSetteiTani	'複写元設定単位
Dim xMotoFCOwner	'複写元FCｵｰﾅｰ
Dim xMotoTenpo		'複写元店舗
Dim xSetteiTani		'複写設定単位
Dim xCopyTarget		'選択対象
Dim xChkToriatukai	'取扱終了（1:含む）
Dim xMotoTenpoCode	'複写元店舗ｺｰﾄﾞ	Rev 13.10.11 add

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'■変数値取得■
	apstrSessionID = Session.SessionID				'SESSIONID
	apstrSysDate    = cfSetDatetime()				'システム日付
	
	'----------------------------------------------
	'　セッション値の取得
	'----------------------------------------------
	apstrLogonKigyoCd	= Trim(CStr(Session("wk_ComCD")))	   '企業CD
	apstrPGID           = Trim(CStr(SESSION("PROCID")))        'ﾌﾟﾛｸﾞﾗﾑID
	
	'----------------------------------------------
	'　引継ぎ項目値の取得、初期値設定など
	'----------------------------------------------
	xMotoSetteiTani	= CInt(Trim(CStr(Request("MotoSetteiTani"))))
	xMotoFCOwner	= Trim(CStr(Request("MotoFCOwner")))
	xMotoTenpo		= Trim(CStr(Request("MotoTenpo")))
	xSetteiTani		= CInt(Trim(CStr(Request("SetteiTani"))))
	xCopyTarget		= Trim(CStr(Request("CopyTarget")))
	xChkToriatukai	= CInt(Trim(CStr(Request("ChkToriatukai"))))
	xMotoTenpoCode		= Trim(CStr(Request("MotoTenpoCode")))		'Rev 13.10.11 add
	If apblnDegugMode Then
		Call csOutputLogTxt(err.number, "copy_execute.asp：xMotoSetteiTani=" & xMotoSetteiTani, "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy_execute.asp：xMotoFCOwner=" & xMotoFCOwner, "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy_execute.asp：xMotoTenpo=" & xMotoTenpo, "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy_execute.asp：xSetteiTani=" & xSetteiTani, "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy_execute.asp：xCopyTarget=" & xCopyTarget, "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy_execute.asp：xMotoTenpoCode=" & xMotoTenpoCode, "Debug", apstrPGID)
	End If
	
	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	If Not(cfConnectDatabase) Then
		Call asMakehtml(MSG_ERR001)
		Response.End()
		Exit Sub
	End If
	
	objConn.BeginTrans
	
	' 削除処理
	If Not(afDelete_TenpoShiireTankaSettei(xSetteiTani, xCopyTarget)) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Call asMakehtml(MSG_ERR001)
		Response.End()
		Exit Sub
	End If
	' 登録処理
	'Rev 13.10.11 edit
	'If Not(afInsert_TenpoShiireTankaSettei(xMotoSetteiTani, xMotoFCOwner, xMotoTenpo, xSetteiTani, xCopyTarget, xChkToriatukai)) Then
	If Not(afInsert_TenpoShiireTankaSettei(xMotoSetteiTani, xMotoFCOwner, xMotoTenpo, xSetteiTani, xCopyTarget, xChkToriatukai, xMotoTenpoCode)) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Call asMakehtml(MSG_ERR001)
		Response.End()
		Exit Sub
	End If
	
	objConn.CommitTrans
	
	'DB切断
	Call cfCloseDatabase
	
	Call asMakehtml(MSG_INF001)
	
End Sub

Function afDelete_TenpoShiireTankaSettei(ByVal vSetteiTani, ByVal vCopyTarget)
'************************************************************************
'*	関数名			: Function afDelete_TenpoShiireTankaSettei
'*	機能概要		: M_店舗仕入単価設定の削除処理
'*	引数			: ByVal vSetteiTani：複写設定単位(IN)
'*					: ByVal vCopyTarget：選択対象(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.10.25  新規作成 by 吉村
'************************************************************************
Dim xRecCnt
	
	afDelete_TenpoShiireTankaSettei = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "DELETE FROM [M_店舗仕入単価設定]"
	xStr = xStr & " WHERE 企業CD = " & apstrLogonKigyoCd
	If vSetteiTani=1 Then
		xStr = xStr & " AND FCｵｰﾅｰ企業CD IN (" & vCopyTarget & ")"
	Else
		xStr = xStr & " AND 店舗CD IN (" & vCopyTarget & ")"
	End If
	Call asOutputDebugModeSqlLogTxt("afDelete_TenpoShiireTankaSettei(copy_execute.asp)")
	
	'DELETE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csOutputLogTxt(err.number, "afDelete_TenpoShiireTankaSettei(copy_execute.asp):" & err.Description & "【SQL】" & xStr, "Error", apstrPGID)
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afDelete_TenpoShiireTankaSettei = True
	
End Function

'Function afInsert_TenpoShiireTankaSettei(ByVal vMotoSetteiTani, ByVal vMotoFCOwner, ByVal vMotoTenpo, ByVal vSetteiTani, ByVal vCopyTarget, ByVal vChkToriatukai)
Function afInsert_TenpoShiireTankaSettei(ByVal vMotoSetteiTani, ByVal vMotoFCOwner, ByVal vMotoTenpo, ByVal vSetteiTani, ByVal vCopyTarget, ByVal vChkToriatukai, ByVal vMotoTenpoCode)
'************************************************************************
'*	関数名			: Function afInsert_TenpoShiireTankaSettei
'*	機能概要		: M_店舗仕入単価設定の登録処理
'*	引数			: ByVal vMotoSetteiTani：複写元設定単位(IN)
'*					: ByVal vMotoFCOwner：複写元FCｵｰﾅｰ(IN)
'*					: ByVal vMotoTenpo：複写元店舗(IN)
'*					: ByVal vSetteiTani：複写設定単位(IN)
'*					: ByVal vCopyTarget：選択対象(IN)
'*					: ByVal vChkToriatukai：取扱終了(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.10.25  新規作成 by 吉村
'*                  : Rev 22.12.13 V2A9-405 レスポンス向上対応 第1フェーズ By 白水
'************************************************************************
Dim xRecCnt
	
	afInsert_TenpoShiireTankaSettei = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [M_店舗仕入単価設定]"
	xStr = xStr & " ([企業CD]"
	xStr = xStr & ",[仕入先CD]"
	xStr = xStr & ",[FCｵｰﾅｰ企業CD]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[大分類CD]"
	xStr = xStr & ",[企業食材CD]"
	xStr = xStr & ",[開始日]"
	xStr = xStr & ",[終了日]"
	xStr = xStr & ",[UP率]"
	xStr = xStr & ",[UP額]"
	xStr = xStr & ",[業者UP率]"
	xStr = xStr & ",[業者UP額]"
	xStr = xStr & ",[承認ｽﾃｰﾀｽ]"
	xStr = xStr & ",[承認依頼ﾕｰｻﾞID]"
	xStr = xStr & ",[承認依頼日付]"
	xStr = xStr & ",[承認ﾕｰｻﾞID]"
	xStr = xStr & ",[承認日付]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付])"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " [企業CD]"
	xStr = xStr & ",[仕入先CD]"
	xStr = xStr & ",複写先FCｵｰﾅｰ企業CD"
	xStr = xStr & ",複写先店舗CD"
	xStr = xStr & ",[大分類CD]"
	xStr = xStr & ",[企業食材CD]"
	xStr = xStr & ",[開始日]"
	xStr = xStr & ",[終了日]"
	xStr = xStr & ",[UP率]"
	xStr = xStr & ",[UP額]"
	xStr = xStr & ",[業者UP率]"
	xStr = xStr & ",[業者UP額]"
	xStr = xStr & ",[承認ｽﾃｰﾀｽ]"
	xStr = xStr & ",[承認依頼ﾕｰｻﾞID]"
	xStr = xStr & ",[承認依頼日付]"
	xStr = xStr & ",[承認ﾕｰｻﾞID]"
	xStr = xStr & ",[承認日付]"
	xStr = xStr & ",'" & CStr(Session("LogonID")) & "'"
	xStr = xStr & ",'" & cfSetDatetime() & "'"
	xStr = xStr & " FROM [M_店舗仕入単価設定] WITH(NOLOCK)"
	xStr = xStr & "  CROSS JOIN"
	If vSetteiTani = 1 Then
		xStr = xStr & " (SELECT"
		xStr = xStr & "   企業CD AS 複写先FCｵｰﾅｰ企業CD"
		xStr = xStr & "  ,0 AS 複写先店舗CD"
		xStr = xStr & "  FROM M_企業 WITH(NOLOCK)"
		xStr = xStr & "  WHERE 企業CD IN (" & vCopyTarget & ")"
		xStr = xStr & " ) AS TMP"
	Else
		xStr = xStr & " (SELECT"
		xStr = xStr & "   0 AS 複写先FCｵｰﾅｰ企業CD"
		xStr = xStr & "  ,店舗CD AS 複写先店舗CD"
		xStr = xStr & "  FROM M_店舗 WITH(NOLOCK)"
		xStr = xStr & "  WHERE 企業CD = " & apstrLogonKigyoCd
		xStr = xStr & "  AND 店舗CD IN (" & vCopyTarget & ")"
		xStr = xStr & " ) AS TMP"
	End If
	xStr = xStr & "  WHERE [企業CD] = " & apstrLogonKigyoCd
	If vMotoSetteiTani = 1 Then
		xStr = xStr & "  AND [FCｵｰﾅｰ企業CD] = " & CLng(RIGHT(vMotoFCOwner, 8))
		xStr = xStr & "  AND [店舗CD] = 0"
	Else
		xStr = xStr & "  AND [FCｵｰﾅｰ企業CD] = 0"
		'Rev 13.10.11 edit
		'xStr = xStr & "  AND [店舗CD] = " & vMotoTenpo
		xStr = xStr & "  AND [店舗CD] = " & vMotoTenpoCode
	End If
	If vChkToriatukai <> 1 Then
		xStr = xStr & "  AND NOT EXISTS ("
		xStr = xStr & "   SELECT 'X' FROM M_店舗仕入先選択 WITH(NOLOCK)"
		If vSetteiTani = 1 Then
			xStr = xStr & "   LEFT JOIN M_店舗 WITH(NOLOCK)"
			xStr = xStr & "   ON M_店舗.企業CD = M_店舗仕入先選択.企業CD"
			xStr = xStr & "   AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD"
		End If
		xStr = xStr & "   WHERE M_店舗仕入先選択.企業CD = M_店舗仕入単価設定.企業CD"
		xStr = xStr & "     AND M_店舗仕入先選択.仕入先CD = M_店舗仕入単価設定.仕入先CD"
		If vSetteiTani = 1 Then
			xStr = xStr & "     AND M_店舗.FCｵｰﾅｰ企業CD = TMP.複写先FCｵｰﾅｰ企業CD"
		Else
			xStr = xStr & "     AND M_店舗仕入先選択.店舗CD = TMP.複写先店舗CD"
		End If
		xStr = xStr & "     AND M_店舗仕入先選択.取引終了日 < REPLACE(CONVERT(varchar(10),GETDATE(),120),'-','/')"
		xStr = xStr & "     AND M_店舗仕入単価設定.仕入先CD <> 0"
		xStr = xStr & "     AND M_店舗仕入単価設定.大分類CD = 0"
		xStr = xStr & "     AND M_店舗仕入単価設定.企業食材CD = ''"
		xStr = xStr & "  )"
		xStr = xStr & "  AND NOT EXISTS ("
		xStr = xStr & "   SELECT 'X' FROM VM_店舗使用食材一覧 WITH(NOLOCK)"
		xStr = xStr & "   WHERE VM_店舗使用食材一覧.企業CD = M_店舗仕入単価設定.企業CD"
		xStr = xStr & "     AND VM_店舗使用食材一覧.仕入先CD = M_店舗仕入単価設定.仕入先CD"
		If vSetteiTani = 1 Then
			xStr = xStr & "     AND VM_店舗使用食材一覧.FCｵｰﾅｰ企業CD = TMP.複写先FCｵｰﾅｰ企業CD"
		Else
			xStr = xStr & "     AND VM_店舗使用食材一覧.店舗CD = TMP.複写先店舗CD"
		End If
		xStr = xStr & "     AND VM_店舗使用食材一覧.大分類CD = M_店舗仕入単価設定.大分類CD"
		xStr = xStr & "     AND VM_店舗使用食材一覧.企業食材CD = M_店舗仕入単価設定.企業食材CD"
		xStr = xStr & "     AND (VM_店舗使用食材一覧.取扱開始日 > REPLACE(CONVERT(varchar(10),GETDATE(),120),'-','/')"
		xStr = xStr & "     OR VM_店舗使用食材一覧.取扱終了日 < REPLACE(CONVERT(varchar(10),GETDATE(),120),'-','/'))"
		xStr = xStr & "     AND M_店舗仕入単価設定.仕入先CD <> 0"
		xStr = xStr & "     AND M_店舗仕入単価設定.大分類CD = 0"
		xStr = xStr & "     AND M_店舗仕入単価設定.企業食材CD <> ''"
		xStr = xStr & "  )"
		xStr = xStr & "  AND NOT EXISTS ("
		xStr = xStr & "   SELECT 'X' FROM VM_店舗使用食材一覧 WITH(NOLOCK)"
		xStr = xStr & "   WHERE VM_店舗使用食材一覧.企業CD = M_店舗仕入単価設定.企業CD"
		xStr = xStr & "     AND VM_店舗使用食材一覧.仕入先CD = M_店舗仕入単価設定.仕入先CD"
		If vSetteiTani = 1 Then
			xStr = xStr & "     AND VM_店舗使用食材一覧.FCｵｰﾅｰ企業CD = TMP.複写先FCｵｰﾅｰ企業CD"
		Else
			xStr = xStr & "     AND VM_店舗使用食材一覧.店舗CD = TMP.複写先店舗CD"
		End If
		xStr = xStr & "     AND VM_店舗使用食材一覧.大分類CD = M_店舗仕入単価設定.大分類CD"
		xStr = xStr & "     AND VM_店舗使用食材一覧.企業食材CD = M_店舗仕入単価設定.企業食材CD"
		xStr = xStr & "     AND (VM_店舗使用食材一覧.取扱開始日 > REPLACE(CONVERT(varchar(10),GETDATE(),120),'-','/')"
		xStr = xStr & "     OR VM_店舗使用食材一覧.取扱終了日 < REPLACE(CONVERT(varchar(10),GETDATE(),120),'-','/'))"
		xStr = xStr & "     AND M_店舗仕入単価設定.仕入先CD = 0"
		xStr = xStr & "     AND M_店舗仕入単価設定.大分類CD = 0"
		xStr = xStr & "     AND M_店舗仕入単価設定.企業食材CD <> ''"
		xStr = xStr & "  )"
	End if
	Call asOutputDebugModeSqlLogTxt("afInsert_TenpoShiireTankaSettei(copy_execute.asp)")
	
	'M_単価時間設定更新
	objConn.EXECUTE xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		Call csOutputLogTxt(err.number, "afInsert_TenpoShiireTankaSettei(copy_execute.asp):" & err.Description & "【SQL】" & xStr, "Error", apstrPGID)
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
	End If
	
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	afInsert_TenpoShiireTankaSettei = True
	
End Function

Sub asMakehtml(vMessage)
'************************************************************************
'*	関数名			: Sub asMakehtml
'*	機能概要		: Html作成
'*	引数			: vMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 11.10.25  新規作成 by 吉村
'************************************************************************
%>
	<table width="90%" height="200px">
	<tr>
		<td width="90%" height="200px" align="center" valign="middle">
			<span class="forMessage"><% = vMessage %></span>
		</td>
	</tr>
	</table>
<%
End Sub

Sub asOutputDebugModeSqlLogTxt(vPlaceName)
'************************************************************************
'*	関数名			: Sub asOutputDebugModeSqlLogTxt
'*	機能概要		: SQL文字列出力用デバッグログ
'*	引数			: vPlaceName："関数名(aspファイル名)"
'*	備考			:
'*	更新履歴		: Rev 11.10.25  新規作成 by 吉村
'************************************************************************
	If apblnDegugMode Then
		Call csOutputLogTxt(err.number, vPlaceName & ":【SQL】" & xStr, "Debug", apstrPGID)
	End If
End Sub
%>
