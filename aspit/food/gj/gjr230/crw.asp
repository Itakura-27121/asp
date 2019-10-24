<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ファイル名　  : crw.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 帳票出力
'*  備考　　　　　: 
'*  更新履歴　　　: 2009/04/08 Ver 001 版数を001とする  by 鈴木
'*          　　　: 2010/04/01 Ver 002 SVF帳票対応		by 樋野
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">

<SCRIPT language="javascript">
<!--

// ブラウザの戻るボタンを無効化
history.forward();
function ajButtonOn(){
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}

//-->
</SCRIPT>
<%
	
	'Response.Buffer = TRUE 
	
    Dim fName
    Dim bRunSuccess
    Dim bHeaderAdded
    Dim iWhichRpt

	'メイン
	Call asMain

Sub asMain()
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_H()
	'apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆
	
	'ラベル出力
	Call afOpenRpt

End Sub


Function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/08 Rev 9.4.8 新規作成 by 鈴木
'************************************************************************
	Dim xSQL
	Dim aplngRecCnt
	Dim apstrSessionID		'セッションID
	Dim apstrSysDateTime	'システム日付
	Dim xobjSvf				'帳票エンジン
	Dim apstrPrintColNum	'ラベルシート選択判定
	
	On Error Resume Next
	
	'セッションID、システム日付取得
	apstrSessionID	 = Session.SessionID
	apstrSysDateTime = Format(Now(), "yyyy/mm/dd") & " " & Format(Now(), "hh:nn:ss")
	
	'ラベルシート選択判定用
	apstrPrintColNum = Request("printColNum")
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆
	
	'**********************************************
	'               ワークテーブル作成
	'**********************************************
	
	'データベース接続
	Call cfConnectDatabase
	
	'操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSysDateTime)
	End If
	
	'ワークデータを削除
	xSQL = ""
	xSQL = xSQL & "DELETE "
	xSQL = xSQL & "  FROM SVJ_ラベル発行一覧"
	xSQL = xSQL & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSQL = xSQL & "   AND 作成日時  = '" & apstrSysDateTime & "'"
	objConn.execute xSQL, aplngRecCnt
	If CStr(Err.Number) <> "0" Then
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSQL, "Error", Session("PROCID"))
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, apstrSysDateTime)
		End If
		Call cfCloseDatabase
		Call asErrorHTML(1)
		Exit Function
	End If
	
	'SQL文作成
	xSQL = ""
	xSQL = xSQL & "INSERT INTO SVJ_ラベル発行一覧 ("
	xSQL = xSQL & "       SESSIONID"
	xSQL = xSQL & "     , 作成日時"
	xSQL = xSQL & "     , 営業所CD"
	xSQL = xSQL & "     , 日付"
	xSQL = xSQL & "     , 企業食材CD"
	xSQL = xSQL & "     , 企業食材名称"
	xSQL = xSQL & "     , 規格"
	xSQL = xSQL & "     , 発注数量"
	xSQL = xSQL & "     , 発注単位名称"
	xSQL = xSQL & "     , 企業CD"
	xSQL = xSQL & "     , 企業略称"
	xSQL = xSQL & "     , 店舗CD"
	xSQL = xSQL & "     , 店舗名称"
	xSQL = xSQL & "     , 仕分店舗CD"
	xSQL = xSQL & "     , 仕分店舗名称) "
	xSQL = xSQL & "SELECT '" & apstrSessionID & "'"
	xSQL = xSQL & "     , '" & apstrSysDateTime & "'"
	xSQL = xSQL & "     , H_店舗仕分F.営業所CD"
	xSQL = xSQL & "     , H_店舗仕分F.納品日"
	xSQL = xSQL & "     , H_店舗仕分F.企業食材CD"
	xSQL = xSQL & "     , CASE WHEN VM_企業店舗食材.企業食材CD Is Null"
	xSQL = xSQL & "            THEN H_店舗仕分F.企業食材名称"
	xSQL = xSQL & "            ELSE CASE WHEN H_店舗仕分F.納品日 >= VM_企業店舗食材.新仕入先開始日"
	xSQL = xSQL & "                      THEN VM_企業店舗食材.新業者食材名称"
	xSQL = xSQL & "                      ELSE VM_企業店舗食材.業者食材名称"
	xSQL = xSQL & "                  END "
	xSQL = xSQL & "        END "
	xSQL = xSQL & "     , CASE WHEN H_店舗仕分F.納品日 >= VM_企業店舗食材.新仕入先開始日"
	xSQL = xSQL & "            THEN VM_企業店舗食材.新規格"
	xSQL = xSQL & "            ELSE VM_企業店舗食材.規格"
	xSQL = xSQL & "        END "
	xSQL = xSQL & "     , H_店舗仕分F.発注数量"
	xSQL = xSQL & "     , ISNULL(H_店舗仕分F.発注単位, M_単位.単位名称)"
	xSQL = xSQL & "     , H_店舗仕分F.企業CD"
	xSQL = xSQL & "     , M_企業.企業略称"
	xSQL = xSQL & "     , H_店舗仕分F.店舗CD"
	xSQL = xSQL & "     , M_店舗.店舗名称"
	xSQL = xSQL & "     , H_店舗仕分F.仕分店舗CD"
	xSQL = xSQL & "     , H_店舗仕分F.仕分店舗名"
	xSQL = xSQL & "  FROM H_店舗仕分F"
	xSQL = xSQL & "  LEFT JOIN"
	xSQL = xSQL & "       VM_企業店舗食材"
	xSQL = xSQL & "    ON H_店舗仕分F.企業CD     = VM_企業店舗食材.企業CD"
	xSQL = xSQL & "   AND H_店舗仕分F.店舗CD     = VM_企業店舗食材.店舗CD"
	xSQL = xSQL & "   AND Right('0000000000000' + Rtrim(Ltrim(H_店舗仕分F.企業食材CD)), 13) = Right('0000000000000' + Rtrim(Ltrim(VM_企業店舗食材.企業食材CD)), 13)"
	xSQL = xSQL & "  LEFT JOIN"
	xSQL = xSQL & "       M_単位"
	xSQL = xSQL & "    ON CASE WHEN H_店舗仕分F.納品日 >= VM_企業店舗食材.新仕入先開始日"
	xSQL = xSQL & "            THEN VM_企業店舗食材.新単価単位"
	xSQL = xSQL & "            ELSE VM_企業店舗食材.単価単位"
	xSQL = xSQL & "        END = M_単位.単位CD"
	xSQL = xSQL & "  LEFT JOIN"
	xSQL = xSQL & "       M_企業"
	xSQL = xSQL & "    ON H_店舗仕分F.企業CD = M_企業.企業CD"
	xSQL = xSQL & "  LEFT JOIN"
	xSQL = xSQL & "       M_店舗"
	xSQL = xSQL & "    ON H_店舗仕分F.企業CD = M_店舗.企業CD"
	xSQL = xSQL & "   AND H_店舗仕分F.店舗CD = M_店舗.店舗CD"
	xSQL = xSQL & " WHERE H_店舗仕分F.納品日 = '" & Request("selYear") & "/" & (Right("0" & Request("selMonth"),2)) & "/"  & (Right("0" & Request("selDay"),2)) & "'"
	xSQL = xSQL & "   AND H_店舗仕分F.仕入先CD = " & Session("wk_ComCD")
	xSQL = xSQL & "   AND H_店舗仕分F.営業所CD = " & Request("selEigyou")
	If Request("selKigyou") <> "NOSELECT" Then
		'企業セレクトボックスが『選択なし』以外の場合
		xSQL = xSQL & " AND H_店舗仕分F.企業CD = " & Request("selKigyou")
	End If
	If Request("selTenpo") <> "NOSELECT" Then
		'店舗セレクトボックスが『選択なし』以外の場合
		xSQL = xSQL & " AND H_店舗仕分F.店舗CD = " & Request("selTenpo")
	End If
	If Trim(Request("txtName")) <> "" Then
		'品名あいまい検索に文字列が入力されている場合
		xSQL = xSQL & " AND CASE WHEN VM_企業店舗食材.企業食材CD Is Null"
		xSQL = xSQL & "          THEN H_店舗仕分F.企業食材名称"
		xSQL = xSQL & "          ELSE CASE WHEN H_店舗仕分F.納品日 >= VM_企業店舗食材.新仕入先開始日"
		xSQL = xSQL & "                    THEN VM_企業店舗食材.新業者食材名称"
		xSQL = xSQL & "                    ELSE VM_企業店舗食材.業者食材名称"
		xSQL = xSQL & "                END "
		xSQL = xSQL & "      END LIKE '%" & Trim(Request("txtName")) & "%'"
	End If
	If Trim(Request("txtSTenCDFrom")) <> "" Then
		'仕分店舗CDFromに文字列が入力されている場合
		xSQL = xSQL & " AND RIGHT('00000000' + CONVERT(VARCHAR,LTRIM(H_店舗仕分F.仕分店舗CD)),8) >= '" & Right("00000000" & Trim(Request("txtSTenCDFrom")), 8) & "'"
	End If
	If Trim(Request("txtSTenCDTo")) <> "" Then
		'仕分店舗CDToに文字列が入力されている場合
		xSQL = xSQL & " AND RIGHT('00000000' + CONVERT(VARCHAR,LTRIM(H_店舗仕分F.仕分店舗CD)),8) <= '" & RIGHT("00000000" & Trim(Request("txtSTenCDTo")), 8) & "'"
	End If
	
	'SQL実行
	objConn.execute xSQL, aplngRecCnt
	If CStr(Err.Number) <> "0" Then
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSQL, "Error", Session("PROCID"))
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, apstrSysDateTime)
		End If
		Call cfCloseDatabase
		Call asErrorHTML(1)
		Exit Function
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆

	'作成したワークデータが0件の場合、エラーメッセージ表示
	If aplngRecCnt = 0 Then
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False, apstrSysDateTime)
		End If
		Call cfCloseDatabase
		Call asErrorHTML(0)
		Exit Function
	End If

	'印刷開始位置補正がある場合、空白出力用のデータを挿入
	If (CInt(Request("selCol")) <> 1) Or (CInt(Request("selRow")) <> 1) Then
		Dim xIdx
		Dim apintSpaceNum
		'空白ラベル個数を計算し、個数分の空データ挿入
		apintSpaceNum = ((CInt(Request("selRow")) - 1) * CInt(Request("printColNum"))) + (CInt(Request("selCol")) - 1)
		For xIdx = 0 To (apintSpaceNum - 1)
			'SQL文作成
			xSQL = ""
			xSQL = xSQL & "INSERT INTO SVJ_ラベル発行一覧 ("
			xSQL = xSQL & "       SESSIONID"
			xSQL = xSQL & "     , 作成日時"
			xSQL = xSQL & "     , 営業所CD"
			xSQL = xSQL & "     , 日付"
			xSQL = xSQL & "     , 企業食材CD"
			xSQL = xSQL & "     , 企業CD"
			xSQL = xSQL & "     , 店舗CD"
			xSQL = xSQL & "     , 仕分店舗CD"
			xSQL = xSQL & ") VALUES ("
			xSQL = xSQL & "       '" & apstrSessionID & "'"
			xSQL = xSQL & "     , '" & apstrSysDateTime & "'"
			xSQL = xSQL & "     , 0"
			xSQL = xSQL & "     , ' '"
			xSQL = xSQL & "     , '" & xIdx & "'"
			xSQL = xSQL & "     , 0"
			xSQL = xSQL & "     , 0"
			xSQL = xSQL & "     , 0"
			xSQL = xSQL & ")"
			'SQL実行
			objConn.execute xSQL, aplngRecCnt
			If Err.Number <> 0 Then
				If PG_KANSHI="ON" Then
					Call cfSrchWriteEndLog(False, apstrSysDateTime)
				End If
				Call csOutputLogtxt(Err.Number, Err.Description & "：" & xSQL, "Error", Session("PROCID"))
				Call cfCloseDatabase
				Call asErrorHTML(1)
				Exit Function
			End If
		Next
	End If
	
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(2)
'☆☆☆　Satus表示　☆☆☆☆


	'**********************************************
	'             ＳＶＦ帳票出力
	'**********************************************
	
	'SQL文作成
	xSQL = ""
	xSQL = xSQL & "SELECT *"
	xSQL = xSQL & "     , '00000000000' AS 改ページキー"
	xSQL = xSQL & "     , " & ((CInt(Request("selRow")) - 1) * CInt(Request("printColNum"))) + (CInt(Request("selCol")) - 1) & " AS 空白数"
	xSQL = xSQL & "     , " & Request("printColNum") & "AS 列数"
	xSQL = xSQL & "     , " & Request("printRowNum") & "AS 行数"
	xSQL = xSQL & "     , DATALENGTH(ISNULL(仕分店舗名称,'')) AS 店舗名称バイト数"
	xSQL = xSQL & "  FROM SVJ_ラベル発行一覧"
	xSQL = xSQL & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSQL = xSQL & "   AND 作成日時  = '" & apstrSysDateTime & "'"
	xSQL = xSQL & " ORDER BY"
	xSQL = xSQL & "       営業所CD"
	xSQL = xSQL & "     , 企業CD"
	xSQL = xSQL & "     , 店舗CD"
	xSQL = xSQL & "     , 企業食材CD"

	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSQL, false)
		Case SQL_NG
			'SQLエラー
			asErrorHTML(1)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			asErrorHTML(0)
			Exit Function
	End Select
	

    'データベース接続解除
	Call cfCloseDatabase
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
'レイアウトファイル名
	If apstrPrintColNum = 3 Then
		'ラベル21枚選択
		xobjSvf.pLayoutFileName = "gjr230_1.xml"
	Else
		'ラベル12枚選択
		xobjSvf.pLayoutFileName = "gjr230_2.xml"
	End If
	'データ抽出SQL
	xobjSvf.pSql = xSQL
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSysDateTime)
	End If


'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<SCRIPT language="javascript">
<!--
	ajButtonOn();
//-->
</SCRIPT>
<%

	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False,"parent.fraCommand.afPreview();")
	Else '<!-- SVF帳票作成 失敗 -->
		Call SendRunReportError()
	End If
	
	Call CloseAndCleanup()
			
End Function

%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/08 Rev 9.4.8 新規作成 by 鈴木
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	'エラー分別
	Select Case apintError
		Case 0
			apstrMsg = "検索データはありませんでした"
		Case 1
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select

%>
<SCRIPT language="javascript">
<!--
ajButtonOn();
//-->
</SCRIPT>
<BODY>
<TABLE width="100%" height="100%">
	<TR align="center" >
		<TD align=center>
			<STRONG><FONT color="red" size=3 ><% = apstrMsg %></FONT></STRONG></TD>
	</TR>
</TABLE>
</BODY>
</HTML>
<%
End Sub
%>
