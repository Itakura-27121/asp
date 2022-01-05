<%@ Language=VBScript %>
<% option explicit%>
<%Response.Buffer = TRUE%>
<%
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : レポートのプレビュー画面を作成
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする by山本
'*              : 2010/03/17 Ver 002 SVF化 by 鈴木
'*              : Rev.11.6.22 CK在庫管理対応 by 田坂
'*              : Rev 12.6.13 【案件No.369】[IBK] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*              : Rev 12.8.21 gjf029ダウンロード機能追加 by 酒匂
'*              : Rev 12.9.12 発注コメント機能追加対応 by tamura
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
	
	'■ 変数宣言
	Dim aplngShiireCd	'ﾛｸﾞｵﾝ仕入先CD
	Dim aplngEigyouCd	'営業所CD
	Dim aplngSelKigyoCd	'選択企業CD
	Dim apstrSelKigyoNm	'選択企業名称
	Dim apstrTenpoCdCSV	'選択店舗CD(カンマ区切り)
	Dim apintJyoken		'検索条件(0:発注日 1:納品日)
	Dim apstrHattyuYMD	'発注(納品)日付
	Dim apintNewPage	'改頁ﾌﾗｸﾞ(0:無し 1:店舗)
	Dim apstrSysDate	'ｼｽﾃﾑ日付
	
	Dim apstrLblNouhinbiDate	'納品日ラベル
	Dim apintHattyuCommentChkFlg	'発注コメント表示チェック (0:表示なし 1:表示あり)
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<title>受注確定照会（明細）</title>
<script language="javascript">
<!--    

function asCloseWin()
{
    top.window.close();
}

function ajPrevOn()
{
	switch ('<%=SESSION("PROCID")%>') {
	case '<%=P_CON_PROGRAM_ID_SHIIRE%>':
	//仕入先ログイン時
		opener.parent.fraCommand.meisaiimg.removeAttribute("disabled");
		opener.parent.fraCommand.meisaiimg.src="../images/meisai.gif";
		opener.parent.fraCommand.saikensakuimg.removeAttribute("disabled");
		opener.parent.fraCommand.saikensakuimg.src="../images/kensaku.gif";
		break;
	case '<%=P_CON_PROGRAM_ID_KIGYOU%>':
	//企業ログイン時
		parent.fraCommand.preview.removeAttribute("disabled");
		parent.fraCommand.preview.src="../images/preview.gif";
		parent.fraCommand.download.removeAttribute("disabled");
		parent.fraCommand.download.src="../images/download.gif";
		break;
	}

}

-->
</script>
</head>

<%
	'主処理
	Call asMain
%>

<%
Sub asMain()
	
On Error Resume Next
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	If cstr(Request("hidDownloadKigyo")) <> "1" Then 
	'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_H()
		apcntStatus = 20
	'☆☆☆　Satus表示　☆☆☆☆
	End If
	
	'ｼｽﾃﾑ値、引継値を取得
	Select Case SESSION("PROCID")
	Case P_CON_PROGRAM_ID_SHIIRE
	'仕入先ログイン時
		aplngShiireCd   = CLng(Trim(CStr(Session("wk_ComCd"))))
		aplngEigyouCd    = CLng(Trim(CStr(Session("wk_BrcCD"))))	'営業所CD
		aplngSelKigyoCd = CLng(Trim(CStr(Request("hidSelectKigyoCd"))))
		apstrSelKigyoNm = Trim(CStr(Request("hidKigyouNm")))
		apstrTenpoCdCSV = Trim(CStr(Request("chkSyoukai")))
		apintJyoken     = CInt(Trim(CStr(Request("hidrdoJyoken"))))
		apintNewPage    = CInt(Trim(CStr(Request("hidChgPage"))))
		apstrHattyuYMD  = Trim(CStr(Request("hidHattyubi")))
		if Trim(request("hidHattyuCommentChkFlg")) <> "" then
			apintHattyuCommentChkFlg = cint(request("hidHattyuCommentChkFlg"))
		else
			apintHattyuCommentChkFlg = 0
		end if
	Case P_CON_PROGRAM_ID_KIGYOU
	'企業ログイン時
		aplngShiireCd   = Request("selShiire")
		aplngSelKigyoCd = Session("wk_ComCd")
		apstrSelKigyoNm = afGetKigyouNM(aplngSelKigyoCd)
'		apstrTenpoCdCSV = 
		apintJyoken     = CInt(Trim(CStr(Request("rdoShitei"))))
		apintNewPage    = CInt(Trim(CStr(Request("radChgPage"))))
		apstrHattyuYMD  = cfFormatDate(Request("hidNen"),Request("hidTuki"),Request("hidHi"))
		apintHattyuCommentChkFlg = 0
	End Select
	apstrSysDate    = cfSetDatetime()								'システム日付
	
	'DB接続
	Call cfConnectDatabase()
	
	'納品日ラベル取得
	If Not afGetLblNouhinbiDate() Then
		apstrLblNouhinbiDate = "納品日"
	End If
	
	'操作監視履歴の登録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If
	
	If cstr(Request("hidDownloadKigyo")) <> "1" Then 
	'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(3)
	'☆☆☆　Satus表示　☆☆☆☆
	End If
	
	'ワークデータ登録処理実行
	If Not afInsertWkData() Then
		Exit Sub
	End If
	
	if apintHattyuCommentChkFlg = 1 then
		'発注コメントデータ登録処理実行
		If Not afInsertHattyuCommentData() Then
			Exit Sub
		End If
	end if
	
	If cstr(Request("hidDownloadKigyo")) <> "1" Then 
	'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_Bar(3)
	'☆☆☆　Satus表示　☆☆☆☆
	End If
	
	If cstr(Request("hidDownloadKigyo")) <> "1" Then
		'帳票出力処理実行
		Call afOpenRpt()
	Else
		'Download実行
		Call afDownload()
	End If

	'DB接続解除
	Call cfCloseDatabase
    
End Sub

'************************************************************************
'*  関数名		: afGetKigyouNM
'*  機能概要	: 企業名称を取得
'*  引数		: vKigyouCD：企業CD
'*  戻り値		: 企業名称
'*  備考		:
'*  更新履歴	: Rev.11.6.22 CK在庫管理対応 by 田坂
'************************************************************************
Function afGetKigyouNM(ByVal vKigyouCD)
	Dim xSql
	Dim xResult
	
On Error Resume Next

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     企業名称 "
	xSql = xSql & " FROM"
	xSql = xSql & "     M_企業 "
	xSql = xSql & " WHERE"
	xSql = xSql & "     企業CD = " & vKigyouCD

	'SQL実行
	xResult = ""
	Select Case cfGetSearchData(xSql,xResult,true)
		Case SQL_NG
			Call asOutputLogTxt("afGetKigyouNM","crw.asp",xSql)
			apintErrCd = P_CON_ERR_DATABASE_ERROR
			Call asErrorHTML
			Call cfCloseDatabase
			Exit Function
	End Select

	afGetKigyouNM = xResult
	
End Function

Function afGetLblNouhinbiDate()
'************************************************************************
'*	関数名		: Function afGetLblNouhinbiDate()
'*	機能概要	: 納品日ラベル取得
'*	引数		: 無し
'*	戻り値		: True:成功 False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.6.13 【案件No.369】[IBK] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
On Error Resume Next

	afGetLblNouhinbiDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	If Right(Trim(SESSION("PROCID")),1) = "9" Then
		xSql = xSql & " WHERE 企業区分=3"
	Else
		xSql = xSql & " WHERE 企業区分=2"
	End If
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='納品日'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apstrLblNouhinbiDate = "納品日"
		Case SQL_SUCCESS
			apstrLblNouhinbiDate = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function

'************************************************************************
'*  関数名　　	: Function afInsertWkData() 
'*  機能概要　	: ワークデータの登録
'*  引数　　　	: 
'*  戻り値　　	: True:成功 False:失敗
'*  備考　　　	:
'*  更新履歴　	: 2010/03/17 Ver 001 新規作成 By 鈴木
'*				: Rev.11.6.22 CK在庫管理対応 by 田坂
'*				: Rev 12.9.12 発注コメント機能追加対応 by tamura
'************************************************************************
Function afInsertWkData()
	Dim xSql
	
On Error Resume Next
	
	afInsertWkData = False
	
	objConn.commandTimeOut = 120
	
	'科目CD
	Dim xKamokuCD	'科目CD
	xKamokuCD = Request("selKamoku")
	
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVJ_受注確定照会"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 伝票番号"
	xSql = xSql & "     , 行番号"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名"
	xSql = xSql & "     , 指定日"
	xSql = xSql & "     , 明細日"
	xSql = xSql & "     , 食材CD"
	xSql = xSql & "     , 食材名"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 入数"
	xSql = xSql & "     , 数量"
	xSql = xSql & "     , 単位"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 部門名称"
	xSql = xSql & "     , 科目CD"
	xSql = xSql & "     , 科目名称"
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , S_入出荷予定伝票HF.企業伝票番号"
	xSql = xSql & "     , S_入出荷予定伝票MF.行番号"
	xSql = xSql & "     , S_入出荷予定伝票HF.店舗CD"
	xSql = xSql & "     , 店舗名称"
	If apintJyoken = 0 Then
		xSql = xSql & "     , S_入出荷予定伝票HF.発注日"
		xSql = xSql & "     , S_入出荷予定伝票HF.仕入日"
	Else
		xSql = xSql & "     , S_入出荷予定伝票HF.仕入日"
		xSql = xSql & "     , S_入出荷予定伝票HF.発注日"
	End If
	Select Case SESSION("PROCID")
    Case P_CON_PROGRAM_ID_SHIIRE    '仕入先ログイン時
	    xSql = xSql & "     , S_入出荷予定伝票MF.業者食材CD"
	    xSql = xSql & "     , CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN 業者食材名称 ELSE 新業者食材名称 END AS 業者食材名称"
	Case P_CON_PROGRAM_ID_KIGYOU    '企業ログイン時
	    xSql = xSql & "     , S_入出荷予定伝票MF.企業食材CD"
	    xSql = xSql & "     , VM_企業店舗食材.企業食材名称"
	End Select
	xSql = xSql & "     , CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN 規格 ELSE 新規格 END AS 規格"
	xSql = xSql & "     , CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN 発注入数 ELSE 新発注入数 END AS 発注入数"
	xSql = xSql & "     , S_入出荷予定伝票MF.発注数量"
	xSql = xSql & "     , CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN W_発注単位.単位名称 ELSE W_新発注単位.単位名称 END AS 単位名称"
	xSql = xSql & "     , CASE WHEN S_入出荷予定伝票HF.部門CD = 0 OR S_入出荷予定伝票HF.部門CD IS NULL THEN NULL ELSE S_入出荷予定伝票HF.部門CD END AS 部門CD"
	xSql = xSql & "     , M_部門.部門名称"
	If Request("idchkKamokuTanni") Then
		xSql = xSql & "     , S_入出荷予定伝票HF.科目CD"
		xSql = xSql & "     , M_科目.科目名称"
	Else
		xSql = xSql & "     , 0 科目CD"
		xSql = xSql & "     , '' 科目名称"
	End If
	xSql = xSql & "  FROM S_入出荷予定伝票HF"
	xSql = xSql & "  INNER JOIN"
	xSql = xSql & "       S_入出荷予定伝票MF"
	xSql = xSql & "    ON S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号"
	xSql = xSql & "   AND S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票MF.企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       VM_企業店舗食材"
	xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = VM_企業店舗食材.企業CD"
	xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD = VM_企業店舗食材.店舗CD"
    xSql = xSql & "   AND S_入出荷予定伝票MF.企業食材CD = VM_企業店舗食材.企業食材CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_科目"
	xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = M_科目.企業CD"
	xSql = xSql & "   AND S_入出荷予定伝票HF.科目CD = M_科目.科目CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位 W_発注単位"
	xSql = xSql & "    ON VM_企業店舗食材.発注単位 = W_発注単位.単位CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位 W_新発注単位"
	xSql = xSql & "    ON VM_企業店舗食材.新発注単位 = W_新発注単位.単位CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_部門"
	xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = M_部門.企業CD"
	xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD = M_部門.店舗CD"
	xSql = xSql & "   AND S_入出荷予定伝票HF.部門CD = M_部門.部門CD"
	Select Case SESSION("PROCID")
	'企業ログイン時
	Case P_CON_PROGRAM_ID_KIGYOU
		'※伝票明細に１つでも左記マスタに登録された食材があれば伝票は表示対象とする。伝票単位で出力有無が決まる。
		xSql = xSql & " INNER JOIN (SELECT S_入出荷予定伝票MF.企業CD"
		xSql = xSql & "                   ,S_入出荷予定伝票MF.企業伝票番号"
		xSql = xSql & "                   , M_食材在庫情報_卸.業者CD"
		xSql = xSql & "               FROM S_入出荷予定伝票MF"
		xSql = xSql & "              INNER JOIN M_食材在庫情報_卸"
		xSql = xSql & "                 ON S_入出荷予定伝票MF.企業CD = M_食材在庫情報_卸.企業CD"
		xSql = xSql & "                AND S_入出荷予定伝票MF.業者食材CD = M_食材在庫情報_卸.業者食材CD"
		xSql = xSql & "                AND M_食材在庫情報_卸.在庫管理区分1 <> 0"
		xSql = xSql & "              WHERE S_入出荷予定伝票MF.企業CD = " & aplngSelKigyoCd
		xSql = xSql & "              GROUP BY S_入出荷予定伝票MF.企業CD"
		xSql = xSql & "                      ,S_入出荷予定伝票MF.企業伝票番号"
		xSql = xSql & "                      ,M_食材在庫情報_卸.業者CD) TBL_食材在庫情報_卸"
		xSql = xSql & "    ON (S_入出荷予定伝票HF.企業CD=TBL_食材在庫情報_卸.企業CD"
		xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号=TBL_食材在庫情報_卸.企業伝票番号)"
		xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD = TBL_食材在庫情報_卸.業者CD"
	'仕入先ログイン時
	Case P_CON_PROGRAM_ID_SHIIRE
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       (SELECT 企業CD,店舗CD,仕入先CD,営業所CD,0 as chk_Cd FROM M_仕入先営業所設定 WHERE 仕入先CD =" & Session("wk_ComCD")
		xSql = xSql & "            UNION"
		xSql = xSql & "        SELECT S_入出荷予定伝票HF.企業CD,S_入出荷予定伝票HF.店舗CD,S_入出荷予定伝票HF.仕入先CD,仕入先営業所CD as 営業所CD,1 as chk_Cd "
		xSql = xSql & " 		 FROM S_入出荷予定伝票HF ,M_仕入先営業所設定"
		xSql = xSql & " 		WHERE S_入出荷予定伝票HF.仕入先CD =" & Session("wk_ComCD")
		If apintJyoken = 0 Then
			'受注日
			xSql = xSql & "       AND 発注日 = '" & apstrHattyuYMD &  "'" 
		else
			'納品日
			xSql = xSql & "       AND 仕入日 = '" & apstrHattyuYMD &  "'" 
		End if
		xSql = xSql & "           AND 仕入先営業所CD =" & Session("wk_BrcCD")
		xSql = xSql & "           AND S_入出荷予定伝票HF.企業CD = M_仕入先営業所設定.企業CD"
		xSql = xSql & "           AND S_入出荷予定伝票HF.店舗CD = M_仕入先営業所設定.店舗CD"
		xSql = xSql & "           AND S_入出荷予定伝票HF.仕入先CD = M_仕入先営業所設定.仕入先CD"
		xSql = xSql & "           AND S_入出荷予定伝票HF.仕入先営業所CD <> M_仕入先営業所設定.営業所CD"
		xSql = xSql & "       ) TMP_営業所"
		xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = TMP_営業所.企業CD"
		xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD = TMP_営業所.店舗CD"
		xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD = TMP_営業所.仕入先CD"
	End Select
	xSql = xSql & " WHERE S_入出荷予定伝票HF.企業CD   = " & aplngSelKigyoCd
	If aplngShiireCd <> "NOSELECT" Then
		xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先CD = " & aplngShiireCd
	End If

	If SESSION("PROCID") = P_CON_PROGRAM_ID_SHIIRE Then
	'仕入先ログイン時
	
	'営業所設定
		xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先営業所CD =" & aplngEigyouCd
		If aplngEigyouCd = 0 Then
			'営業所CD=0
			xSql = xSql & " AND (TMP_営業所.営業所CD IS NULL OR TMP_営業所.CHK_CD = 1)"
		Else
			xSql = xSql & " AND (TMP_営業所.営業所CD = " & aplngEigyouCd & " OR TMP_営業所.CHK_CD = 1)"
		End If
		
	'店舗,価格は仕入先ログイン時のみ条件に入れる、企業ログイン時は条件に入れない
		xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD  IN ( " & apstrTenpoCdCSV & ")"
		If xKamokuCD <> "NOSELECT" Then
			xSql = xSql & "   AND S_入出荷予定伝票HF.科目CD = " & xKamokuCD
		End If
	End If
	If apintJyoken = 0 Then
		xSql = xSql & "   AND S_入出荷予定伝票HF.発注日 = '" & apstrHattyuYMD &  "'" 
	Else
		xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 = '" & apstrHattyuYMD &  "'" 
		xSql = xSql & "   AND S_入出荷予定伝票HF.発注日 <> ''" 		
	End If
	'SQL実行
	objConn.execute xSql
	If Err <> 0 Then
		Call asOutputLogTxt("afInsertWkData","crw.asp",xSql)
		Call ErrorHTML(P_CON_ERR_DATABASE_ERROR)
		Exit Function
	End If
	
	'正常終了
	afInsertWkData = True
End Function
%>
<%

'************************************************************************
'*  関数名　　	: Function afInsertHattyuCommentData() 
'*  機能概要　	: 発注コメントデータの登録
'*  引数　　　	: 
'*  戻り値　　	: True:成功 False:失敗
'*  備考　　　	:
'*  更新履歴　	: Rev.12.9.12 新規作成 by tamura
'*				: 
'************************************************************************
Function afInsertHattyuCommentData()
	Dim xSql
	
On Error Resume Next
	
	afInsertHattyuCommentData = False
	
	objConn.commandTimeOut = 120
	
	'科目CD
	Dim xKamokuCD	'科目CD
	xKamokuCD = Request("selKamoku")
	
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO SVJ_受注確定照会"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 伝票番号"
	xSql = xSql & "     , 行番号"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名"
	xSql = xSql & "     , 指定日"
	xSql = xSql & "     , 明細日"
	xSql = xSql & "     , 食材CD"
	xSql = xSql & "     , 食材名"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 入数"
	xSql = xSql & "     , 数量"
	xSql = xSql & "     , 単位"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 部門名称"
	xSql = xSql & "     , 科目CD"
	xSql = xSql & "     , 科目名称"
	xSql = xSql & "     , 発注コメントID"
	xSql = xSql & "     , 発注コメント日付"
	xSql = xSql & "     , 発注コメント"
	xSql = xSql & "     , 発注コメント配送パターンCD"
	xSql = xSql & "     , 発注コメント当日フラグ"
	xSql = xSql & "     , 出力内容フラグ"
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , H_発注コメントF.店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     ,'" & apstrHattyuYMD &  "' AS 指定日" 
	xSql = xSql & "     ,'' AS 明細日 "
    xSql = xSql & "     , '' AS 業者食材CD"
    xSql = xSql & "     , '' AS 業者食材名称"
	xSql = xSql & "     , '' AS 規格"
	xSql = xSql & "     , 0 AS 発注入数"
	xSql = xSql & "     , 0 AS 発注数量"
	xSql = xSql & "     , '' AS 単位名称"
	xSql = xSql & "     , H_発注コメントF.部門CD"
	xSql = xSql & "     , M_部門.部門名称"
	xSql = xSql & "     , 0 AS 科目CD"
	xSql = xSql & "     , '' AS 科目名称"
	xSql = xSql & "     , ID"
	If apintJyoken = 0 Then
		xSql = xSql & " , RIGHT(H_発注コメントF.納品日,5) + ' (' + left(datename(weekday,H_発注コメントF.納品日),1) + ')' AS 発注コメント日付" 
	Else
		xSql = xSql & " , RIGHT(H_発注コメントF.発注日,5) + ' (' + left(datename(weekday,H_発注コメントF.発注日),1) + ')' AS 発注コメント日付" 
	End If
	xSql = xSql & "     , 発注コメント + '(' + (CASE WHEN H_発注コメントF.配送パターンCD = 0 THEN '基本配送' ELSE 配送パターン名称 END) + (CASE WHEN 当日フラグ = 1 THEN '(当日配送)' ELSE '' END) + ')'"
	xSql = xSql & "     , H_発注コメントF.配送パターンCD"
	xSql = xSql & "     , H_発注コメントF.当日フラグ"
	xSql = xSql & "     , 0 "
	xSql = xSql & "  FROM H_発注コメントF"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "   ON H_発注コメントF.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND H_発注コメントF.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_部門"
	xSql = xSql & "    ON H_発注コメントF.企業CD = M_部門.企業CD"
	xSql = xSql & "   AND H_発注コメントF.店舗CD = M_部門.店舗CD"
	xSql = xSql & "   AND H_発注コメントF.部門CD = M_部門.部門CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_仕入先配送パターン"
	xSql = xSql & "    ON H_発注コメントF.企業CD = M_仕入先配送パターン.企業CD"
	xSql = xSql & "   AND H_発注コメントF.仕入先CD = M_仕入先配送パターン.仕入先CD"
	xSql = xSql & "   AND H_発注コメントF.配送ﾊﾟﾀｰﾝCD = M_仕入先配送パターン.配送ﾊﾟﾀｰﾝCD"

	
	xSql = xSql & " WHERE H_発注コメントF.企業CD   = " & aplngSelKigyoCd
	xSql = xSql & "   AND H_発注コメントF.仕入先CD = " & aplngShiireCd	
	xSql = xSql & "   AND H_発注コメントF.店舗CD  IN ( " & apstrTenpoCdCSV & ")"
	'日付指定
	If apintJyoken = 0 Then
		xSql = xSql & "   AND H_発注コメントF.発注日 = '" & apstrHattyuYMD &  "'" 
	Else
		xSql = xSql & "   AND H_発注コメントF.納品日 = '" & apstrHattyuYMD &  "'" 
	End If
	xSql = xSql & "   AND H_発注コメントF.締フラグ = 1"
	'営業所
	xSql = xSql & "   AND H_発注コメントF.営業所CD = " & aplngEigyouCd
	'SQL実行
	objConn.execute xSql
	If Err <> 0 Then
		Call asOutputLogTxt("afInsertHattyuCommentData","crw.asp",xSql)
		Call ErrorHTML(P_CON_ERR_DATABASE_ERROR)
		Exit Function
	End If
	
	'正常終了
	afInsertHattyuCommentData = True
End Function
%>

<%
Function afOpenRpt()
'************************************************************************
'*  関数名　　	: Function afOpenRpt() 
'*  機能概要　	: レポート表示
'*  引数　　　	: 無し
'*  戻り値　　	: true : 成功  false : 失敗
'*  備考　　　	:
'*  更新履歴　	: 2010/03/17 Ver 001 新規作成 by 鈴木
'*				: Rev.11.6.22 CK在庫管理対応 by 田坂
'*				: Rev 12.9.12 発注コメント機能追加対応 by tamura
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afOpenRpt = False
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT *"
	If apintNewPage = 0 Then
		xSql = xSql & ", 0 AS 改ページキー"
	Else
		xSql = xSql & ", 店舗CD AS 改ページキー"
	End If
	xSql = xSql & "  FROM SVJ_受注確定照会"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       店舗CD"
	if apintHattyuCommentChkFlg = 1 then
		xSql = xSql & "     , isnull(部門CD,0)"
	else
		xSql = xSql & "     , 部門CD"
	end if
	xSql = xSql & "     , 科目CD"
	xSql = xSql & "     , 伝票番号"
	xSql = xSql & "     , 行番号"
	xSql = xSql & "     , 食材CD"
	if apintHattyuCommentChkFlg = 1 then
		xSql = xSql & " ,出力内容フラグ,発注コメント日付,発注コメント配送パターンCD,発注コメント当日フラグ desc,発注コメントID"
	end if
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, True)
		Case SQL_NG
		    Call asOutputLogTxt("afOpenRpt","crw.asp",xSql)
			Call ErrorHTML(P_CON_ERR_DATABASE_ERROR)
			Exit Function
		Case SQL_DATA_NONE
			'操作監視履歴(検索終了)
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(True, apstrSysDate)
			End If
			Call ErrorHTML(1)
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	if apintHattyuCommentChkFlg = 1 then
		xobjSvf.pLayoutFileName = "gjf020_2.xml"
	else
		xobjSvf.pLayoutFileName = "gjf020.xml"
	end if
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	xobjSvf.AddItemAssign "企業CD", aplngSelKigyoCd
	xobjSvf.AddItemAssign "企業名", apstrSelKigyoNm
	If apintJyoken = 0 Then
		xobjSvf.AddItemAssign "Text指定日", "発注日"
		xobjSvf.AddItemAssign "Text明細日", apstrLblNouhinbiDate
'		if apintHattyuCommentChkFlg = 1 then
'			xobjSvf.AddItemAssign "発注コメント日付ラベル", apstrLblNouhinbiDate
'		end if
	Else
		xobjSvf.AddItemAssign "Text指定日", apstrLblNouhinbiDate
		xobjSvf.AddItemAssign "Text明細日", "発注日"
'		if apintHattyuCommentChkFlg = 1 then
'			xobjSvf.AddItemAssign "発注コメント日付ラベル", "発注日"
'		end if
	End If
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	'If (bRunSuccess And PG_KANSHI="ON") Then
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(True, apstrSysDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F
	Call csClsPGSTATUS
'☆☆☆　Satus表示　☆☆☆☆	

%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%	
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Select Case SESSION("PROCID")
		Case P_CON_PROGRAM_ID_SHIIRE
		'仕入先ログイン時
			Call SendActiveXHTML_PDF(True, "opener.parent.fraCommand.afPreview();")
		Case P_CON_PROGRAM_ID_KIGYOU
		'企業ログイン時
			Call SendActiveXHTML_PDF(False, "parent.fraCommand.asjPreviewKigyou();")
		End Select
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	
	afOpenRpt = True
End Function
%>

<%
Function afDownload()
'************************************************************************
'*  関数名　　	: Function afDownload() 
'*  機能概要　	: CSVダウンロード
'*  引数　　　	: 無し
'*  戻り値　　	: true : 成功  false : 失敗
'*  備考　　　	:
'*  更新履歴　	: Rev 12.8.21 新規作成（gjf029ダウンロード機能追加） by 酒匂
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xResult
	Dim xintTempCnt
	Dim xTempTbl()
	Dim xDataTbl()
	Dim xstrGroup
	Dim xSelect
	Dim xDownNm
	
On Error Resume Next

	afDownload = false
	
	xDownNm = "S_Jyucyu"
	
	'ﾌｨｰﾙﾄﾞ名取得
	xSql = "SELECT dbo.syscolumns.name,CASE WHEN dbo.syscolumns.xtype=167 THEN 0 ELSE 1 END " & _
	   "FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON " & _
	   "dbo.sysobjects.id=dbo.syscolumns.id " & _
	   "WHERE dbo.sysobjects.name= 'VJ_受注データDL' " & _
	   "ORDER BY dbo.syscolumns.colorder"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xTempTbl, False)
		Case SQL_NG
		    Call asOutputLogTxt("afDownload","crw.asp",xSql)
			Call ErrorHTML(P_CON_ERR_DATABASE_ERROR)
			Exit Function
		Case SQL_DATA_NONE
			'操作監視履歴(検索終了)
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(True, apstrSysDate)
			End If
			Call ErrorHTML(1)
			Exit Function
	End Select	

	'ダウンロード項目の設定
	For xIdx = 0 To Ubound(xTempTbl, 2)
		Select Case xTempTbl(0,xIdx)
			Case Else
				If xIdx = 0 Then
					xSelect = "VJ_受注データDL." & xTempTbl(0,xIdx)
				Else
					xSelect = xSelect & "," & "VJ_受注データDL." & xTempTbl(0,xIdx)
				End If
		End Select
	Next	

	xSql = "SELECT DISTINCT " & xSelect
	xSql = xSql & " FROM VJ_受注データDL "
	xSql = xSql & " INNER JOIN SVJ_受注確定照会"
	xSql = xSql & "   ON  VJ_受注データDL.伝票番号=SVJ_受注確定照会.伝票番号"
	xSql = xSql & "   AND VJ_受注データDL.行番号=SVJ_受注確定照会.行番号" 	
	xSql = xSql & "   AND VJ_受注データDL.発注企業コード=" & aplngSelKigyoCd
	xSql = xSql & "   AND SVJ_受注確定照会.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND SVJ_受注確定照会.作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY 発注企業コード,伝票番号,行番号"

	'検索データの取得
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xDataTbl, False)
		Case SQL_NG
		    Call asOutputLogTxt("afDownload","crw.asp",xSql)
			Call ErrorHTML(P_CON_ERR_DATABASE_ERROR)
			Exit Function
		Case SQL_DATA_NONE
			'操作監視履歴(検索終了)
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(True, apstrSysDate)
			End If
			Call ErrorHTML(1)
			Exit Function
	End Select	
	
	'ヘッダの納品日を置換
	For xIdx = 0 To UBound(xTempTbl, 2)
		xTempTbl(0, xIdx) = Replace(xTempTbl(0, xIdx), "納品日", apstrLblNouhinbiDate)
	Next	

	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(True, apstrSysDate)
	End If

	'ダウンロード
	Call csDownLoad(xTempTbl, xDataTbl, xDownNm, False, False)

	afDownload = true
	
End Function
%>

<%
Sub ErrorHTML(vErrCd)
'************************************************************************
'*  関数名　　	: Sub asDataNone_HTML() 
'*  機能概要　	: 検索データ無し時のHTML文作成
'*  引数　　　	: vErrCd：エラーコード
'*  備考　　　	:
'*  更新履歴　	: 2001/01/10 Ver 001 版数を001とする  by 山本
'*				: Rev.11.6.22 CK在庫管理対応 by 田坂
'************************************************************************
	Dim xMsg

	If cstr(Request("hidDownloadKigyo")) <> "1" Then 	
	'☆☆☆　Satus表示　☆☆☆☆
		Call csSetPGSTATUS_F
		Call csClsPGSTATUS
	'☆☆☆　Satus表示　☆☆☆☆
	End If
	
	Select Case vErrCd
		Case 1
			xMsg = "検索データはありませんでした"
		Case Else
			xMsg = "処理がタイムアウトになりました"
	End Select
%>
<body onload="ajPrevOn();">
<table width="100%" height="100%">
<tr align="center" >
	<td align="center">
		<strong><font color="red" ><%= xMsg%></font></strong>
<%
Select Case SESSION("PROCID")
'仕入先ログイン時
Case P_CON_PROGRAM_ID_SHIIRE
%>
		<form target="RptFrame">
			<input type="button" value="閉じる" style="height:25px; width:80px;" onclick="asCloseWin();">
		</form>
<%
End Select
%>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>