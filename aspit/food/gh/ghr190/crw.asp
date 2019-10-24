<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Buffer = TRUE%>
<%
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
dim intPopChack
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*	ファイル名	: crw.asp
'*	版数		: 007
'*	機能概要	: 入荷予定一覧のプレビュー画面を作成
'*	備考		:
'*	更新履歴	: 2001/03/13 Ver 001 版数を001とする  by 田中
'*				: 2005/05/20 Ver 002 科目対応  by toho大森
'*				: 2005/08/04 Ver 003 店舗選択なしでの表示遅延不具合修正  by toho大森
'*				: 2007/03/23 Ver 004 発注実績/入出荷一覧改善  by 飯塚
'*				: 2007/08/21 Ver 005 出力順に項目を追加 by 安倍
'*				: 2008/05/26 Ver 006 速度改善 by 安倍
'*				: 2009/02/19 Ver 007 ﾚｽﾎﾟﾝｽ改善(WK作成→EXEに変更) by 土井
'*				: 2010/03/04 Ver 008 SVF化 by 鈴木
'*				: 2011/03/22 Rev 11.3.22 iPad/iPhone対応 by 神田
'*				: Rev 12.6.26 【案件No.369】[アイビイケイ] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'*				: 2012/12/25 Rev 12.12.25 帳票のポップアップ機能追加　by 渡邉
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<title>入荷予定一覧</title>
</head>
<script language="javascript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//ｽﾃｰﾀｽｳｨﾝﾄﾞｳ表示
var subWin
function csOpenStatusWin(xSession,xCreDate,xCount,xExeData,xStyle){
	var url
	var option
	var intLeft
	var intTop

	intLeft = (screen.width - 400) / 2;
	intTop = (screen.height - 100) / 2;
	if(intLeft<0) intLeft = 0;
	if(intTop<0) intTop = 0;
	
	url = '../../common/status.asp';
	url = url + '?int_SessionID=' + xSession + '&str_creDate=' + xCreDate + '&int_count=' + xCount + '&str_exe=' + xExeData + '&str_style=' + xStyle;

	option = 'width=400,height=100,left=' + intLeft + ',top=' + intTop + ','
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)

}

function ajPrevOn(){

	parent.fraCommand.preview.disabled=false;
	parent.fraCommand.preview.src="../images/preview.gif";
}

//出力用aspをオープンする
function asChangeRpt(){	
	//RptWinは第3ｳｲﾝﾄﾞｳの名前
	Win = window.open("","RptFrame","width=789,height=545,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	document.frmSyuturyoku.target = "RptFrame";
	document.frmSyuturyoku.submit();
}

// ｳｲﾝﾄﾞｳを閉じる
var Win
function asWindowChk()
{
	if (Win==null){
		return true;
	}
	if (Win.closed){
		return true;
	}else{
		Win.close();
	}
}

//-->
</script>
<%
	'■ 変数宣言
	Dim apstrSysDate	'システム日付
	Dim apintPhase		'動作ﾌﾗｸﾞ(0:プレビュー押下遷移, 1:Exe正常終了, 998:Exeデータ無し, 999:Exe内DBｴﾗｰ)
	Dim apintError
	
	Dim apstrLblNouhinbiDate	'納品日ラベル
	Dim apstrReqPop				'出力設定(0:通常 1:ポップアップ)
	
	'■ 定数宣言
	Const P_CON_PROGRAMCHKID = "GHR19"	'プログラムIDチェック用文字列
	
	'クッキー処理
	Call csGetCookie()
	
	'主処理
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*	関数名		: asMain() 
'*	機能概要	: ﾒｲﾝ処理
'*	引数		: 無し
'*	備考		:
'*	更新履歴	: 2005/03/18 Ver 001 版数を001とする  by 山村
'*				: 2007/03/23 Rev 7.3.23 「仕入先」追加  by 飯塚
'*				: 2009/02/19 Rev 9.2.19 ﾚｽﾎﾟﾝｽ改善(WK作成→EXEに変更) by 土井
'************************************************************************	

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'プログラムIDチェック
	If Not afProgramIDChk Then Exit Sub
	
	
	'動作ﾌﾗｸﾞ取得
	apintPhase = CInt(Trim(CStr(Request("hidPhase"))))
	'システム日付
	apstrSysDate = Trim(CStr(Request("hidDateTime")))
	If apstrSysDate = "" Then
		apstrSysDate = cfSetDatetime()
	End If
	
	apstrReqPop        = CInt(Trim(CStr(Request("hidPop"))))			'ポップアップ表示
	intPopChack		   = CInt(Trim(CStr(Request("hidCheckPop"))))

	Select Case apintPhase
		Case 0		'プレビュー押下遷移
			
			' 操作監視履歴に開始を記録
			If PG_KANSHI = "ON" Then
				Call cfSrchWriteLog(True, apstrSysDate)
			End If
			
			'ワークテーブル作成
			Call asRunExe()
		
		Case 1,2	'EXE処理終了:正常終了
			if apstrReqPop = 1 and intPopChack = 0 then
				
			asEditHTML()
				
			%>				
			<script language="javascript">
			<!--
				asChangeRpt();
			-->
			</script>
			<%				
			
				Exit Sub
			end if
		
			'ワークデータの表示企業名を取得
			If Not afUpdateWkData() Then
				asDisplayMsg(99)
				Exit Sub
			End If
			
			'レポート表示
			Call asOpenRpt()
	
		Case 998	'EXE処理終了:データ無し
			asDisplayMsg(1)
			
		Case 999	'EXE処理終了:エラー
			asDisplayMsg(99)
			
	End Select

End Sub

Sub asRunExe
'************************************************************************
'*	関数名		: Sub asRunExe
'*	版数		: 005
'*	機能概要	: WK作成処理のEXE起動
'*	引数		: なし
'*  備考		:
'*	更新履歴	: 2005/03/18 Ver 001 版数を001とする  by 山村
'*				: 2005/05/20 Ver 002 科目対応  by toho大森
'*				: 2005/08/04 Ver 003 店舗選択なしでの表示遅延不具合修正  by toho大森
'*				: 2007/03/23 Ver 004 「仕入先」追加、エラーログ出力追加  by 飯塚
'*				: 2009/02/19 Ver 005 ﾚｽﾎﾟﾝｽ改善(WK作成→EXEに変更) by 土井
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
	Dim xEXE
	Dim xstrCommand
	Dim xstrSelTenpo
	Dim xstrSelYMD
	Dim xHattyuCommentFlg
	
	'前画面入力値取得
	'引継店舗CD
	xstrSelTenpo = Trim(CStr(Request("selTenpo")))
	If CStr(xstrSelTenpo) = "0" Then
		xstrSelTenpo = "NOSELECT"
	End If
	'引継指定日
	xstrSelYMD = ""
	xstrSelYMD = xstrSelYMD & Trim(CStr(Request("selYear")))
	xstrSelYMD = xstrSelYMD & "/" & Right("00" & Trim(CStr(Request("selMonth"))), 2)
	xstrSelYMD = xstrSelYMD & "/" & Right("00" & Trim(CStr(Request("selDay"))), 2)
	
	'発注コメント表示有無
	'発注コメント表示にチェック かつ 出力順が"仕入先, ～ " かつ 表示内容が数量以外は、発注コメントは出力しない。
	if Trim(CStr(Request("hidHattyuCommentChkFlg"))) = "1" _
		and (Trim(CStr(Request("hidOrder"))) = 4 or Trim(CStr(Request("hidOrder"))) = 5 or Trim(CStr(Request("hidOrder"))) = 6) _
		and (Trim(CStr(Request("hidDispNaiyou"))) = 0) then
		xHattyuCommentFlg = 1
	else
		xHattyuCommentFlg = 0
	end if
	
	'ghp190.exe に渡すパラメータ作成
	xstrCommand = ""
	xstrCommand = xstrCommand & CStr(Session("wk_ComCD"))					'自企業
	xstrCommand = xstrCommand & "," & Session.SessionID						'ｾｯｼｮﾝID
	xstrCommand = xstrCommand & "," & apstrSysDate							'作成日時
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("hidKubun")))		'出力区分(0:発注実績, 1:入荷予定)
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("hidTani")))		'表示単位(0:発注単位, 1:単価単位)
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("hidDisp")))		'食材CD表示
	xstrCommand = xstrCommand & "," & xstrSelYMD							'基点納品日
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("selKikan")))		'表示期間
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("hidDispNaiyou")))	'表示内容
	if SESSION("PROCID") = "GHR192" then
		xstrCommand = xstrCommand & "," & clng(right(Trim(CStr(Request("selKigyo"))),8))		'企業CD
		if right(xstrSelTenpo,4) ="0000" then
			xstrCommand = xstrCommand & ",NOSELECT"									'店舗CD
		else
			xstrCommand = xstrCommand & "," & right(xstrSelTenpo,12)					'店舗CD
		end if
	else
		xstrCommand = xstrCommand & "," & Trim(CStr(Request("selKigyo")))		'企業CD
		xstrCommand = xstrCommand & "," & xstrSelTenpo							'店舗CD
	end if
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("selBumon")))		'部門CD
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("selKamoku")))		'科目CD
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("selShiire")))		'仕入先CD
	xstrCommand = xstrCommand & "," & Trim(CStr(Request("hidOrder")))		'出力順
	xstrCommand = xstrCommand & "," & Session("LogonID")					'ﾛｸﾞｲﾝﾕｰｻﾞID
	xstrCommand = xstrCommand & "," & Session("PROCID")						'プログラムID
	xstrCommand = xstrCommand & "," & ASPIT_TYPE							'DB接続タイプ
	xstrCommand = xstrCommand & "," & xHattyuCommentFlg		'発注コメント表示フラグ(0:表示しない, 1:表示する)

	'ghp190.exe 起動コマンド
	xEXE="ghp190.exe " & xstrCommand
	
	'HTML生成
%>
<script language="JavaScript">
<!--
			
// ステータスウィンドウをポップアップ表示 + Exe起動
csOpenStatusWin('<%= Session.SessionID%>','<%= apstrSysDate%>',5,'<%= xEXE%>','<%= ORDER_STYLESHEET%>','<%= apstrReqPop%>');

// Exe終了時呼び出し処理
function csExecute(xFlg){

	switch (xFlg)
	{
		case 100:
			document.frmSyuturyoku.hidPhase.value="1";
			break;
		case 998:	//データなし
			document.frmSyuturyoku.hidPhase.value="998";
			break;
		case 999:	//データベースエラー
			document.frmSyuturyoku.hidPhase.value="999";
	}
	document.frmSyuturyoku.submit();
}
-->
</script>
<body>
<form action="crw.asp" method="POST" name="frmSyuturyoku" target="_self" onsubmit="return false">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidDateTime"   value="<%= apstrSysDate%>">
	<input type="hidden" name="hidKubun"      value="<%= Request("hidKubun")%>">
	<input type="hidden" name="hidOrder"      value="<%= Request("hidOrder")%>">
	<input type="hidden" name="hidFormat"     value="<%= Request("hidFormat")%>">
	<input type="hidden" name="hidDisp"       value="<%= Request("hidDisp")%>">
	<input type="hidden" name="hidTani"       value="<%= Request("hidTani")%>">
	<input type="hidden" name="selKikan"      value="<%= Request("selKikan")%>">
	<input type="hidden" name="hidDispNaiyou" value="<%= Request("hidDispNaiyou")%>">
	<input type="hidden" name="hidNouhinDay"  value="<%= xstrSelYMD%>">
	<input type="hidden" name="hidHattyuCommentChkFlg"      value="<%= Request("hidHattyuCommentChkFlg")%>">	
	<input type="hidden" name="hidPop"        value="<%= apstrReqPop%>">
	<input type="hidden" name="hidCheckPop"   value="0">
</form>
</body>
<%
End Sub

Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*			  : 2012/12/25 Rev 12.12.25 帳票のポップアップ機能追加　by 渡邉
'************************************************************************

'HTML作成
%>
<body  onUnload="asWindowChk();">
	<form action="crw.asp" method="POST" name="frmSyuturyoku"   target="_self" onsubmit="return false">
		<input type="hidden" name="hidPhase"      value="1">
		<input type="hidden" name="hidDateTime"   value="<%= apstrSysDate%>">
		<input type="hidden" name="hidKubun"      value="<%= Request("hidKubun")%>">
		<input type="hidden" name="hidOrder"      value="<%= Request("hidOrder")%>">
		<input type="hidden" name="hidFormat"     value="<%= Request("hidFormat")%>">
		<input type="hidden" name="hidDisp"       value="<%= Request("hidDisp")%>">
		<input type="hidden" name="hidTani"       value="<%= Request("hidTani")%>">
		<input type="hidden" name="selKikan"      value="<%= Request("selKikan")%>">
		<input type="hidden" name="hidDispNaiyou" value="<%= Request("hidDispNaiyou")%>">
		<input type="hidden" name="hidNouhinDay"  value="<%= Request("hidNouhinDay")%>">
		<input type="hidden" name="hidHattyuCommentChkFlg"      value="<%= Request("hidHattyuCommentChkFlg")%>">	
		<input type="hidden" name="hidPop"        value="<%= apstrReqPop%>">
		<input type="hidden" name="hidCheckPop"   value="1">
		</form>
		</center>
</body>
</html>
<%
end sub


Function afUpdateWkData()
'************************************************************************
'*	関数名		: Function afUpdateWkData() 
'*	機能概要	: WKデータ更新
'*	引数		: 無し
'*	戻り値		: True:成功、False:失敗
'*	備考		: 
'*	更新履歴	: 2010/03/04 Ver 001 新規作成 by 鈴木
'************************************************************************
	Dim xSql
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	
	afUpdateWkData = False
	
On Error Resume Next
	
	'DB接続
	Call cfConnectDatabase
	
	Select Case CInt(Trim(CStr(Request("hidOrder"))))
		Case 7, 11, 13, 14, 15, 16
			'企業名のみ表示の場合
			xSql = ""
			xSql = xSql & "UPDATE SVH_入荷予定一覧"
			xSql = xSql & "   SET 企業CDL   = SVH_入荷予定一覧.企業CD"
			xSql = xSql & "     , 企業名称L = M_企業.企業略称"
			xSql = xSql & "  FROM SVH_入荷予定一覧"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_企業"
			xSql = xSql & "    ON SVH_入荷予定一覧.企業CD = M_企業.企業CD"
			xSql = xSql & " WHERE SVH_入荷予定一覧.SESSIONID    = '" & Session.SessionID & "'" 
			xSql = xSql & "   AND SVH_入荷予定一覧.作成日時     = '" & apstrSysDate & "'"
			xSql = xSql & "   AND SVH_入荷予定一覧.帳票出力ﾌﾗｸﾞ = 1"
			'Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Debug",SESSION("PROCID"))
			
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintError = 99
				Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Call cfCloseDatabase
				Exit Function
			End If
			
			
		Case Else
			'★ その他の場合 ★
			
			'帳票表示設定を取得
			If Not cfGetRptDispConf(Session("wk_ComCd"), Session("wk_BrcCd"), Session("wk_ComType"), "SVH_入荷予定一覧", "企業CD", "店舗CD" _
								, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
								, xstrItemTenpoNM, False) Then
				'エラー
				apintError = 99
				Call csOutputLogTxt(err.number, "afUpdateWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
				Call cfCloseDatabase
				Exit Function
			End If
			
			'各種名称を更新
			xSql = ""
			xSql = xSql & "UPDATE SVH_入荷予定一覧"
			xSql = xSql & "   SET 店舗名称  = " & xstrItemTenpoNM
			xSql = xSql & "     , 企業CDL   = " & xstrItemKigyoCD_L
			xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
			xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
			xSql = xSql & "  FROM SVH_入荷予定一覧"
			xSql = xSql & xstrJoinSql
			xSql = xSql & " WHERE SVH_入荷予定一覧.SESSIONID    = '" & Session.SessionID & "'" 
			xSql = xSql & "   AND SVH_入荷予定一覧.作成日時     = '" & apstrSysDate & "'"
			xSql = xSql & "   AND SVH_入荷予定一覧.帳票出力ﾌﾗｸﾞ = 1"
			'Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Debug",SESSION("PROCID"))
			'SQL実行
			objConn.EXECUTE xSql
			If err <> 0 Then
				'エラー
			    apintError = 99
				Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
				Call cfCloseDatabase
				Exit Function
			End If
	
	End Select
	
	
	
	'DB接続解除
	Call cfCloseDatabase
	
	'正常終了
	afUpdateWkData = True
	
End Function

Function afGetLblNouhinbiDate(ByVal vKigyoCd, ByRef rValue)
'************************************************************************
'*	関数名		: Function afGetLblNouhinbiDate()
'*	機能概要	: 納品日ラベル取得
'*	引数		: ByVal vKigyoCd      :企業CD(IN)
'*				: ByRef rValue        :納品日ラベル(OUT)
'*	戻り値		: True:成功 False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.6.26 【案件No.369】[アイビイケイ] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
Dim xTemp
	
	afGetLblNouhinbiDate = False
	
	'M_部門検索
	xStr = ""
	xStr = xStr & "SELECT 置換ﾗﾍﾞﾙ"
	xStr = xStr & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xStr = xStr & " WHERE 企業区分=3"
	xStr = xStr & "   AND 企業CD=" & vKigyoCd
	xStr = xStr & "   AND 元ﾗﾍﾞﾙ='納品日'"
	'SQL実行
	Select Case cfGetSearchData(xStr, xTemp, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(crw.asp):" & err.Description & "【SQL】" & xStr, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			rValue = "納品日"
		Case SQL_SUCCESS
			rValue = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function

Sub asOpenRpt()
'************************************************************************
'*	関数名		: Function asOpenRpt() 
'*	機能概要	: レポート表示
'*	引数		: 無し
'*	備考		:
'*	更新履歴	: 2005/03/18 Ver 001 版数を001とする  by 山村
'*				: 2005/05/20 Ver 002 科目対応  by toho大森
'*				: 2010/03/04 Ver 003 SVF化 by 鈴木
'*				: Rev 12.6.26 【案件No.369】[アイビイケイ] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*  　　　　　　: Rev 12.8.24  発注コメント機能追加対応 by tamura
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	
	'納品日ラベル取得
	If Not afGetLblNouhinbiDate(SESSION("WK_ComCD"), apstrLblNouhinbiDate) Then
		apstrLblNouhinbiDate = "納品日"
	End If
	
On Error Resume Next
	
	xSql = ""
	xSql = xSql & "SELECT *"
	For xIdx = 1 To CInt(Trim(CStr(Request("selKikan"))))
		xSql = xSql & ",'" & Format(DateAdd("d",(xIdx-1),CDate(Trim(CStr(Request("hidNouhinDay"))))),"yyyy/mm/dd") & "' AS 納品日" & xIdx
	Next
	Select Case CInt(Trim(CStr(Request("hidOrder"))))
		Case 0, 1, 2, 3
			xSql = xSql & ", Right('00000000' + Convert(Varchar, 企業CD), 8) + Right('00000' + Convert(Varchar, 店舗CD), 5) + Right('0000' + Convert(Varchar, 部門CD), 4) + Right('0000' + Convert(Varchar, 科目CD), 4)"
		Case 4, 5, 6
			xSql = xSql & ", Right('00000000' + Convert(Varchar, 企業CD), 8) + Right('00000' + Convert(Varchar, 店舗CD), 5) + Right('0000' + Convert(Varchar, 部門CD), 4)"
		Case 8, 9, 10, 12
			xSql = xSql & ", Right('00000000' + Convert(Varchar, 企業CD), 8) + Right('00000' + Convert(Varchar, 店舗CD), 5)"
		Case 7, 11, 13, 14, 15, 16, 17
			xSql = xSql & ", Right('00000000' + Convert(Varchar, 企業CD), 8)"
	End Select
	xSql = xSql & " AS 改ページキー"
	xSql = xSql & "  FROM SVH_入荷予定一覧"
	xSql = xSql & " WHERE SESSIONID    = '" & Session.SessionID & "'" 
	xSql = xSql & "   AND 作成日時     = '" & apstrSysDate & "'"
	xSql = xSql & "   AND 帳票出力ﾌﾗｸﾞ = 1"
	xSql = xSql & " ORDER BY "
	xSql = xSql & " CASE WHEN 企業CD = " & Session("wk_ComCd") & " THEN 0 ELSE 企業CD END"
	Select Case CInt(Trim(CStr(Request("hidOrder"))))
		Case 0
			xSql = xSql & ", 店舗CD, 部門CD, 科目CD, 明細キー"
		Case 1
			xSql = xSql & ", 店舗CD, 部門CD, 科目CD, ヘッダキー, 明細キー"
		Case 2
			xSql = xSql & ", 店舗CD, 部門CD, 科目CD, ヘッダキー, 大分類CD, 明細キー"
		Case 3
			xSql = xSql & ", 店舗CD, 部門CD, 科目CD, ヘッダキー, 大分類CD, 中分類CD, 明細キー"
		Case 4
			xSql = xSql & ", 店舗CD, 部門CD, ヘッダキー, 明細キー"
		Case 5
			xSql = xSql & ", 店舗CD, 部門CD, ヘッダキー, 大分類CD, 明細キー"
		Case 6
			xSql = xSql & ", 店舗CD, 部門CD, ヘッダキー, 大分類CD, 中分類CD, 明細キー"
		Case 7
			xSql = xSql & ", ヘッダキー, 明細キー"
		Case 8
			xSql = xSql & ", 店舗CD, 明細キー"
		Case 9
			xSql = xSql & ", 店舗CD, 大分類CD, 明細キー"
		Case 10
			xSql = xSql & ", 店舗CD, 大分類CD, 中分類CD, 明細キー"
		Case 11
			xSql = xSql & ", ヘッダキー, 明細キー"
		Case 12
			xSql = xSql & ", 店舗CD, 明細キー"
		Case 13
			xSql = xSql & ", 明細キー"
		Case 14
			xSql = xSql & ", 明細キー"
		Case 15
			xSql = xSql & ", 大分類CD, 明細キー"
		Case 16
			xSql = xSql & ", 大分類CD, 中分類CD, 明細キー"
	End Select
	
	'発注コメント表示
	If Trim(CStr(Request("hidHattyuCommentChkFlg"))) = "1" Then
		xSql = xSql & ", 出力内容フラグ , 発注コメント納品日 , 発注コメント配送パターンCD , 発注コメント当日フラグ DESC, 発注コメントID "
	end if
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'レイアウトファイル名
	If Trim(CStr(Request("hidDispNaiyou"))) = "0" Then
		'表示内容が数量の場合、縦表示
		Select Case CInt(Trim(CStr(Request("hidOrder"))))
			Case 0, 8, 9, 10, 12, 13, 14, 15, 16
				xobjSvf.pLayoutFileName = "ghr190_1.xml"
			Case 4, 5, 6
				If Trim(CStr(Request("hidHattyuCommentChkFlg"))) = "1" Then
					xobjSvf.pLayoutFileName = "ghr190_5.xml"
				else	
					xobjSvf.pLayoutFileName = "ghr190_2.xml"
				end if
			Case Else
				xobjSvf.pLayoutFileName = "ghr190_2.xml"
		End Select
	Else
		'表示内容が金額の場合、横表示
		Select Case CInt(Trim(CStr(Request("hidOrder"))))
			Case 0, 8, 9, 10, 12, 13, 14, 15, 16
				xobjSvf.pLayoutFileName = "ghr190_3.xml"
			Case Else
				xobjSvf.pLayoutFileName = "ghr190_4.xml"
		End Select
	End If
	
	'直接設定
	xobjSvf.AddItemAssign "出力区分", Trim(CStr(Request("hidKubun")))
	If Trim(CStr(Request("hidDispNaiyou"))) = "0" Then
		xobjSvf.AddItemAssign "表示単位", Trim(CStr(Request("hidTani")))
	End If
	Select Case CInt(Trim(CStr(Request("hidOrder"))))
		Case 0, 1, 2, 3, 4, 5, 6, 8, 9, 10, 14, 15, 16
			xobjSvf.AddItemAssign "食材CD表示", Trim(CStr(Request("hidDisp")))
		Case Else
			xobjSvf.AddItemAssign "食材CD表示", Trim(CStr(Request("hidDisp")))
	End Select
	Select Case CInt(Trim(CStr(Request("hidOrder"))))
		Case 0, 1, 2, 3, 4, 5, 6, 8, 9, 10, 14, 15, 16
			xobjSvf.AddItemAssign "明細区分", "食材"
		Case 7, 11
			xobjSvf.AddItemAssign "明細区分", "店舗"
		Case 12, 13
			xobjSvf.AddItemAssign "明細区分", "仕入先"
	End Select
	Select Case CInt(Trim(CStr(Request("hidOrder"))))
		Case 1, 2, 3, 4, 5, 6, 11
			xobjSvf.AddItemAssign "ヘッダ区分", "仕入先"
		Case 7
			xobjSvf.AddItemAssign "ヘッダ区分", "食材"
	End Select
	xobjSvf.AddItemAssign "Text納品日", apstrLblNouhinbiDate
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteEndLog(True, apstrSysDate)
	End If
	
%>
<script language="javascript">
<!--//２重クリック防止

<%
	if apstrReqPop <> 1 then
%>
		ajPrevOn();
<%
	End if
%>	

//-->
</script>
<%	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		if apstrReqPop = 1 then			
			Call SendActiveXHTML_PDF(True, "opener.parent.fraCommand.afPreview_Pop(0,1);")
		ELSE
			Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(0,1);")
		End if
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
End Sub


Sub asDisplayMsg(vintMsgCd)
'************************************************************************
'*	関数名		: asDisplayMsg()
'*	機能概要	: メッセージ表示HTML文作成
'*	引数		: vintMsgCd:メッセージCD
'*	備考		:
'*	更新履歴	: 2009/02/19 Rev 9.2.19 新規作成  by 土井
'************************************************************************
	Dim xMsg
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(True, apstrSysDate)
	End If
	
	Select Case vintMsgCd
		Case 1
			xMsg = "検索データはありませんでした"
		Case 99
			xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
%>
<script language="javascript">
<!--
<%
	if apstrReqPop <> 1 then
%>
		ajPrevOn();
<%
	End if
%>
-->
</script>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET  %>">
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
		<center>
		<font color="red"><strong><%=xMsg%></strong></font>
	</center>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>	
<%
function afProgramIDChk()
'************************************************************************
'*  関数名		: function afProgramIDChk()
'*  版数		: 003
'*  機能概要	: プログラムIDチェック
'*  引数		: 無し
'*  戻り値		: True 成功, False 失敗
'*  備考		:
'*  更新履歴	: Rev 12.8.24  新規作成 by tamura 
'************************************************************************

	afProgramIDChk = false

	if left(Session("PROCID"),5) <> P_CON_PROGRAMCHKID then
		call asErrorTransition
		exit Function
	end if
	
	afProgramIDChk = true
		
End function
%>

<%
sub asErrorTransition()
'************************************************************************
'*  関数名		: sub asErrorTransition()
'*  版数		: 003
'*  機能概要	: エラー画面遷移
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev 12.8.24  新規作成 by tamura 
'************************************************************************
%>
<SCRIPT Language="JavaScript">
<!--
function jump()
{
	top.window.location.href = "error.asp?hiErr=4";
}
 -->
</SCRIPT>
</HEAD>
<BODY onLoad="setTimeout('jump()',0);">
</BODY>
</HTML>
<%
End sub
%>