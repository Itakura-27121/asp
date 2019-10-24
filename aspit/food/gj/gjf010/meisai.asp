<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/haisocommon.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<% 
'************************************************************************
'*	ファイル名	: meisai.asp
'*	版数		: 006
'*	機能概要	: 明細画面を表示
'*	備考		:
'*	更新履歴	: 2001/01/23 Ver 001 版数を001とする  by 山本
'*				: 2003/02/12 Ver 002 発注日／納品日判定修正　  by 不老
'*				: 2004/02/13 Ver 003 操作監視履歴作成処理追加  by toho大森
'*				: 2005/09/22 Ver 004 配送ﾊﾟﾀｰﾝ対応  by 山村
'*				: 2009/02/20 Ver 005 ｽﾄｱﾄﾞより移植　ﾚｽﾎﾟﾝｽ改善 by 大庭
'*				: 2010/03/17 Ver 006 SVF化、閉店店舗対応 by 大庭
'*				: Rev 12.6.13 【案件No.369】[IBK] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*				: Rev 12.9.12 発注コメント機能追加対応 by tamura
'************************************************************************
	
	'■ 変数宣言
	Dim apintErrCd			'ｴﾗｰｺｰﾄﾞ
	Dim apstrSysDate		'ｼｽﾃﾑ日時
	Dim aplngShiireCd		'仕入先コード
	Dim aplngEigyouCd		'営業所コード
    Dim apstrHattyuDay		'発注日　
    Dim aplngRcdNum			'表示件数
    Dim apintKensakuHoukou  '検索方向
	Dim aplngDataTotal      '検索データトータル件数
	Dim apintHyoujiKensu
	Dim xResultFlg			'検索結果フラグ
	Dim aparrDataTbl()
	Dim xRecCnt				'仕入先カレンダーの発注日用カウント	
	Dim xArrayTenpo()
	Dim apintJyouken		'日付指定
	Dim apintPhase
	Dim apstrSelect
	Dim apstrWhere
	
	'haisocommon.asp内で使用
	Dim agstrKirikaeTime
	
	Dim apstrLblNouhinbiDate	'納品日ラベル
	Dim apintHattyuCommentUseFlg	'発注コメント使用可否 (0:使用しない 1:使用する)
	Dim apintHattyuCommentDispFlg	'発注コメント表示フラグ
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--

history.forward(); 

var subWin;

// ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin != null) {
		subWin.close();
	}
}

//ｳ ｲﾝﾄﾞｳの制御 & 項目の送信
function asOpenWin(xVal1,xVal2,xVal3,xVal4,xVal5,xVal6,xIdx,xHattyuCommentKubun)
{
	asWindowChk();

    subWin = window.open('',"SubWin2","toolbar=no,menubar=no,'width=800px','height=600px',scrollbar=no,status=no,location=no,resizable=yes");
    
    frmPop.hidKigyoCd.value = xVal1;
    frmPop.hidHattyubi.value = xVal2;
    frmPop.hidKigyouNm.value = xVal3;
    frmPop.hidrdoJyoken.value = xVal5;
    frmPop.hidShimeTime.value = xVal4;
    frmPop.hidSakusei.value = xVal6;
    frmPop.hidHattyuCommentKubun.value = xHattyuCommentKubun;
    
    frmPop.submit();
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
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "asMain(crw.asp):DB接続ｴﾗｰ", "Error", "gjf010")
		apintErrCd=1
		Call asErrorHTML()
		Exit Sub
	End If
	
	'納品日ラベル取得
	If Not afGetLblNouhinbiDate() Then
		Call asErrorHTML
		Call cfCloseDatabase
		Exit Sub
	End If
		
	'明細表示処理実行
	If Not afMeisaiHTML() Then
		Call asErrorHTML()
		Exit Sub
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
End Sub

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
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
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

Function afGetHattyuCommentUseFlg()
'************************************************************************
'*	関数名		: Function afGetHattyuCommentUseFlg()
'*	機能概要	: 発注コメント使用有無取得
'*	引数		: 無し
'*	戻り値		: True:成功 False:失敗
'*	備考		: 
'*	更新履歴	: Rev 12.9.12 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetHattyuCommentUseFlg = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 発注時ｺﾒﾝﾄ使用区分 "
	xSql = xSql & "  FROM M_取引設定 "
	xSql = xSql & " WHERE 仕入先CD=" &  CLng(Trim(CStr(Session("wk_ComCD"))))
	xSql = xSql & " AND 発注時ｺﾒﾝﾄ使用区分 = 1"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintHattyuCommentUseFlg = 0
		Case SQL_SUCCESS
			apintHattyuCommentUseFlg = 1
	End Select
	
	'正常終了
	afGetHattyuCommentUseFlg = True
	
End Function

Function afMeisaiHTML()
'************************************************************************
'*  関数名　　: Function afMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False失敗
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 山本
'*			  : Rev 12.9.12 発注コメント機能追加対応 by tamura
'************************************************************************
	
On Error Resume Next
	
	afMeisaiHTML = False
	
	'引継ぎ値のセット
	apintPhase    = CInt(Trim(CStr(Request("hidPhase"))))
    aplngShiireCd = CLng(Trim(CStr(Session("wk_ComCD"))))		'業者コードセット　
	aplngEigyouCd = CLng(Trim(CStr(Session("wk_BrcCD"))))		'営業所コード
	apintJyouken  = CInt(Trim(CStr(Request("rdoShitei"))))
	apstrSysDate  = Trim(CStr(Request("hidSakusei")))
	'発注コメント使用区分セット
	apintHattyuCommentUseFlg = Trim(request("hidHattyuCommentUseFlg"))
	if apintHattyuCommentUseFlg <> "" then
		apintHattyuCommentUseFlg = cint(apintHattyuCommentUseFlg)
	else
		apintHattyuCommentUseFlg = 0
	end if
    '検索方向セット
    If Trim(CStr(Request("hidKensakuHoukou"))) = "" Then
		apintKensakuHoukou = 0
	Else
	    apintKensakuHoukou = CInt(Trim(CStr(Request("hidKensakuHoukou"))))
	End If
	'表示件数
    apintHyoujiKensu = request("hidHyoujiKensu")
	'指定日付
	If Request("hidNen")="" then
	    apstrHattyuDay=request("hidHattyubi")
	Else
		apstrHattyuDay = cfFormatDate(Request("hidNen"),Request("hidTuki"),Request("hidHi"))
    End If
    
    
    'DL以外の場合、ステータス表示開始
	If apintPhase <> 2 Then
		Call csSetPGSTATUS_H()
		apcntStatus = 20
	End If
	
	
	'段階別処理
    Select Case apintPhase
		Case 0	'★ 改ページ
			'ワーク更新
			If Not afUpdateWork() Then
				Exit Function
			End If
			
		Case 1	'★ 新規検索
			'作成日時をセット
			apstrSysDate = cfSetDatetime()
			
			'操作監視履歴に開始を記録
			If PG_KANSHI = "ON" Then
				Call cfSrchWriteLog(False, apstrSysDate)
			End If

			'同じセッションのワーク削除
			xStr = "Delete WJ_受注確定照会_企業 where SessionID = '" & Session.SessionID & "'"
			objConn.execute xStr
			if ERR.NUMBER <> 0 Then
				apintErrCd = 1
				Call csOutputLogTxt(err.number, "SetData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gjf010")
				Exit Function
			end if
			
			'発注コメント使用可否取得
			If Not afGetHattyuCommentUseFlg() Then
				Call asErrorHTML
				Call cfCloseDatabase
				Exit Function
			End If
			
'☆☆☆　Satus表示　☆☆☆☆
			Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
		
			'ワーク作成
			If Not afInsertWork() Then
				Exit Function
			End If
		
'☆☆☆　Satus表示　☆☆☆☆
			Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

			'受注対象かどうかの判定
			If Not afJudgeJuchu() Then
				Exit Function
			End If

		Case 2	'★ ダウンロード
			'ワーク更新
			If Not afUpdateWork() Then
				Exit Function
			End If
			
			'ダウンロード項目取得
			If Not afGetDeta() Then
				Exit Function
			End If
			
			'検索条件作成
			If Not asMakeWhere() Then
				Exit Function
			End If
			
			'CSVダウンロード
			Select case afDownLoadSQL("VJ_受注データDL",apstrSelect,"受注企業コード",apstrWhere,"S_Jyucyu",false,"発注企業コード,伝票番号,行番号")
				Case SQL_NG
					apintErrCd = 1
					Exit Function
				Case SQL_DATA_NONE,SQL_DATA_DEL
					apintErrCd = 2
					Exit Function

				Case SQL_SUCCESS
					apintErrCd = 3
					Exit Function
			End Select
			
			'処理終了
			Exit Function
			
	End Select

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'ワークより抽出
	xStr = "select 企業CD,企業名称,sum(受注ﾌﾗｸﾞ),count(店舗CD),sum(受注件数),sum(受注金額),"
	xStr = xStr & "締時間,標準締時間,sum(受注対象ﾌﾗｸﾞ),ﾀﾞｳﾝﾛｰﾄﾞ区分 "
	if apintHattyuCommentUseFlg = 1 then
		xStr = xStr & ",MAX(発注ｺﾒﾝﾄ表示区分) "
	end if
	xStr = xStr & "FROM WJ_受注確定照会_店舗 "
	xStr = xStr & "WHERE SessionID ='" & Session.SessionID & "' and 作成日時 ='" & apstrSysDate & "'" 
	xStr = xStr & "GROUP BY 企業CD,企業名称,締時間,標準締時間,ﾀﾞｳﾝﾛｰﾄﾞ区分"

    '検索開始レコード位置設定
	aplngRcdNum = CLng(Trim(CStr(Request("hidRcdNumber"))))

	'SQL実行
	xResultFlg = cfMkSearchTbl(xStr, apintKensakuHoukou, CInt(apintHyoujiKensu), aplngRcdNum, aplngDataTotal, aparrDataTbl, False)
	Select Case xResultFlg
		Case SQL_NG
			apintErrCd = 1
			Call csOutputLogTxt(err.number, "SetData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gjf010")
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			aplngDataTotal = 0
			apintErrCd = 0
			Exit Function
	End Select

	'DL以外の場合、ステータス表示終了
	If apintPhase <> 2 Then
		Call csSetPGSTATUS_F
		Call csClsPGSTATUS
	End If
	
	'HTML作成
	Call EditHTML
	
	'操作監視履歴(検索終了)
	If (apintPhase = 1) And (PG_KANSHI = "ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	'正常終了
	afMeisaiHTML = True
End Function
%>

<%
function afUpdateWork()
'************************************************************************
'*  関数名　　: function afUpdateWork() 
'*  版数　　　: 001
'*  機能概要　: ワークのアップデート
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/10/08 Ver 001 版数を001とする  by 宮城
'*            : 2009/02/20 Rev 9.2.20　ﾚｽﾎﾟﾝｽ改善（使用ﾜｰｸﾃｰﾌﾞﾙ変更） by 大庭
'************************************************************************	
	Dim xIdx
	Dim xSql
	Dim xKbn

	afUpdateWork = False
		
	For xIdx = 0 To CLng(Trim(CStr(request("hidDataKensu"))))
		xSql = ""
		xSql = xSql & "UPDATE WJ_受注確定照会_店舗"
		If Trim(CStr(Request("chkDownLoad" & xIdx))) = "on" Then
			xSql = xSql & "   SET ﾀﾞｳﾝﾛｰﾄﾞ区分 = 1"
		Else
			xSql = xSql & "   SET ﾀﾞｳﾝﾛｰﾄﾞ区分 = 0"
		End If
		xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
		xSql = xSql & "   AND 企業CD    =  " & CStr(Request("hidKigyoCD" & xIdx))
		'SQL実行
		objConn.execute xSql
		If err.number <> 0 Then
			Call csOutputLogTxt(err.number, "afUpdateWork(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gjf010")
			apintErrCd = 1
			Exit Function
		End If
	Next
	
	'正常終了
	afUpdateWork = True
End Function
%>

<%
Function afGetDeta()
'************************************************************************
'*  関数名　　: Function afGetDeta() 
'*  版数　　　: 001
'*  機能概要　: ダウンロード項目取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False失敗
'*  備考　　　:
'*  更新履歴　: 2002/10/08 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim xarrTempTbl()
	Dim xintTempCnt
	Dim xSql
	Dim xIdx

	afGetDeta = False
	
	'ﾌｨｰﾙﾄﾞ名取得
	xSql = "SELECT dbo.syscolumns.name,dbo.syscolumns.colorder " & _
		   "FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON " & _
		   "dbo.sysobjects.id=dbo.syscolumns.id " & _
		   "WHERE dbo.sysobjects.name= 'VJ_受注データDL' " & _
		   "ORDER BY dbo.syscolumns.colorder"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetDeta(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gjf010")
			apintErrCd = 1
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 2
			Exit Function
	End Select
	
	'ダウンロード項目の設定
	For xIdx = 0 To Ubound(xarrTempTbl, 2)
		Select Case xarrTempTbl(0,xIdx)
			Case Else
				If xIdx = 0 Then
					apstrSelect = xarrTempTbl(1,xIdx)
				Else
					apstrSelect = apstrSelect & "," & xarrTempTbl(1,xIdx)
				End If
		End Select
	Next
	
	'正常終了
	afGetDeta = True
End Function
%>

<%
function asMakeWhere()
'************************************************************************
'*  関数名　　: function asMakeWhere() 
'*  版数　　　: 001
'*  機能概要　: ダウンロード条件作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/10/08 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xintTempCnt
	Dim xarrTempTbl()
	
	asMakeWhere = False
	
	xSql = "select distinct 企業CD from WJ_受注確定照会_店舗 " & _
		   "where SessionID = '" & Session.SessionID & "' and 作成日時 = '" & apstrSysDate & "' and ﾀﾞｳﾝﾛｰﾄﾞ区分 = 1"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
		Case SQL_NG
			call csOutputLogTxt(err.number, "asMakeWhere(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gjf010")
			apintErrCd = 1
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 2
			Exit Function
	End Select
	
	'SQL文生成
	apstrWhere = " AND 発注企業コード IN ("
	For xIdx = 0 to Ubound(xarrTempTbl, 2)
		If xIdx = 0 Then
			apstrWhere = apstrWhere & xarrTempTbl(0,xIdx)
		Else
			apstrWhere = apstrWhere & "," & xarrTempTbl(0,xIdx)
		End If
	Next
	apstrWhere = apstrWhere & ")"
	If apintJyouken = 0 Then
		apstrWhere = apstrWhere & " AND 発注日 = '" & apstrHattyuDay & "'"
	Else
		apstrWhere = apstrWhere & " AND 納品日 = '" & apstrHattyuDay & "'"
	End If
	apstrWhere = apstrWhere & " AND 受注企業営業所コード = " & aplngEigyouCd	
	
	'正常終了
	asMakeWhere = True
End Function
%>


<%
Sub EditHTML()
'************************************************************************
'*  関数名　　: Sub EditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/10/08 Ver 001 版数を001とする  by 宮城
'*			　: Rev 12.9.12 発注コメント機能追加対応 by tamura
'************************************************************************
	Dim xIdx
	Dim xblnFlgDispBackBtn
	Dim xblnFlgDispNextBtn
	
	'ボタン表示判定
	xblnFlgDispBackBtn = True
	xblnFlgDispNextBtn = True
	Select Case xResultFlg
		Case BUTTON_NONE
			'初回検索時,残りデータ無しの処理
			xblnFlgDispBackBtn = False
			xblnFlgDispNextBtn = False
		Case BUTTON_BACK
			'最後のページのときの処理
			xblnFlgDispNextBtn = False
		Case BUTTON_BOTH
			'途中のページのときの処理
		Case BUTTON_NEXT
			'最初のページのときの処理
			xblnFlgDispBackBtn = False
	End Select
	
%>
<body onLoad="frmDLON.submit();idStatus.innerText=''" onUnload="asWindowChk();">
<table  width="500px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr>
	<td>
		<table  width="500px" ALIGN="center" HEIGHT="30px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<td width="90px" align="left">
				<%If xblnFlgDispBackBtn Then%>
				<INPUT type="button" value="前のデータ" onclick="document.frmDownLoad.hidKensakuHoukou.value=2;document.frmDownLoad.hidPhase.value=0;frmDownLoad.submit();">
				<%End If%>
			</td>
			<td nowrap align="center" width="*">
				<table width="300px" height="30px" align="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = REFER_TABLE_BORDERCOLOR %> bordercolordark=<% = REFER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = REFER_TABLE_BORDERCOLORLIGHT %>>
				<tr>
					<td nowrap bgcolor=<% = REFER_TABLE_TITLE %> align="center">
						<font color="white">件数：</font>
						<font color="white"><strong><% = aplngDataTotal %></STRONG></font>
						<font color="white">件(</font>
						<%If CLng(aplngDataTotal) <= CLng(apintHyoujiKensu) Then%>
						<font color="white">1</font>
						<%Else%>
						<select name="selPage" onchange="MovePage(this.value);">
						<%for xIdx=1 to ccur((aplngDataTotal+apintHyoujiKensu-1)\apintHyoujiKensu)
							if xIdx = aplngRcdNum/clng(apintHyoujiKensu)+1 then
								%><OPTION value="<%=xIdx%>" selected><%=xIdx%></OPTION><%
							else
								%><OPTION value="<%=xIdx%>"><%=xIdx%></OPTION><%
							end if
						next%>
						</select>
						<%End If%>
						<font color="white">/ <% = (aplngDataTotal+apintHyoujiKensu-1)\apintHyoujiKensu %>ページ）</FONT>
					</td>
				</tr>
				</table>
			</td>
			<td width="90px" align="right">
				<%If xblnFlgDispNextBtn Then%>
				<input type="button" value="次のデータ" onclick="document.frmDownLoad.hidKensakuHoukou.value=1;document.frmDownLoad.hidPhase.value=0;frmDownLoad.submit();">
				<%End If%>
			</td>
		</tr>
		</table>
	</td>
</tr>
<tr>
	<td>
	<%Call KekkaTbl%>
	</td>
</tr>
</table>
</body>
<script language="javascript">
<!--
function MovePage(xNum)
{
	frmDownLoad.hidKensakuHoukou.value=1
	frmDownLoad.hidPhase.value=0
	frmDownLoad.hidRcdNumber.value=<% = apintHyoujiKensu%> * (xNum - 2);
	frmDownLoad.submit();
}
-->
</script>
</html>
<%
End Sub
%>

<%
Function afDownLoadSQL(vstrTblNm, vstrSelLine, vstrKeyNm, vstrWhere, vstrDownNm, vFlg, vOrder)
'************************************************************************
'*	関数名		: Function afDownLoadSQL 
'*	機能概要	: ﾃﾞｰﾀﾀﾞｳﾝﾛｰﾄﾞ用SQL文作成(csv)
'*	引数		: vstrTblNm   : ﾃｰﾌﾞﾙ名称
'*				: vstrSelLine : 選択項目(カンマ編集)
'*				: vstrKeyNm   : Keyﾁｪｯｸ(企業CD)
'*				: vstrWhere   : where条件
'*				: vstrDownNm  : ﾀﾞｳﾝﾛｰﾄﾞFile名
'*				: vFlg        : (true:最終行ﾌﾗｸﾞﾀﾞｳﾝﾛｰﾄﾞ false:最終行ﾌﾗｸﾞ無(項目名のみ))
'*	戻り値		: SQL_DATA_NONE,SQL_DATA_DEL:ﾃﾞｰﾀ無し SQL_NG:異常終了 SQL_SUCCESS:成功
'*	備考		: cfDownLoadSQL2のORDER BY句付加バージョン
'*	更新履歴	: 2003/05/01 Ver 001 版数を001とする  by 山村
'*				: Rev 12.6.13 【案件No.369】[IBK] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xResult
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xstrDataTbl()
	Dim xstrGroup

	'ﾌｨｰﾙﾄﾞ名取得
	xSql = "SELECT dbo.syscolumns.name,CASE WHEN dbo.syscolumns.xtype=167 THEN 0 ELSE 1 END " & _
		   "FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON " & _
		   "dbo.sysobjects.id=dbo.syscolumns.id " & _
		   "WHERE dbo.sysobjects.name= '" & vstrTblNm & "' " & _
		   "AND dbo.syscolumns.colorder IN (" & vstrSelLine & ") " & _
		   "ORDER BY dbo.syscolumns.colorder"
	'SQL実行
	xResult = cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)
	If xResult <> SQL_SUCCESS Then
		afDownLoadSQL = xResult
		Exit Function
	End If

	'SQL文作成
	xSql = "SELECT "
	xstrGroup = "GROUP BY "
	xIdx = 0
	Do until xIdx > xintTempCnt - 1
		if xSql <> "SELECT " then
			xSql = xSql & ","
			xstrGroup= xstrGroup & ","
		end if
		
		xSql = xSql & xarrTempTbl(0,xIdx)
		xstrGroup = xstrGroup & xarrTempTbl(0,xIdx)
		xIdx = xIdx + 1
	loop
	if isnull(vstrKeyNm) then
		xSql = xSql & " FROM " & vstrTblNm
	else
		xSql = xSql & " FROM " & vstrTblNm & " WHERE " & vstrKeyNm & " = " & clng(Session("WK_ComCD"))
	end if
	if not(isnull(vstrWhere)) then
		xSql = xSql & " " & vstrWhere & " " & xstrGroup
	else
		xSql = xSql & " " & xstrGroup
	end if
	xSql = xSql & " ORDER BY " & vOrder
	'検索データの取得
	xResult = cfMkArraySearchData(xSql, xintTempCnt, xstrDataTbl, False)
	if xResult <> SQL_SUCCESS then
		afDownLoadSQL = xResult
		exit function
	end if
	
	'ヘッダの納品日を置換
	For xIdx = 0 To UBound(xarrTempTbl, 2)
		xarrTempTbl(0, xIdx) = Replace(xarrTempTbl(0, xIdx), "納品日", apstrLblNouhinbiDate)
	Next
	
	'ダウンロード
	Call csDownLoad(xarrTempTbl, xstrDataTbl, vstrDownNm, False, vFlg)
	
	'正常終了
	afDownLoadSQL = SQL_SUCCESS
End Function
%>

<%
function afpChkDayHaiso(pKigyo,pTenpo,pShiire,pSDate,vFlg)
'************************************************************************
'*  関数名　　: afpChkDayHaiso() 
'*  版数　　　: 001
'*  機能概要　: 指定納品日の配送ﾁｪｯｸ
'*  引数　　　: pKigyo	  : 企業CD
'*　　　　　　: pTenpo	  : 店舗CD
'*　　　　　　: pShiire	  : 仕入先CD
'*　　　　　　: pSDate	  : 指定納品日
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/07 Ver 001 版数を001とする  by 山村
'*            : 2009/02/20 Rev 9.2.20　ﾚｽﾎﾟﾝｽ改善（不要なJOINを外す） by 大庭
'************************************************************************
	Dim xTemp
	'Index
	Dim xRowPtn				'配送ﾊﾟﾀｰﾝ用ｲﾝﾃﾞｯｸｽ
	Dim xDayLoop			'加算日

	'変数
	Dim xHaisoPtn()			'配送ﾊﾟﾀｰﾝ情報
	Dim xWkNohinDay			'納品日
	Dim xChkTime			'発注締時間(発注日込)
	Dim xNowTime			'ｼｽﾃﾑ日付
	Dim xWeekDay			'発注曜日
	Dim xNohinKbn			'当日納品区分

on error resume next
	
	afpChkDayHaiso = false
	
	xNowTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
	'仕入先
	xStr = "SELECT 仕入先CD,配送ﾊﾟﾀｰﾝCD,COUNT(当日納品区分),MAX(当日納品区分),仕入先略称,営業所CD"
	xStr = xStr & " FROM (SELECT " & pKigyo & " 企業CD," & pTenpo & " 店舗CD," & pShiire & " 仕入先CD,'' 仕入先略称"
	xStr = xStr & ",IsNull(M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
	xStr = xStr & ",IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0) 当日納品区分"
	xStr = xStr & ",IsNull(M_仕入先営業所設定.営業所CD,0) 営業所CD"
	xStr = xStr & " FROM (select " & pKigyo & " 企業CD," & pTenpo & " 店舗CD," & pShiire & " 仕入先CD) M_店舗仕入先選択"
	xStr = xStr & " LEFT JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") M_仕入先営業所設定"
	xStr = xStr & "        ON M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
	xStr = xStr & "       AND M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
	xStr = xStr & "       AND M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"
	xStr = xStr & " LEFT JOIN (SELECT 企業CD,仕入先CD,当日納品区分,配送ﾊﾟﾀｰﾝCD "
	xStr = xStr & "      FROM (SELECT TMP_基本.企業CD,TMP_基本.仕入先CD "
	xStr = xStr & "                  ,IsNull(M_配送基本.当日納品区分,0) 当日納品区分"
	xStr = xStr & "                  ,IsNull(M_配送基本.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
	xStr = xStr & "            FROM (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") TMP_基本"
	xStr = xStr & "            LEFT JOIN (SELECT 企業CD,仕入先CD,当日納品区分,配送ﾊﾟﾀｰﾝCD FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送基本 "
	xStr = xStr & "              ON TMP_基本.企業CD=M_配送基本.企業CD"
	xStr = xStr & "             AND TMP_基本.仕入先CD=M_配送基本.仕入先CD"
	xStr = xStr & "      UNION SELECT 企業CD,仕入先CD,当日納品区分,配送ﾊﾟﾀｰﾝCD FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0 "
	xStr = xStr & "                 ) M_配送基本 WHERE 企業CD=" & pKigyo
	xStr = xStr & "            UNION SELECT M_配送基本地区.企業CD,M_配送基本地区.仕入先CD,当日納品区分,配送ﾊﾟﾀｰﾝCD FROM M_配送基本地区"
	xStr = xStr & "                  INNER JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") M_仕入先営業所設定"
	xStr = xStr & "                          ON M_配送基本地区.企業CD=M_仕入先営業所設定.企業CD"
	xStr = xStr & "                         AND M_配送基本地区.仕入先CD=M_仕入先営業所設定.仕入先CD"
	xStr = xStr & "                         AND M_配送基本地区.地区CD=M_仕入先営業所設定.営業所CD"
	xStr = xStr & "                  WHERE M_配送基本地区.企業CD=" & pKigyo 
	xStr = xStr & "            UNION SELECT 企業CD,仕入先CD,当日納品区分,配送ﾊﾟﾀｰﾝCD FROM M_配送基本店舗 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
	xStr = xStr & ") M_配送ﾊﾟﾀｰﾝ"
	xStr = xStr & "        ON M_店舗仕入先選択.企業CD=M_配送ﾊﾟﾀｰﾝ.企業CD"
	xStr = xStr & "       AND M_店舗仕入先選択.仕入先CD=M_配送ﾊﾟﾀｰﾝ.仕入先CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & " (SELECT TMP_基本.企業CD,TMP_基本.仕入先CD "
	xStr = xStr & "        ,IsNull(M_配送基本.当日納品区分,0) 当日納品区分"
	xStr = xStr & "        ,IsNull(M_配送基本.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
	xStr = xStr & "  FROM (select " & pKigyo & " 企業CD," & pTenpo & " 店舗CD," & pShiire & " 仕入先CD) TMP_基本"
	xStr = xStr & "  LEFT JOIN (SELECT * FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送基本 "
	xStr = xStr & "        ON TMP_基本.企業CD=M_配送基本.企業CD"
	xStr = xStr & "       AND TMP_基本.仕入先CD=M_配送基本.仕入先CD"
	xStr = xStr & " UNION SELECT 企業CD,仕入先CD,当日納品区分,配送ﾊﾟﾀｰﾝCD FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0 "
	xStr = xStr & ") TBL_企業配送"
	xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_企業配送.企業CD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_企業配送.仕入先CD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_企業配送.配送ﾊﾟﾀｰﾝCD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_企業配送.当日納品区分"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & " (SELECT * FROM M_配送基本地区 WHERE 企業CD=" & pKigyo
	xStr = xStr & ") TBL_営業所配送"
	xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_営業所配送.企業CD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_営業所配送.仕入先CD"
	xStr = xStr & "       AND M_仕入先営業所設定.営業所CD=TBL_営業所配送.地区CD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_営業所配送.配送ﾊﾟﾀｰﾝCD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_営業所配送.当日納品区分"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & " (SELECT * FROM M_配送基本店舗 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
	xStr = xStr & ") TBL_店舗配送"
	xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_店舗配送.企業CD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_店舗配送.仕入先CD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_店舗配送.配送ﾊﾟﾀｰﾝCD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_店舗配送.当日納品区分"
	xStr = xStr & " WHERE M_店舗仕入先選択.企業CD = " & pKigyo 
	xStr = xStr & ") TBL_配送ﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業CD = " & pKigyo 
	xStr = xStr & " GROUP BY 仕入先CD,配送ﾊﾟﾀｰﾝCD,仕入先略称,営業所CD"
	xStr = xStr & " ORDER BY 仕入先CD,配送ﾊﾟﾀｰﾝCD"
	Select case cfMkArraySearchData(xStr,xTemp,xHaisoPtn,false)
	case SQL_NG
	'エラー
		apintErrCd = 1
		call csOutputLogTxt(err.number, "afpChkDayHaiso(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gjf010")
		exit function
	case SQL_SUCCESS
		for xRowPtn=0 to ubound(xHaisoPtn,2)
			xWkNohinDay=pSDate
			xChkTime=""
			'配送可能かﾁｪｯｸ(引数)
			xNohinKbn=xHaisoPtn(3,xRowPtn)
			if Not(cfGetShiireHattyuDay(pKigyo,pTenpo,xHaisoPtn(0,xRowPtn),xHaisoPtn(5,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
				apintErrCd = 1
				exit function
			end if
			if cint(xHaisoPtn(2,xRowPtn))=2 And (xChkTime="" or xChkTime="99:99") then
				xNohinKbn=0
				if Not(cfGetShiireHattyuDay(pKigyo,pTenpo,xHaisoPtn(0,xRowPtn),xHaisoPtn(5,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
					apintErrCd = 1
					exit function
				end if
			end if
			if xChkTime<>"" and xChkTime<>"99:99"  then
				
				'受注対象ﾌﾗｸﾞをUPDATE
				if afUpdTaisyoFlg(pKigyo,pTenpo,vFlg) = false then
					exit function 
				end if	
				
				afpChkDayHaiso = true
				exit function
			end if
		next
	end select
	
	'正常終了
	afpChkDayHaiso = True
End Function
%>

<%
Function afpGetDayHaiso(pKigyo,pTenpo,pShiire,pSDate,vFlg)
'************************************************************************
'*  関数名　　: Function afpGetDayHaiso() 
'*  版数　　　: 001
'*  機能概要　: 指定発注日の納品日取得
'*  引数　　　: pKigyo	  : 企業CD
'*　　　　　　: pTenpo	  : 店舗CD
'*　　　　　　: pShiire	  : 仕入先CD(配送部門CD) 選択無し時は0 
'*　　　　　　: pSDate	  : 指定発注日
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/07 Ver 001 版数を001とする  by 山村
'*            : 2009/02/20 Rev 9.2.20　ﾚｽﾎﾟﾝｽ改善（不要なJOINを外す）by 大庭
'************************************************************************
	Dim xTemp
	'Index
	Dim xRowPtn				'配送ﾊﾟﾀｰﾝ用ｲﾝﾃﾞｯｸｽ
	Dim xDayLoop			'加算日

	'変数
	Dim xHaisoPtn()			'配送ﾊﾟﾀｰﾝ情報
	Dim xWkNohinDay			'納品日
	Dim xChkTime			'発注締時間(発注日込)
	Dim xNowTime			'ｼｽﾃﾑ日付
	Dim xWeekDay			'発注曜日
	Dim xNohinKbn			'当日納品区分

on error resume next
	
	afpGetDayHaiso = false
	
	xNowTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	'仕入先
	xStr = "SELECT 仕入先CD,配送ﾊﾟﾀｰﾝCD,COUNT(当日納品区分),当日納品区分,仕入先略称,営業所CD"
	xStr = xStr & " FROM (SELECT " & pKigyo & " 企業CD," & pTenpo & " 店舗CD," & pShiire & " 仕入先CD,'' 仕入先略称"
	xStr = xStr & ",IsNull(M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
	xStr = xStr & ",IsNull(IsNull(IsNull(TBL_店舗配送.当日納品区分,TBL_営業所配送.当日納品区分),TBL_企業配送.当日納品区分),0) 当日納品区分"
	xStr = xStr & ",IsNull(M_仕入先営業所設定.営業所CD,0) 営業所CD"
	xStr = xStr & " FROM (select " & pKigyo & " 企業CD," & pTenpo & " 店舗CD," & pShiire & " 仕入先CD) M_店舗仕入先選択"	
	xStr = xStr & " LEFT JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") M_仕入先営業所設定"
	xStr = xStr & "        ON M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
	xStr = xStr & "       AND M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
	xStr = xStr & "       AND M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"
	xStr = xStr & " LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 "
	xStr = xStr & "      FROM (SELECT TMP_基本.企業CD,TMP_基本.仕入先CD "
	xStr = xStr & "                  ,IsNull(M_配送基本.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
	xStr = xStr & "                  ,IsNull(M_配送基本.当日納品区分,0) 当日納品区分"
	xStr = xStr & "            FROM (select " & pKigyo & " 企業CD," & pTenpo & " 店舗CD," & pShiire & " 仕入先CD) TMP_基本"	
	xStr = xStr & "            LEFT JOIN (SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送基本 "
	xStr = xStr & "              ON TMP_基本.企業CD=M_配送基本.企業CD"
	xStr = xStr & "             AND TMP_基本.仕入先CD=M_配送基本.仕入先CD"
	xStr = xStr & "      UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0 "
	xStr = xStr & "                 ) M_配送基本 WHERE 企業CD=" & pKigyo
	xStr = xStr & "            UNION SELECT M_配送基本地区.企業CD,M_配送基本地区.仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本地区"
	xStr = xStr & "                  INNER JOIN (SELECT * FROM M_仕入先営業所設定 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") M_仕入先営業所設定"
	xStr = xStr & "                          ON M_配送基本地区.企業CD=M_仕入先営業所設定.企業CD"
	xStr = xStr & "                         AND M_配送基本地区.仕入先CD=M_仕入先営業所設定.仕入先CD"
	xStr = xStr & "                         AND M_配送基本地区.地区CD=M_仕入先営業所設定.営業所CD"
	xStr = xStr & "                  WHERE M_配送基本地区.企業CD=" & pKigyo 
	xStr = xStr & "            UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本店舗 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
	xStr = xStr & ") M_配送ﾊﾟﾀｰﾝ"
	xStr = xStr & "        ON M_店舗仕入先選択.企業CD=M_配送ﾊﾟﾀｰﾝ.企業CD"
	xStr = xStr & "       AND M_店舗仕入先選択.仕入先CD=M_配送ﾊﾟﾀｰﾝ.仕入先CD"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & " (SELECT TMP_基本.企業CD,TMP_基本.仕入先CD "
	xStr = xStr & "        ,IsNull(M_配送基本.配送ﾊﾟﾀｰﾝCD,0) 配送ﾊﾟﾀｰﾝCD"
	xStr = xStr & "        ,IsNull(M_配送基本.当日納品区分,0) 当日納品区分"
	xStr = xStr & "  FROM (select " & pKigyo & " 企業CD," & pTenpo & " 店舗CD," & pShiire & " 仕入先CD) TMP_基本"
	xStr = xStr & "  LEFT JOIN (SELECT * FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD=0) M_配送基本 "
	xStr = xStr & "        ON TMP_基本.企業CD=M_配送基本.企業CD"
	xStr = xStr & "       AND TMP_基本.仕入先CD=M_配送基本.仕入先CD"
	xStr = xStr & " UNION SELECT 企業CD,仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 FROM M_配送基本 WHERE 企業CD=" & pKigyo & " AND 配送ﾊﾟﾀｰﾝCD<>0 "
	xStr = xStr & ") TBL_企業配送"
	xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_企業配送.企業CD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_企業配送.仕入先CD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_企業配送.配送ﾊﾟﾀｰﾝCD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_企業配送.当日納品区分"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & " (SELECT * FROM M_配送基本地区 WHERE 企業CD=" & pKigyo
	xStr = xStr & ") TBL_営業所配送"
	xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_営業所配送.企業CD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_営業所配送.仕入先CD"
	xStr = xStr & "       AND M_仕入先営業所設定.営業所CD=TBL_営業所配送.地区CD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_営業所配送.配送ﾊﾟﾀｰﾝCD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_営業所配送.当日納品区分"
	xStr = xStr & " LEFT JOIN "
	xStr = xStr & " (SELECT * FROM M_配送基本店舗 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
	xStr = xStr & ") TBL_店舗配送"
	xStr = xStr & "        ON M_配送ﾊﾟﾀｰﾝ.企業CD=TBL_店舗配送.企業CD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.仕入先CD=TBL_店舗配送.仕入先CD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD=TBL_店舗配送.配送ﾊﾟﾀｰﾝCD"
	xStr = xStr & "       AND M_配送ﾊﾟﾀｰﾝ.当日納品区分=TBL_店舗配送.当日納品区分"
	xStr = xStr & " WHERE M_店舗仕入先選択.企業CD = " & pKigyo 
	xStr = xStr & ") TBL_配送ﾊﾟﾀｰﾝ"
	xStr = xStr & " GROUP BY 仕入先CD,配送ﾊﾟﾀｰﾝCD,仕入先略称,営業所CD,当日納品区分"
	xStr = xStr & " ORDER BY 仕入先CD,配送ﾊﾟﾀｰﾝCD,当日納品区分 DESC"
	Select case cfMkArraySearchData(xStr,xTemp,xHaisoPtn,false)
	case SQL_NG
	'エラー
		apintErrCd = 1
		call csOutputLogTxt(err.number, "afpGetDayHaiso(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gjf010")
		exit function
	case SQL_SUCCESS
		for xRowPtn=0 to ubound(xHaisoPtn,2)
			'４週間先までﾁｪｯｸ
			for xDayLoop=0 to 28
				'納品日取得
				xWkNohinDay=Format(DateAdd("d",xDayLoop,pSDate),"yyyy/mm/dd")
				xChkTime=""
				'配送可能かﾁｪｯｸ(引数)
				xNohinKbn=xHaisoPtn(3,xRowPtn)
				if Not(afGetShiireHattyuDay(pKigyo,pTenpo,xHaisoPtn(0,xRowPtn),xHaisoPtn(5,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
					apintErrCd = 1
					exit function
				end if
				if cint(xHaisoPtn(2,xRowPtn))=2 And (xChkTime="" or xChkTime="99:99") then
					xNohinKbn=0
					if Not(afGetShiireHattyuDay(pKigyo,pTenpo,xHaisoPtn(0,xRowPtn),xHaisoPtn(5,xRowPtn),xWkNohinDay,xNohinKbn,xHaisoPtn(1,xRowPtn),xChkTime)) then
						apintErrCd = 1
						exit function
					end if
				end if
				if xChkTime<>"" and xChkTime<>"99:99" and left(xChkTime,10)=pSDate then

					'受注対象ﾌﾗｸﾞをUPDATE
					if afUpdTaisyoFlg(pKigyo,pTenpo,vFlg) = false then
						exit function 
					end if				
					
					afpGetDayHaiso = true
					exit function
				end if
				if left(xChkTime,10)>pSDate then
					exit for
				end if
			next
		next
	end select
	

	afpGetDayHaiso = true
		
End function
%>

<%
function afGetShiireHattyuDay(pKigyo,pTenpo,pShiire,pEigyo,pNohinday,pKbn,pPtn,rLastHacchuDay)
'************************************************************************
'*  関数名　　: afGetShiireHattyuDay
'*  版数　　　: 001
'*  機能概要　: 納品日から最終発注日(+締時間)の取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2005/02/28 Rev 5.2.28 初版  by 山村
'************************************************************************
	'一時変数（Temp)
	Dim xTmpHaiso()
	Dim xResult
	Dim xWeekDay
	Dim xGetWeekDay
	Dim xTmpNohinDay
	Dim xTmpHacchuDay
	Dim xSpan
	Dim xShime

'on error resume next
	
	afGetShiireHattyuDay = false

	xWeekDay=Weekday(pNohinday)	'納品曜日取得
	
	'特殊設定の取得
	xTmpHacchuDay=cfGetShiireSpecial(pKigyo,pTenpo,pShiire,pEigyo,pNohinday,pPtn,pKbn)
	select case xTmpHacchuDay
	case ""
		'特殊ｶﾚﾝﾀﾞ無し
		xResult=cfGetShiireHaisoInfo(pKigyo,pTenpo,xTmpHaiso,pShiire,pEigyo,pKbn,pPtn)
		select case xResult
		case SQL_DATA_NONE
			xShime = "99:99"
			afGetShiireHattyuDay = true
			exit function
		case SQL_NG
			apintErrCd = 1
			exit function
		end select
		
		if isNull(xTmpHaiso(cint(xWeekDay)+3,0)) then
			xGetWeekDay=xWeekDay-1
			if cint(xGetWeekDay)<1 then
				xGetWeekDay=7
			end if
		else
			xGetWeekDay=xTmpHaiso(cint(xWeekDay)+3,0)
		end if
	
		if pKbn="1" then
		'当日納品
			if cint(xGetWeekDay)<>cint(xWeekDay) then
			'ﾏｽﾀが変更されている
				xShime = "99:99"
				afGetShiireHattyuDay = true
				exit function
			else
				xTmpHacchuDay=pNohinday
				xTmpNohinDay=pNohinday
			end if
		else
		'通常納品
			if cint(xGetWeekDay)=0 then
			'ﾏｽﾀが変更されている
				xShime = "99:99"
				afGetShiireHattyuDay = true
				exit function
			else
				Do until cint(xGetWeekDay)<cint(xWeekDay)
					xWeekDay=xWeekDay+7
				loop
				xSpan=cint(xWeekDay)-cint(xGetWeekDay)
				xTmpHacchuDay=Format(DateAdd("d",-xSpan,pNohinday),"yyyy/mm/dd")
			end if
		end if
	case false
		'ｴﾗｰ
		apintErrCd = 1
		exit function
	case "0000/00/00"
		'ﾏｽﾀが変更されている
		xShime = "99:99"
		afGetShiireHattyuDay = true
		exit function
	case else
		'特殊ｶﾚﾝﾀﾞ設定有り
	end select
	
	xShime = ""
	
	If cfGetShiireShime(pKigyo,pTenpo,pShiire,pEigyo,xTmpHacchuDay,pKbn,pPtn,xShime) = False Then
		apintErrCd = 1
	    Exit Function
	end if
	
	if cstr(xShime)<>"" then
		rLastHacchuDay = xTmpHacchuDay
	else
		'ﾏｽﾀが変更されている
		xShime = "99:99"
	end if
							
	afGetShiireHattyuDay = true
			
end function
%>

<%
Sub KekkaTbl()
'************************************************************************
'*  関数名　　: Sub KekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 山本
'*            : 2009/02/20 Rev 9.2.20　ﾚｽﾎﾟﾝｽ改善 by 大庭
'*			  : Rev 12.9.12 発注コメント機能追加対応 by tamura
'************************************************************************
	Dim xIdx
	Dim xJyutyuJyokyo '受注状況
	Dim xHattyuCommentKubun
	%>
	<form target="fraMeisai" action="meisai.asp" name="frmDownLoad" method="post">
	<table WIDTH="720px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = REFER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = REFER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = REFER_TABLE_BORDERCOLORLIGHT %>>
	
		<tr>
			<td noWrap width="70px" height="26px" bgcolor=<% =REFER_TABLE_TITLE %> ALIGN="center"><font color="white">企業コード</font></td>
			<td noWrap width="200px" height="26px" bgcolor=<% = REFER_TABLE_TITLE %> ALIGN="center"><font color="white">企業名</font></td>
			<td noWrap width="60px" height="26px" bgcolor=<% = REFER_TABLE_TITLE %> ALIGN="center"><font color="white">受注状況</font></td>
			<td noWrap width="60px" height="26px" bgcolor=<% = REFER_TABLE_TITLE %> ALIGN="center"><font color="white">受注件数</font></td>
			<td noWrap width="80px" height="26px" bgcolor=<% = REFER_TABLE_TITLE %> ALIGN="center"><font color="white">受注金額</font></td>
			<td noWrap width="140px" height="26px" bgcolor=<% = REFER_TABLE_TITLE %> ALIGN="center"><font color="white">締時間</font></td>
			<td noWrap width="80px" height="26px" bgcolor=<% = REFER_TABLE_TITLE %> ALIGN="center"><font color="white">標準締時間</font></td>
			<td noWrap width="30px" height="26px" bgcolor=<% = REFER_TABLE_TITLE %> ALIGN="center"><font color="white">DL</font></td>
			<%if apintHattyuCommentUseFlg = 1 then%>
				<td noWrap width="80px" height="26px" bgcolor=<% = REFER_TABLE_TITLE %> ALIGN="center"><font color="white">発注コメント</font></td>
			<%end if%>
		</tr>
<%
		for xIdx = 0 to ubound(aparrDataTbl,2)
			'受注状況
			xJyutyuJyokyo = aparrDataTbl(2,xIdx) & "/" & aparrDataTbl(8,xIdx) & "/" & aparrDataTbl(3,xIdx)
			if apintHattyuCommentUseFlg = 1 then
				xHattyuCommentKubun = cint(aparrDataTbl(10,xIdx))
			else
				xHattyuCommentKubun = 0
			end if
%>
			<tr>
				<td noWrap width="70px" height="26px" bgcolor=<% = REFER_TABLE_FIELD %> ALIGN="right">
				<A href="javascript:asOpenWin(<%= aparrDataTbl(0,xIdx)%>,'<%= apstrHattyuDay%>','<%= CStr(aparrDataTbl(1,xIdx))%>','<%= aparrDataTbl(6,xIdx)%>',<%= apintJyouken%>,'<%= apstrSysDate%>',<%= xIdx%>,<%=xHattyuCommentKubun%>);">
				<%= cfSetSpace(aparrDataTbl(0,xIdx)) %></a></td>
				<td noWrap width="200px" height="26px" bgcolor=<% = REFER_TABLE_FIELD %> ALIGN="left">
				<A href="javascript:asOpenWin(<%= aparrDataTbl(0,xIdx)%>,'<%= apstrHattyuDay%>','<%= CStr(aparrDataTbl(1,xIdx))%>','<%= aparrDataTbl(6,xIdx)%>',<%= apintJyouken%>,'<%= apstrSysDate%>',<%= xIdx%>,<%=xHattyuCommentKubun%>);">
				<%= cfSetSpace(aparrDataTbl(1,xIdx)) %></a></td>
				<td noWrap width="60px" height="26px" bgcolor=<% = REFER_TABLE_FIELD %> ALIGN="center"><%= cfSetSpace(xJyutyuJyokyo) %></td>
				<td noWrap width="60px" height="26px" bgcolor=<% = REFER_TABLE_FIELD %> ALIGN="right"><%= cfSetSpace(formatnumber(aparrDataTbl(4,xIdx),0,-1,0,-1)) %></td>
				<td noWrap width="80px" height="26px" bgcolor=<% = REFER_TABLE_FIELD %> ALIGN="right"><%= cfSetSpace(formatnumber(aparrDataTbl(5,xIdx),0,-1,0,-1)) %></td>
				<td noWrap width="140px" height="26px" bgcolor=<% = REFER_TABLE_FIELD %> ALIGN="center"><%= cfSetSpace(aparrDataTbl(6,xIdx)) %></td>
				<td noWrap width="80px" height="26px" bgcolor=<% = REFER_TABLE_FIELD %> ALIGN="center"><%= cfSetSpace(aparrDataTbl(7,xIdx)) %></td>
				<td noWrap width="30px" height="26px" bgcolor=<% = REFER_TABLE_FIELD %> ALIGN="center"><input type="checkbox" name="chkDownLoad<%=xIdx%>"
				<%if cint(aparrDataTbl(9,xIdx)) = 1 then%>
				checked
				<%end if%>
				>
				<input type="hidden" name="hidKigyoCD<%=xIdx%>" value="<%= aparrDataTbl(0,xIdx)%>"></td>
				<%'発注コメント使用可能時のみ%>
				<%if apintHattyuCommentUseFlg = 1 then%>
					<%select case xHattyuCommentKubun%>
						<%Case 0%>
							<td noWrap width="80px" height="26px" bgcolor="A9AAA1" ALIGN="center">
							&nbsp;
						<%Case 1%>
							<td noWrap width="80px" height="26px" bgcolor=<% = REFER_TABLE_FIELD %> ALIGN="center">
							&nbsp;
						<%Case 2%>
							<td noWrap width="80px" height="26px" bgcolor=<% = REFER_TABLE_FIELD %> ALIGN="center">
							有
					<%end select%>
					</td>
				<%end if%>
			</tr>
		<%Next%>
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber"     value="<%= aplngRcdNum %>">
		<input type="hidden" name="hidHattyubi"      value="<%= apstrHattyuDay %>">
		<input type="hidden" name="hidHyoujiKensu"   value="<%= apintHyoujiKensu %>">
		<input type="hidden" name="hidPhase"         value="2">
		<input type="hidden" name="hidSakusei"       value="<%= apstrSysDate%>">
		<input type="hidden" name="rdoShitei"        value="<%= apintJyouken%>">
		<input type="hidden" name="hidDataKensu"     value="<%= Ubound(aparrDataTbl,2)%>">	
		<input type="hidden" name="hidHattyuCommentUseFlg" value="<%=apintHattyuCommentUseFlg%>">
	</table>
	</form>
	<form target="fraCommand" action="command.asp" method="post" name="frmDLON">
		<input type="hidden" name="hidPhase" value="0">
	</form>
	<form target="SubWin2" action="../gjf020/default.asp" method="post" name="frmPop" onsubmit="return false">
		<input type="hidden" name="hidKigyoCd">
		<input type="hidden" name="hidHattyubi">
		<input type="hidden" name="hidKigyouNm">
		<input type="hidden" name="hidrdoJyoken">
		<input type="hidden" name="hidShimeTime">
		<input type="hidden" name="hidSakusei">
		<input type="hidden" name="hidHattyuCommentKubun">
	</form>

<%
end sub
%>

<%
Function afInsertWork()
'************************************************************************
'*  関数名		: Function afInsertWork
'*  版数		: 001
'*  機能概要	: ワーク作成
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: ※ｽﾄｱﾄﾞより移植（使用ﾜｰｸﾃｰﾌﾞﾙ変更）
'*  更新履歴	: 2009/02/20 Ver 001 新規作成  by 大庭
'*				: 2009/06/16 Ver 002 修正  by 東嶋
'*				: Rev 12.9.12 発注コメント機能追加対応 by tamura
'************************************************************************
	Dim xSql
	Dim xDateFr
	Dim xDateTo
	Dim xTempData()
	Dim xTemp

On Error Resume Next
	
	afInsertWork = False 
	
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO WJ_受注確定照会_店舗"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業名称"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 締時間"
	xSql = xSql & "     , 標準締時間"
	xSql = xSql & "     , 受注件数"
	xSql = xSql & "     , 受注金額"
	xSql = xSql & "     , 受注ﾌﾗｸﾞ"
	xSql = xSql & "     , 受注対象ﾌﾗｸﾞ"
	xSql = xSql & "     , ﾀﾞｳﾝﾛｰﾄﾞ区分"
	xSql = xSql & "     , ﾁｪｯｸﾌﾗｸﾞ "
	'発注コメント使用可能時のみ
	if apintHattyuCommentUseFlg = 1 then
		xSql = xSql & "     , 発注ｺﾒﾝﾄ表示区分 "
	end if
	xSql = xSql & "       ) "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , M_企業仕入先.企業CD"
	xSql = xSql & "     , M_企業.企業略称"
	xSql = xSql & "     , M_店舗仕入先選択.店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , CASE WHEN " & apintJyouken & " = 0 THEN H_発注締管理F.発注締時間 ELSE '' END AS 締時間"	
	xSql = xSql & "     , M_企業仕入先.発注締時間 AS 標準締時間"
	xSql = xSql & "     , IsNull(受注件数, 0) AS 受注件数"
	xSql = xSql & "     , IsNull(受注金額, 0) AS 受注金額"
	xSql = xSql & "     , CASE WHEN IsNull(受注件数, 0) = 0 THEN 0 ELSE 1 END AS ﾌﾗｸﾞ"
	xSql = xSql & "     , 0 AS 受注対象ﾌﾗｸﾞ"
	xSql = xSql & "     , 1 AS ﾀﾞｳﾝﾛｰﾄﾞ区分"
	xSql = xSql & "     , IsNull(chk_Cd, 0)"
	'発注コメント使用可能時のみ
	if apintHattyuCommentUseFlg = 1 then
		xSql = xSql & "     , (CASE WHEN M_取引設定.発注時ｺﾒﾝﾄ使用区分 IS NULL THEN 0 ELSE (CASE WHEN H_発注コメントF.企業CD IS NULL THEN 1 ELSE 2 END) END) AS 発注ｺﾒﾝﾄ表示区分 "
	end if
	xSql = xSql & "  FROM (SELECT 企業CD,仕入先CD,発注締時間 FROM M_企業仕入先 WHERE M_企業仕入先.仕入先CD = " & aplngShiireCd
	xSql = xSql & "       ) AS M_企業仕入先"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT * FROM M_店舗仕入先選択 WHERE 仕入先CD=" & aplngShiireCd
	xSql = xSql & "       ) AS M_店舗仕入先選択"
	xSql = xSql & "	   ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD"
	xSql = xSql & "   AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業"
	xSql = xSql & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD"		
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD,仕入先CD, 発注締時間 FROM H_発注締管理F WHERE 発注締日 = '" & apstrHattyuDay& "'"
	xSql = xSql & "       ) H_発注締管理F"
	xSql = xSql & "    ON M_企業仕入先.企業CD = H_発注締管理F.企業CD"
	xSql = xSql & "   AND M_企業仕入先.仕入先CD = H_発注締管理F.仕入先CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD,店舗CD,仕入先CD,営業所CD,0 as chk_Cd FROM M_仕入先営業所設定 WHERE 仕入先CD =" & aplngShiireCd
	xSql = xSql & "            UNION"
	xSql = xSql & "        SELECT S_入出荷予定伝票HF.企業CD,S_入出荷予定伝票HF.店舗CD,S_入出荷予定伝票HF.仕入先CD,仕入先営業所CD as 営業所CD,1 as chk_Cd "
	xSql = xSql & " 		 FROM S_入出荷予定伝票HF ,M_仕入先営業所設定"
	xSql = xSql & " 		WHERE S_入出荷予定伝票HF.仕入先CD =" & aplngShiireCd
	if apintJyouken = 0 then '受注日
		xSql = xSql & "       AND 発注日 = '" & apstrHattyuDay& "'"
	else						'納品日
		xSql = xSql & "       AND 仕入日 = '" & apstrHattyuDay& "'"
		xSql = xSql & "       AND 発注日 <> '' AND 発注日 is Not Null"
	end if
	xSql = xSql & "           AND 仕入先営業所CD =" & aplngEigyouCd
	xSql = xSql & "           AND S_入出荷予定伝票HF.企業CD=M_仕入先営業所設定.企業CD"
	xSql = xSql & "           AND S_入出荷予定伝票HF.店舗CD=M_仕入先営業所設定.店舗CD"
	xSql = xSql & "           AND S_入出荷予定伝票HF.仕入先CD=M_仕入先営業所設定.仕入先CD"
	xSql = xSql & "           AND S_入出荷予定伝票HF.仕入先営業所CD<>M_仕入先営業所設定.営業所CD"
	xSql = xSql & "       ) TMP_営業所"
	xSql = xSql & "    ON M_店舗仕入先選択.企業CD = TMP_営業所.企業CD"
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = TMP_営業所.店舗CD"
	xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = TMP_営業所.仕入先CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD, 店舗CD, 仕入先CD,SUM(明細件数) AS 受注件数,SUM(伝票合計金額) AS 受注金額"
	xSql = xSql & " 		   FROM S_入出荷予定伝票HF"
	xSql = xSql & " 		   WHERE 仕入先CD=" & aplngShiireCd
	xSql = xSql & " 			 AND 仕入先営業所CD =" & aplngEigyouCd
	if apintJyouken = 0 then '受注日
		xSql = xSql & " 		 AND 発注日 = '" & apstrHattyuDay& "'"
	else						'納品日
		xSql = xSql & " 		 AND 仕入日 = '" & apstrHattyuDay& "'"
		xSql = xSql & " 		 AND 発注日 <> '' AND 発注日 is Not Null"
	end if
	xSql = xSql & " 			 GROUP BY 企業CD, 店舗CD, 仕入先CD"
	xSql = xSql & "       ) AS 入出荷予定伝票HF"
	xSql = xSql & "    ON M_店舗仕入先選択.企業CD = 入出荷予定伝票HF.企業CD"
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = 入出荷予定伝票HF.店舗CD"
	xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = 入出荷予定伝票HF.仕入先CD"
	'発注コメント使用可能時のみ
	if apintHattyuCommentUseFlg = 1 then
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "       M_取引設定"
		xSql = xSql & "    ON M_取引設定.企業CD = M_企業仕入先.企業CD"
		xSql = xSql & "   AND M_取引設定.仕入先CD = M_企業仕入先.仕入先CD"
		xSql = xSql & "   AND M_取引設定.発注時コメント使用区分 = 1"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "       (SELECT * FROM H_発注コメントF "
		xSql = xSql & "				WHERE H_発注コメントF.仕入先CD = " & aplngShiireCd
		if apintJyouken = 0 then
			xSql = xSql & "			AND H_発注コメントF.発注日 = '" & apstrHattyuDay & "'"
		else
			xSql = xSql & "			AND H_発注コメントF.納品日 = '" & apstrHattyuDay & "'"
		end if
		xSql = xSql & "				AND H_発注コメントF.締フラグ = 1"
		xSql = xSql & "		  ) AS H_発注コメントF "
		xSql = xSql & "    ON H_発注コメントF.企業CD = M_取引設定.企業CD"
		xSql = xSql & "   AND H_発注コメントF.店舗CD = M_店舗仕入先選択.店舗CD "
		xSql = xSql & "   AND H_発注コメントF.仕入先CD = M_取引設定.仕入先CD"
		if aplngEigyouCd = 0 then    
			xSql = xSql & "   AND H_発注コメントF.営業所CD = 0 "
		else
			xSql = xSql & "   AND H_発注コメントF.営業所CD = TMP_営業所.営業所CD "
		end if
	end if
	if aplngEigyouCd = 0 then     '営業所CD=0
		xSql = xSql & " WHERE (TMP_営業所.営業所CD is null or TMP_営業所.CHK_CD = 1)"
	else
		xSql = xSql & " WHERE (TMP_営業所.営業所CD = " & aplngEigyouCd & " or TMP_営業所.CHK_CD = 1)"
	end if
	'発注コメント使用可能時のみ
	if apintHattyuCommentUseFlg = 1 then
		xSql = xSql & " GROUP BY M_企業仕入先.企業CD, M_企業.企業略称, M_店舗仕入先選択.店舗CD, M_店舗.店舗名称,H_発注締管理F.発注締時間 "
		xSql = xSql & " ,M_企業仕入先.発注締時間,受注件数,受注金額,受注件数,chk_Cd,M_取引設定.発注時ｺﾒﾝﾄ使用区分,H_発注コメントF.企業CD "
	end if
	xSql = xSql & " ORDER BY M_企業仕入先.企業CD"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afInsertWork(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gjf010")
		apintErrCd = 1
		Exit Function
	End If
	
	'正常終了
	afInsertWork = True

End Function
%>

<%
function afUpdTaisyoFlg(pKigyo,pTenpo,vFlg)
'************************************************************************
'*  関数名　　: afpGetDayHaiso() 
'*  版数　　　: 001
'*  機能概要　: 受注対象ﾌﾗｸﾞを更新
'*  引数　　　: pKigyo	  : 企業CD
'*　　　　　　: pTenpo	  : 店舗CD
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2009/02/20　Rev 9.2.20　新規作成  by 大庭
'************************************************************************
afUpdTaisyoFlg = false 
Dim xSql 

	xSql = "UPDATE WJ_受注確定照会_店舗 set 受注対象ﾌﾗｸﾞ=1 "
	xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & "  AND 作成日時='" & apstrSysDate & "'"
	if vFlg = 1 then
		xSql = xSql & "  AND 企業CD=" & pKigyo
		xSql = xSql & "  AND 店舗CD=" & pTenpo
	else
		xSql = xSql & "  AND ﾁｪｯｸﾌﾗｸﾞ=0"
		xSql = xSql & "  AND 企業CD=" & pKigyo
		xSql = xSql & "  AND 店舗CD IN ("
		xSql = xSql & "   SELECT distinct WJ_受注確定照会_店舗.店舗CD "
		xSql = xSql & "    FROM WJ_受注確定照会_店舗 "
		xSql = xSql & "    left join M_配送基本店舗"
		xSql = xSql & "     ON  WJ_受注確定照会_店舗.企業CD= M_配送基本店舗.企業CD"
		xSql = xSql & "     AND WJ_受注確定照会_店舗.店舗CD= M_配送基本店舗.店舗CD	"
		xSql = xSql & "   left join M_仕入先ｶﾚﾝﾀﾞ 店舗ｶﾚﾝﾀﾞ"
		xSql = xSql & "     ON WJ_受注確定照会_店舗.企業CD= 店舗ｶﾚﾝﾀﾞ.企業CD"
		xSql = xSql & "     AND WJ_受注確定照会_店舗.店舗CD=店舗ｶﾚﾝﾀﾞ.店舗CD"
		xSql = xSql & "     AND 日付 between '" & apstrHattyuDay & "' and '" & Format(DateAdd("d",28,apstrHattyuDay),"yyyy/mm/dd") & "'"
		xSql = xSql & "     AND 店舗ｶﾚﾝﾀﾞ.店舗CD<>0 "
		xSql = xSql & "   WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & "     AND 作成日時='" & apstrSysDate & "'"
		xSql = xSql & "     AND M_配送基本店舗.店舗CD is  null"
		xSql = xSql & "     AND 店舗ｶﾚﾝﾀﾞ.店舗CD is  null"
		xSql = xSql & "     AND WJ_受注確定照会_店舗.企業CD=" & pKigyo & ")"
	end if
	
	objConn.execute xSql
	
	if err<> 0 then
		apintErrCd = 1
		call csOutputLogTxt(err.number, "afUpdTaisyoFlg(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gjf010")
		exit function
	end if

afUpdTaisyoFlg = true

end function
%>

<%
Function afJudgeJuchu()
'************************************************************************
'*  関数名　　: Function afJudgeJuchu() 
'*  版数　　　: 001
'*  機能概要　: 入力発注日に発注されるべき店舗かどうかの判定を行う
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  更新履歴　: 2009/02/20　Rev 9.2.20　新規作成（ﾚｽﾎﾟﾝｽ改善の為､企業OR営業所単位と店舗単位に分けて判定）by 大庭
'************************************************************************	
	Dim xWhereStr
	Dim xStaCnt
	Dim xIdx
	Dim xOldKigyo

	afJudgeJuchu = False
	
	xStaCnt = 0
	
	xStr = " SELECT 発注日切替時間 from M_ｺﾝﾄﾛｰﾙ WHERE ID = 1"
	select case cfGetSearchData(xStr,agstrKirikaeTime,false)
	CASE SQL_NG
		agErrorFlg = 1
		Call ErrorHTML
		call csOutputLogTxt(err.number, "afJudgeJuchu(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gjf010")
		exit function
	end select
	
	'店舗単位の設定が無い店舗を取得
	xStr = " SELECT distinct WJ_受注確定照会_店舗.企業CD,WJ_受注確定照会_店舗.店舗CD "
	xStr = xStr & "FROM WJ_受注確定照会_店舗 "
	xStr = xStr & "left join M_配送基本店舗"
	xStr = xStr & "  ON  WJ_受注確定照会_店舗.企業CD= M_配送基本店舗.企業CD"
	xStr = xStr & "  AND WJ_受注確定照会_店舗.店舗CD= M_配送基本店舗.店舗CD	"
	xStr = xStr & "left join M_仕入先ｶﾚﾝﾀﾞ 店舗ｶﾚﾝﾀﾞ"
	xStr = xStr & "  ON WJ_受注確定照会_店舗.企業CD= 店舗ｶﾚﾝﾀﾞ.企業CD"
	xStr = xStr & "  AND WJ_受注確定照会_店舗.店舗CD=店舗ｶﾚﾝﾀﾞ.店舗CD"
	xStr = xStr & "  AND 日付 between '" & apstrHattyuDay & "' and '" & Format(DateAdd("d",28,apstrHattyuDay),"yyyy/mm/dd") & "'"
	xStr = xStr & "  AND 店舗ｶﾚﾝﾀﾞ.店舗CD<>0 "
	xStr = xStr & "WHERE SESSIONID='" & Session.SessionID & "'"
	xStr = xStr & "  AND 作成日時='" & apstrSysDate & "'"
	xStr = xStr & "  AND M_配送基本店舗.店舗CD is  null"
	xStr = xStr & "  AND 店舗ｶﾚﾝﾀﾞ.店舗CD is  null"
	xStr = xStr & "  AND ﾁｪｯｸﾌﾗｸﾞ=0"

	SELECT CASE cfMkArraySearchData(xStr,xRecCnt,xArrayTenpo,false)	
	CASE SQL_NG
		apintErrCd = 1
		call csOutputLogTxt(err.number, "afJudgeJuchu(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gjf010")
		exit function
	case SQL_SUCCESS
		'企業単位 or 営業所単位での判定
		xOldKigyo = 0 
		FOR xIdx=0 to ubound(xArrayTenpo,2)
			if xOldKigyo <> ccur(xArrayTenpo(0, xIdx)) then
			'☆☆☆　Satus表示　☆☆☆☆
				if clng(xIdx)>=clng(xStaCnt)*clng(ubound(xArrayTenpo,2))/15 then
					call csSetPGSTATUS_Bar(1)
					xStaCnt=xStaCnt+1
				end if			
				if apintJyouken = 0 then
					if Not(afpGetDayHaiso(xArrayTenpo(0, xIdx),xArrayTenpo(1, xIdx),aplngShiireCd,apstrHattyuDay,0)) then
						exit function
					end if
				else
					if Not(afpChkDayHaiso(xArrayTenpo(0, xIdx),xArrayTenpo(1, xIdx),aplngShiireCd,apstrHattyuDay,0)) then
						exit function
					end if
				end if
				xOldKigyo = ccur(xArrayTenpo(0, xIdx))
			end if
		NEXT
	end select 
	
	'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆

	'店舗単位の設定がある店舗を取得
	xStr = " SELECT distinct WJ_受注確定照会_店舗.企業CD,WJ_受注確定照会_店舗.店舗CD "
	xStr = xStr & "FROM WJ_受注確定照会_店舗 "
	xStr = xStr & "left join M_配送基本店舗"
	xStr = xStr & "  ON  WJ_受注確定照会_店舗.企業CD= M_配送基本店舗.企業CD"
	xStr = xStr & "  AND WJ_受注確定照会_店舗.店舗CD= M_配送基本店舗.店舗CD	"
	xStr = xStr & "left join M_仕入先ｶﾚﾝﾀﾞ 店舗ｶﾚﾝﾀﾞ"
	xStr = xStr & "  ON WJ_受注確定照会_店舗.企業CD= 店舗ｶﾚﾝﾀﾞ.企業CD"
	xStr = xStr & "  AND WJ_受注確定照会_店舗.店舗CD=店舗ｶﾚﾝﾀﾞ.店舗CD"
	xStr = xStr & "  AND 日付 between '" & apstrHattyuDay & "' and '" & Format(DateAdd("d",28,apstrHattyuDay),"yyyy/mm/dd") & "'"
	xStr = xStr & "  AND 店舗ｶﾚﾝﾀﾞ.店舗CD<>0 "
	xStr = xStr & "WHERE SESSIONID='" & Session.SessionID & "'"
	xStr = xStr & "  AND 作成日時='" & apstrSysDate & "'"
	xStr = xStr & "  AND (M_配送基本店舗.店舗CD is not null"
	xStr = xStr & "         OR 店舗ｶﾚﾝﾀﾞ.店舗CD is not null"
	xStr = xStr & "         OR ﾁｪｯｸﾌﾗｸﾞ=1)"
	
	SELECT CASE cfMkArraySearchData(xStr,xRecCnt,xArrayTenpo,false)	

	CASE SQL_NG
		apintErrCd = 1
		call csOutputLogTxt(err.number, "afJudgeJuchu(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gjf010")
		exit function
	case SQL_SUCCESS
		
		FOR xIdx=0 to ubound(xArrayTenpo,2)
	'☆☆☆　Satus表示　☆☆☆☆
			if clng(xIdx)>=clng(xStaCnt)*clng(ubound(xArrayTenpo,2))/15 then
				call csSetPGSTATUS_Bar(1)
				xStaCnt=xStaCnt+1
			end if
			if apintJyouken = 0 then
				if Not(afpGetDayHaiso(xArrayTenpo(0, xIdx),xArrayTenpo(1, xIdx),aplngShiireCd,apstrHattyuDay,1)) then
					exit function
				end if
			else
				if Not(afpChkDayHaiso(xArrayTenpo(0, xIdx),xArrayTenpo(1, xIdx),aplngShiireCd,apstrHattyuDay,1)) then
					exit function
				end if
			end if
		NEXT
	end select 	

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	afJudgeJuchu = True
End Function
%>


<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/10/08 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim xMsg
	
	'DL以外の場合、ステータス表示終了
	If apintPhase <> 2 Then
		Call csSetPGSTATUS_F
		Call csClsPGSTATUS
	End If
	
	'HTML作成
	Select Case apintErrCd
		Case 0
			xMsg = "照会できる企業が登録されていません"
		Case 1
			xMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
		Case 2
			xMsg = "ダウンロード対象データが存在しません"
		Case 3
			xMsg = "ダウンロードが正常に終了しました"
	End Select
	
%>
<body onload="frmDLOFF.submit();//idStatus.innerText=''">
<form target="fraCommand" action="command.asp" method="post" name="frmDLOFF">
<center>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="90%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
		<font color="red"><strong><%= xMsg%><strong></font>
		<input type="hidden" name="hidPhase" value="1">
	</td>
</tr>
</table>
</center>
</form>
</body>
</html>
<%
End Sub
%>