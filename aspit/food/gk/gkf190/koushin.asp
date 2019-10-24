<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : koushin.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 更新を行う
'*  備考　　　　　:
'*  更新履歴　　　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_STYLESHEET %>">
</head>

<script language="javascript">
<!--
	history.forward(); 

function asOpenWin()
{
	Win = window.open("","ReloadWin","toolbar=no,location=no,width=775,height=480,directories=no,status=no,menubar=no,scrollbars=no,resizable=no");
	Win.moveTo(0,0);
	frmKoushin.submit();
}
-->
</script>

<%
dim xSQL
dim apstrData

Dim agstrKoushinbi			'更新日

'************ヘッダーファイル用***************
Dim agintKigyoCd			'企業CD
Dim aglngFCKigyoCd			'FC親企業CD
Dim aglngDenpyouNo			'伝票番号
Dim aglngShiiresakiCd		'仕入先コード
Dim agstrShiharaibi 		'支払日	
Dim aglngGoukeiKin          '伝票合計金額
Dim agstrUserId			    'ﾕｰｻﾞｰID

'****************明細ファイル用****************
Dim agintGyoNo				'行番号
Dim agcurShiharaiHou		'支払方法
Dim agcurShiharaiKin		'支払金額
Dim aglngTegataNo			'手形番号
Dim agstrTegataMankibi		'手形満期日
Dim agintMeisaiCnt          '明細行数

'****************企業マスタ用*****************
Dim agstrDataH				'支払伝票ﾍｯﾀﾞｰF情報
Dim agstrDataM				'支払伝票明細F情報
Dim agintPhase				'新規登録・更新判定フラグ
Dim agintErrCd				'エラーコード用変数
Dim agstrErrMsg				'エラーメッセージストリング

Dim apintCutCnt				'新規登録時の0円明細カウンタ
Dim apobjCommand
Dim i						'添え字

	call asMain()

Sub asMain()

	'買掛締めチェック
	xSQL = "SELECT 買掛締年月日 FROM S_FC買掛締F" & _
		   " WHERE FCｵｰﾅｰ企業CD=" & clng(Session("wk_ComCD")) & _
		   " AND 企業CD=" & clng(request("hidFCKigyoCd")) & _
		   " AND 仕入先CD=" & request("hidShiharaiCd") & _
		   " AND 買掛締年月日>='" & request("hidShiharaibi") & "'"

	if cfGetSearchData(xSQL,apstrData,true) = SQL_SUCCESS then 
		'検索結果HTML
		call asErrShime(apstrData)
		exit sub
	end if

	'セッションチェック
	if not cfSessionChk then exit sub
	agintPhase = request("hidPhase")							'更新フラグ
	agintKigyoCd = clng(Session("wk_ComCD"))					'企業CD
	aglngFCKigyoCd = clng(request("hidFCKigyoCd"))				'FC親企業CD

	if (Request("hidDenpyouNo")="*") then
		aglngDenpyouNo=0
	else
		aglngDenpyouNo =clng(Request("hidDenpyouNo"))			'伝票番号
	end if
	
	aglngShiiresakiCd = cfZeroFmt(Request("hidShiharaiCd"),8)	'仕入先CD
	agstrShiharaibi = Request("hidShiharaibi")					'支払日
	agstrKoushinbi = Request("hidLastKoushinbi")				'更新日
	
	if ccur(Request("hidGoukeiKingaku"))<0 then
		aglngGoukeiKin = "-" & cfZeroFmt(ccur(Request("hidGoukeiKingaku"))*(-1),8)	'伝票合計金額
	else
		aglngGoukeiKin = "+" & cfZeroFmt(Request("hidGoukeiKingaku"),8)	'伝票合計金額
	end if
	
	agstrUserId = Session("LogonID")							'ﾕｰｻﾞｰID
	agintMeisaiCnt = cint(Request("hidMeisaiCnt"))-1			'明細行数

'	'ﾍｯﾀﾞｰ情報	
'	agstrDataH = aglngShiiresakiCd & agstrShiharaibi & aglngGoukeiKin 
'	'明細情報
'	agstrDataM=""
'	
'	For	i=0 to cint(Request("hidMeisaiCnt"))-1
'		'手形ナンバー
'		if Request("txtTegataNo" & i) = "" then
'			aglngTegataNo = "00000000"
'		else
'			aglngTegataNo = cfZeroFmt(Request("txtTegataNo" & i),8)
'		end if	
'		
'		'手形満期日
'		if Request("selMankibi_Year" & i) = "NOSELECT" then
'			agstrTegataMankibi = "0000000000"
'		else
'			agstrTegataMankibi = cfFormatDate(Request("selMankibi_Year" & i),Request("selMankibi_Month" & i),Request("selMankibi_Day" & i))
'		end if
'		
'		'支払金額(マイナスチェック)
'		if ccur(Request("txtKingaku" & i))<0 then
'			agcurShiharaiKin="-" & cfZeroFmt(ccur(Request("txtKingaku" & i))*(-1),8)
'		else
'			agcurShiharaiKin="+" & cfZeroFmt(Request("txtKingaku" & i),8)
'		end if
'		
'		agstrDataM = agstrDataM & Request("hidKoushinFlg" & i) & cfZeroFmt(Request("hidGyoNo" & i),2) & _
'					 Request("selShiharaiMethod" & i) & agcurShiharaiKin & _
'					 aglngTegataNo & agstrTegataMankibi
'	Next

	'┌────────┐
	'│◆支払伝票更新◆│
	'└────────┘
	'DB接続
	call cfConnectDatabase
	objConn.BeginTrans				'ﾄﾗﾝｻﾞｸｼｮﾝ
	
	'●M_企業更新(伝票番号のインクリメント)
	if (aglngDenpyouNo=0) then
		xSQL = " select 支払最終伝票番号,支払終了伝票番号,支払開始伝票番号 from M_企業" & _
			   " Where 企業CD=" & agintKigyoCd	
		objRS.Open xSQL,objConn,3,3
	
		'最新伝票番号取得
		if objRS.EOF then 
		'データベース接続解除
			objRS.close
			objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
			call cfCloseDatabase
			agstrErrMsg="データがありませんでした（企業M）"
			call asErrorHTML
			exit sub
		else
			if clng(objRS("支払最終伝票番号")) >= clng(objRS("支払終了伝票番号")) then
				aglngDenpyouNo = clng(objRS("支払開始伝票番号"))	
			else
				aglngDenpyouNo = clng(objRS("支払最終伝票番号")) + 1
			end if
			objRS.close

			xSQL = "UPDATE M_企業 SET" & _
				   " 支払最終伝票番号=" & aglngDenpyouNo & _
				   " ,ﾕｰｻﾞID='" & Session("LogonID") & "'" & _
				   " ,更新日付='" & cfSetDatetime() & "'" & _ 
				   " WHERE 企業CD=" & agintKigyoCd
			objConn.execute(xSQL)

			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				call cfCloseDatabase
				agstrErrMsg = "データベースエラー(管理者に問い合わせてください)<エラーコード>" & err
				call asErrorHTML
				exit sub
			end if
		end if
	end if

'	'ｵﾌﾞｼﾞｪｸﾄ生成
'	Set apobjCommand = Server.CreateObject ("ADODB.Command")
'
'	'FC支払伝票更新処理
'	With apobjCommand
'		'ｺﾈｸﾄ
'		Set .ActiveConnection = objConn
'		'TimeOut時間の設定
'		.CommandTimeout = SQL_TIMEOUT
'		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
'		.CommandType = 4
'		'ｽﾄｱﾄﾞ名設定	
'		.CommandText = "PK_支払伝票"
'		'ﾊﾟﾗﾒｰﾀ設定
'		.Parameters.Append .CreateParameter("ErrCd",3,4)								'エラーCD
'		.Parameters.Append .CreateParameter("KigyoCd",3,1,,agintKigyoCd)				'企業CD
'		.Parameters.Append .CreateParameter("DenpyouNo",3,1,,aglngDenpyouNo)			'企業伝票番号
'		.Parameters.Append .CreateParameter("UserId",200,1,8,agstrUserId)				'ﾕｰｻﾞｰID
'		.Parameters.Append .CreateParameter("Phase",3,1,,agintPhase)					'更新フラグ
'		.Parameters.Append .CreateParameter("DataH",200,1,27,agstrDataH)				'ﾍｯﾀﾞｰﾃﾞｰﾀ
'		.Parameters.Append .CreateParameter("MeisaiCnt",3,1,,agintMeisaiCnt)			'明細カウント
'		.Parameters.Append .CreateParameter("DataM",200,1,217,agstrDataM)				'明細ﾃﾞｰﾀ
'		.Parameters.Append .CreateParameter("LastKoushinbi",200,1,19,agstrKoushinbi)	'更新日付
'		'実行
'		.Execute	
'	end with
'	
'	agintErrCd = apobjCommand.Parameters("ErrCd").value
'	agstrErrMsg = ""
'	if cint(agintErrCd) <> 0 then
'		select case agintErrCd
'		case 777
'			agstrErrMsg = "企業コード「" & agintKigyoCd & "」は他ユーザーによって削除されています。"
'		case 900
'			agstrErrMsg = "伝票番号" & aglngDenpyouNo & "は他ユーザーによって更新されています"
'		case 950
'			agstrErrMsg = "伝票番号" & aglngDenpyouNo & "のデータは他ユーザーによって登録されています"
'		case else
'			agstrErrMsg = "データベースエラー(管理者に問い合わせてください)<エラーコード>" & agintErrCd
'		end select
'		call asErrorHTML
'	else
'		call KekkaHtml
'	end if

	'●支払伝票HF更新
	if (agintPhase=0) then		'更新
		xSQL = "UPDATE K_FC支払伝票HF SET "
		xSQL = xSQL & "伝票合計金額=" & aglngGoukeiKin & ","
		xSQL = xSQL & "ﾕｰｻﾞID='" & agstrUserId & "',"
		xSQL = xSQL & "更新日付='" & cfSetDatetime() & "' "
		xSQL = xSQL & "WHERE 企業CD=" & agintKigyoCd  & " "
		xSQL = xSQL & "AND 伝票番号=" & aglngDenpyouNo  & " "
		xSQL = xSQL & "AND FC親企業CD=" & aglngFCKigyoCd  & " "
		xSQL = xSQL & "AND 仕入先CD=" & aglngShiiresakiCd  & " "
		xSQL = xSQL & "AND 支払日=" & "'" & agstrShiharaibi & "'"
	else						'新規登録
		xSQL = "INSERT K_FC支払伝票HF ("
		xSQL = xSQL & "企業CD,伝票番号,FC親企業CD,"
		xSQL = xSQL & "仕入先CD,支払日,"
		xSQL = xSQL & "伝票合計金額,ﾕｰｻﾞID,更新日付) VALUES ("
		xSQL = xSQL & agintKigyoCd & "," & aglngDenpyouNo & "," & aglngFCKigyoCd & ","
		xSQL = xSQL & aglngShiiresakiCd & ",'" & agstrShiharaibi & "',"
		xSQL = xSQL & aglngGoukeiKin & ",'" & agstrUserId & "','" & cfSetDatetime() & "')"
	end if
	objConn.execute(xSQL)

	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
		call cfCloseDatabase
		agstrErrMsg = "データベースエラー(管理者に問い合わせてください)<エラーコード>" & err
		call asErrorHTML
		exit sub
	end if

	apintCutCnt = 0
	'●支払伝票MF更新
	For	i=0 to cint(Request("hidMeisaiCnt"))-1
		'手形ナンバー
		if Request("txtTegataNo" & i) = "" then
			aglngTegataNo = "NULL"
		else
			aglngTegataNo = cfZeroFmt(Request("txtTegataNo" & i),8)
		end if	
		
		'手形満期日
		if Request("selMankibi_Year" & i) = "NOSELECT" then
			agstrTegataMankibi = ""
		else
			agstrTegataMankibi = cfFormatDate(Request("selMankibi_Year" & i),Request("selMankibi_Month" & i),Request("selMankibi_Day" & i))
		end if
		
		'支払金額(マイナスチェック)
		if ccur(Request("txtKingaku" & i))<0 then
			agcurShiharaiKin="-" & cfZeroFmt(ccur(Request("txtKingaku" & i))*(-1),8)
		else
			agcurShiharaiKin="+" & cfZeroFmt(Request("txtKingaku" & i),8)
		end if

		if Request("hidKoushinFlg" & i)=0 then		'更新
			xSQL = "UPDATE K_FC支払伝票MF SET "
			xSQL = xSQL & "支払方法=" & Request("selShiharaiMethod" & i) & ","
			xSQL = xSQL & "支払金額=" & agcurShiharaiKin & ","
			xSQL = xSQL & "手形番号=" & aglngTegataNo & ","
			xSQL = xSQL & "手形満期日='" & agstrTegataMankibi & "',"
			xSQL = xSQL & "ﾕｰｻﾞID='" & agstrUserId & "',"
			xSQL = xSQL & "更新日付='" & cfSetDatetime() & "' "
			xSQL = xSQL & "WHERE 企業CD=" & agintKigyoCd & " "
			xSQL = xSQL & "AND 伝票番号=" & aglngDenpyouNo & " "
			xSQL = xSQL & "AND FC親企業CD=" & aglngFCKigyoCd & " "
			xSQL = xSQL & "AND 行番号=" & cfZeroFmt(Request("hidGyoNo" & i),2)
			objConn.execute(xSQL)

			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
				call cfCloseDatabase
				agstrErrMsg = "データベースエラー(管理者に問い合わせてください)<エラーコード>" & err
				call asErrorHTML
				exit sub
			end if
		else										'新規登録
			'金額が0のものは追加しない
			if ccur(agcurShiharaiKin) = 0 then
				apintCutCnt = apintCutCnt + 1
			else
				xSQL = "INSERT K_FC支払伝票MF ("
				xSQL = xSQL & "企業CD,伝票番号,FC親企業CD,"
				xSQL = xSQL & "行番号,支払方法,"
				xSQL = xSQL & "支払金額,手形番号,手形満期日,"
				xSQL = xSQL & "ﾕｰｻﾞID,更新日付) VALUES ("
				xSQL = xSQL & agintKigyoCd & "," & aglngDenpyouNo & "," & aglngFCKigyoCd & ","
				xSQL = xSQL & cfZeroFmt(Request("hidGyoNo" & i),2)-apintCutCnt & "," & Request("selShiharaiMethod" & i) & ","
				xSQL = xSQL & agcurShiharaiKin & "," & aglngTegataNo & ",'" & agstrTegataMankibi & "','"
				xSQL = xSQL & agstrUserId & "','" & cfSetDatetime() & "')"
				objConn.execute(xSQL)

				if err<>0 then
				'ﾒｯｾｰｼﾞ表示
					objConn.RollbackTrans		'ﾛｰﾙﾊﾞｯｸ
					call cfCloseDatabase
					agstrErrMsg = "データベースエラー(管理者に問い合わせてください)<エラーコード>" & err
					call asErrorHTML
					exit sub
				end if
			end if
		end if
	Next

	'終了処理
	objConn.CommitTrans				'ｺﾐｯﾄ
	call cfCloseDatabase
	call KekkaHtml
	
end sub
%>

<%
Sub KekkaHtml()
'************************************************************************
'*  関数名　　: Sub KekkaHtml() 
'*  版数　　　: 001
'*  機能概要　: 更新済みHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
	<form action="default.asp" method="post" name="frmKoushin" target="ReloadWin">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr>
	<td align="center"><font color="red" size="3">正常に更新が終了しました</font><br><br>
	<input type="button" value="新規登録" id="button1" name="button1" style="width:70px" onclick="window.close();opener.parent.close();asOpenWin();">&nbsp;
	<input type="button" value="閉じる" id="button2" name="button2" style="width:70px" onclick="window.close();opener.parent.close();">
	<input type="hidden" name="hidPhase" value="1">
	</td></tr>
	</form>
	</table>
<%
end sub
%>

<%
Sub asErrShime(apStrShimebi)
'************************************************************************
'*  関数名　　: Sub asErrShime() 
'*  版数　　　: 001
'*  機能概要　: 更新済みHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
dim xErrMsg

if right(apstrData,2)=99 then
	xErrMsg = left(apstrData,8) & "末日"
else
	xErrMsg = apstrData
end if
%>
	<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr>
	<td align="center"><font color="red" size="3"><%=xErrMsg%>より新しい支払日を入力してください<br><br>
	<input type="button" value="閉じる" id="button2" name="button2" style="width:70px" onclick="window.close();">
	</td></tr>
	</table>
	</body>
<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errMsg=<% = agstrErrMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
