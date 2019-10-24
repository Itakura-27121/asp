<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2007/12/03 Rev 7.12.3 新規作成 by 安倍
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=GE_STYLESHEET%>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//-->
</script>
</head>

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴      : 2007/12/03 Rev 7.12.3 新規作成 by 安倍
'************************************************************************
	Dim agvalJininTbl()		'データ保存配列(E_曜日別時間別人員F)
	Dim agvalJininCnt		'E_曜日別時間別人員F抽出レコード件数

	Dim agPhase				'フェイズフラグ
	Dim aglngKigyoCd		'企業CD

	'メイン処理
	call asMain

sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	call cfChgNumToStr
	call cfChgStrToNum
	call cfFormatNumber

	aglngKigyoCd = Session("wk_ComCD")	'企業CDの保存
	agPhase = Request("hidPhase")		'処理モードの保存(1:検索,2:再計算,3:更新)

	select case agPhase
		case "1","2"	'1:検索,2:再計算
			' E_曜日別時間別人員Fからデータ取得
			select case afDataGet
				case SQL_SUCCESS
					call asHTML
					call asEditJAVA
				case SQL_DATA_NONE
					Call asDisplayMsg(1)
				case SQL_NG
					Call asDisplayMsg(99)
			end select
		case "3"		'3:更新
			if afDataTouroku = true then
				call asDisplayMsg(2)
			end if
	end select
End sub
%>
<%
Function afDataGet()
'************************************************************************
'*  関数名　　: afDataGet() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: 2007/12/03 Rev 7.12.3 新規作成 by 安倍
'************************************************************************
	Dim sResult

	'SQL文作成
	xStr = " select M_店舗.企業CD, M_店舗.店舗CD, M_店舗.店舗名称 "
	xStr = xStr & " 	, M_部署.部署CD, M_部署.部署名称 "
	xStr = xStr & " 	, isnull(case when E_曜日別時間別人員F.曜日 = 1 then 8 else E_曜日別時間別人員F.曜日 end, 0) "
''	xStr = xStr & " 	, isnull(E_曜日別時間別人員F.曜日, 0) "
	xStr = xStr & " 	, isnull(sum(E_曜日別時間別人員F.必要人数), 0) "
	xStr = xStr & " from M_店舗 "
	xStr = xStr & " left join M_部署 on "
	xStr = xStr & " 	M_店舗.企業CD = M_部署.企業CD "
	xStr = xStr & " left join ( "
	xStr = xStr & " 	select 企業CD, 店舗CD, 部署CD, 曜日, sum(必要人数) as 必要人数 from E_曜日別時間別人員F "
	xStr = xStr & " 	where 企業CD = " & aglngKigyoCd & " and 時間 = 99 and 分 = 99 "
	If Trim(CStr(Request("selTenpo"))) <> "0" Then
		xStr = xStr & " and 店舗CD =" & Request("selTenpo")
	End If
	If Trim(CStr(Request("selBusyo"))) <> "0" Then
		xStr = xStr & " and 部署CD =" & Request("selBusyo")
	End If
	xStr = xStr & " group by 企業CD, 店舗CD, 部署CD, 曜日 "
	xStr = xStr & " ) as E_曜日別時間別人員F on "
	xStr = xStr & " 	M_店舗.企業CD = E_曜日別時間別人員F.企業CD and M_店舗.店舗CD = E_曜日別時間別人員F.店舗CD "
	xStr = xStr & " 	and M_部署.企業CD = E_曜日別時間別人員F.企業CD and M_部署.部署CD = E_曜日別時間別人員F.部署CD "
	xStr = xStr & " where M_店舗.企業CD = " & aglngKigyoCd
	If Trim(CStr(Request("selTenpo"))) <> "0" Then
		xStr = xStr & " and M_店舗.店舗CD =" & Request("selTenpo")
	End If
	If Trim(CStr(Request("selBusyo"))) <> "0" Then
		xStr = xStr & " and M_部署.部署CD =" & Request("selBusyo")
	End If
	xStr = xStr & " and M_店舗.店舗区分 = 0 "
	xStr = xStr & " group by M_店舗.企業CD, M_店舗.店舗CD, M_店舗.店舗名称 "
	xStr = xStr & " 	, M_部署.部署CD, M_部署.部署名称 "
	xStr = xStr & " 	, E_曜日別時間別人員F.曜日 "
	xStr = xStr & " order by M_店舗.企業CD, M_店舗.店舗CD, M_部署.部署CD " '', E_曜日別時間別人員F.曜日 "
	xStr = xStr & ", case when E_曜日別時間別人員F.曜日 = 1 then 8 else E_曜日別時間別人員F.曜日 end "

''	xStr = "select E_曜日別時間別人員F.企業CD, E_曜日別時間別人員F.店舗CD, M_店舗.店舗名称 "
''	xStr = xStr & " , E_曜日別時間別人員F.部署CD, M_部署.部署名称, E_曜日別時間別人員F.曜日, sum(必要人数) as 必要人数 "
''	xStr = xStr & " from E_曜日別時間別人員F left join M_店舗 on "
''	xStr = xStr & " E_曜日別時間別人員F.企業CD = M_店舗.企業CD and E_曜日別時間別人員F.店舗CD = M_店舗.店舗CD "
''	xStr = xStr & " left join M_部署 on "
''	xStr = xStr & " E_曜日別時間別人員F.企業CD = M_部署.企業CD and E_曜日別時間別人員F.部署CD = M_部署.部署CD "
''	xStr = xStr & " where E_曜日別時間別人員F.企業CD =" & aglngKigyoCd
''	If Trim(CStr(Request("selTenpo"))) <> "0" Then
''		xStr = xStr & " and E_曜日別時間別人員F.店舗CD =" & Request("selTenpo")
''	End If
''	If Trim(CStr(Request("selBusyo"))) <> "0" Then
''		xStr = xStr & " and E_曜日別時間別人員F.部署CD =" & Request("selBusyo")
''	End If
''	xStr = xStr & " and E_曜日別時間別人員F.時間 = 99 and E_曜日別時間別人員F.分 = 99 "
''	xStr = xStr & " group by E_曜日別時間別人員F.企業CD, E_曜日別時間別人員F.店舗CD, M_店舗.店舗名称 "
''	xStr = xStr & " , E_曜日別時間別人員F.部署CD, M_部署.部署名称, E_曜日別時間別人員F.曜日 "
''	xStr = xStr & " order by E_曜日別時間別人員F.企業CD, E_曜日別時間別人員F.店舗CD, M_店舗.店舗名称 "
''	xStr = xStr & " , E_曜日別時間別人員F.部署CD, M_部署.部署名称, E_曜日別時間別人員F.曜日 "

	'データ取得
	sResult = cfMkArraySearchData(xStr,agvalJininCnt,agvalJininTbl,true)
	select case sResult
		case SQL_SUCCESS
		case SQL_DATA_NONE
		case Else
			Call csOutputLogtxt(Err.Number, "afDataGet(meisai.asp):" & Err.Description & ":" & xStr, "Error", "gef170")
	end select	
	afDataGet = sResult
end Function
%>

<%
Sub asHTML()
'************************************************************************
'*  関数名　　: Sub asHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/03 Rev 7.12.3 新規作成 by 安倍
'************************************************************************
Dim apintCnt
Dim apintRow
Dim apintIdx
Dim apValue
Dim apYoubiIdx

'HTML作成
%>
<body onload="parent.fraCommand.agOnMode()">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai">
<%		If Session("ComType") <> 4 Then %>
			<table width="750px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0"
<%		Else %>
			<table width="570px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0"
<%		End If %>
				bordercolor="<% = GE_TABLE_BORDERCOLOR %>"
				bordercolordark="<% = GE_TABLE_BORDERCOLORDARK %>"
				bordercolorlight="<% = GE_TABLE_BORDERCOLORLIGHT %>">
			<tr>
<%		If Session("ComType") <> 4 Then %>
				<td nowrap width="180px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">店舗名</font></td>
<%		End If %>
				<td nowrap width="120px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">部署名</font></td>
				<td width="60px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">月</font></td>
				<td width="60px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">火</font></td>
				<td width="60px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">水</font></td>
				<td width="60px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">木</font></td>
				<td width="60px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">金</font></td>
				<td width="60px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">土</font></td>
				<td width="60px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">日</font></td>
			</tr>
<%		' 店舗/部署単位のループ %>
<%		For apintCnt = 0 to agvalJininCnt - 1%>
			<tr>
<%		If Session("ComType") <> 4 Then %>
				<td width="180px" height="26px" align="left" bgcolor="<%=GE_TABLE_FIELD %>"><%=agvalJininTbl(2,apintCnt)%>
					<input type="hidden" name="hidTenpoCd" value="<%=agvalJininTbl(1, apintCnt)%>">
				</td>
<%		Else	%>
<%					' 店舗ログイン時 %>
					<input type="hidden" name="hidTenpoCd" value="<%=agvalJininTbl(1, apintCnt)%>">
<%		End If %>
				<td width="120px" height="26px" align="left" bgcolor="<%=GE_TABLE_FIELD %>"><%=agvalJininTbl(4,apintCnt)%>
					<input type="hidden" name="hidBusyoCd" value="<%=agvalJininTbl(3, apintCnt)%>">
				</td>
<%			apintRow = 0 %>
<%			For apintIdx = 2 To 8 %>
<%				If CLng(agvalJininTbl(5, (apintCnt * 1) + apintRow)) <> apintIdx Then %>
<%						apValue = 0 %>
<%				Else %>
<%						apValue = agvalJininTbl(6, (apintCnt * 1) + apintRow) %>
<%						apintRow = apintRow + 1 %>
<%				End If %>

				<td nowrap width="60px" height="26px" align="center" bgcolor="<%=GE_TABLE_FIELD %>">
					<input type="text" style="width:100%; text-align:right"
						align="center" maxlength="3" name="txtNinzu"
						value="<%=apValue%>" onFocusOut="afFormatNinzu(this);"></td>
<%			Next %>
<%			If CLng(apintRow) > 0 Then %>
<%				apintCnt = (apintCnt * 1) + (apintRow - 1) %>
<%			End If %>
			</tr>
<%		Next %>
			</table>
			<!--登録パターン-->
			<input type="hidden" name="hidPatern" value="<%=Request("hidPatern")  %>">
			<!--処理モード-->
			<input type="hidden" name="hidPhase" value="3">
		</form>
	</table>
</body>
</html>

<%
End sub
%>

<%
Sub asEditJAVA()
'************************************************************************
'*  関数名　　: asEditJAVA() 
'*  版数　　　: 001
'*  機能概要　: JAVA文作成
'*  引数　　　: 無し
'*  戻り値　　: true,false
'*  備考　　　:
'*  更新履歴　: 2007/12/04 Rev 7.12.3 新規作成 by 安倍
'************************************************************************

%>
<script Language="JavaScript">
<!--
//必要人数ロストフォーカス時編集処理
function afFormatNinzu(apObject){
	var apNinzu;

	//未入力時 デフォルト値(0)を表示
	if (apObject.value == ''){
		apObject.value = '0';
		return true
	}

	//全角数値を半角数値に変換
	if (csFuncToHankaku(apObject)==false){
		return false;
	}

	//数値チェック
	apNinzu = cfChgStrToNum(apObject.value);
	if (apNinzu == null){
		alert("正しい数値を入力して下さい");
		apObject.focus();
		return false;
	}
	apObject.value = apNinzu;

	//桁数チェック		
	if (csFuncIsNumeric2(apObject, 3, 0)==false){
		return false;
	}
	
	//マイナスチェック
	if (apObject.value < 0) {
		alert("０以上を入力して下さい");
		apObject.focus();
		return false;
	}

	//必要人数の編集
	cfFormatNumber(apObject,3, 0, 1, false);
}

function afChkAll(){
	var xIdx
	
//	for (xIdx = 0; xIdx<=<%= cint(request("hidRecCnt")) - 1 %>; xIdx++){
//		if (afChkNinzu(xIdx) == false){ 
//			return false
//		}
//	}

	if (confirm("更新してもよろしいですか？")) {
		frmMeisai.submit();		
	}

}
<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>

//-->
</script>
<%
End Sub
%>

<%
function afDataTouroku()
'************************************************************************
'*  関数名　　: afDataTouroku() 
'*  版数　　　: 001
'*  機能概要　: 登録処理
'*  引数　　　: 無し
'*  戻り値　　: true:正常 ,false:異常
'*  備考　　　:
'*  更新履歴　: 2007/12/04 Rev 7.12.4 新規作成 by 安倍
'************************************************************************
	Dim apintRecCont
	Dim xIdx
	Dim xJdx
	Dim xErrNumber
	Dim xErrDescription
	Dim xTenpoArray
	Dim xBusyoArray
	Dim xNinzuArray
	Dim xNowTime

	afDataTouroku = false

	' 現在時刻を取得
	xNowTime = cfSetDateTime()

	' 店舗CD,部署CD,必要人数をそれぞれ配列に落とし込む
	xTenpoArray = split(Request("hidTenpoCd"), ",")
	xBusyoArray = split(Request("hidBusyoCd"), ",")
	xNinzuArray = split(Request("txtNinzu"), "," )

On Error Resume Next
	'データベース接続
	Call cfConnectDatabase
	objConn.BeginTrans

	For xIdx = 0 To UBound(xTenpoArray)
		' 店舗/部署ごとにデータを削除
		xStr = "delete from E_曜日別時間別人員F "
		xStr = xStr & " where 企業CD = " & aglngKigyoCd
		xStr = xStr & " and 店舗CD = " & xTenpoArray(xIdx)
		xStr = xStr & " and 部署CD = " & xBusyoArray(xIdx)

		objConn.Execute xStr,apintRecCont
		xErrNumber = Err.Number
		xErrDescription = Err.Description
		If xErrNumber <> 0 Then
			Call csOutputLogtxt(xErrNumber, "afDataTouroku(meisai.asp):" & xErrDescription & ":" & xStr, "Error", "gef170")
			Call csInsLog(1, xStr, 0, xErrNumber, xErrDescription, false)
			objConn.RollbackTrans	
			Call asDisplayMsg(99)
			Exit Function
		Else
			Call csInsLog(1, xStr, apintRecCont, xErrNumber, xErrDescription, false)
		End If

		' 曜日ごとに登録実施
		For xJdx = 1 To 7
			xStr = "insert into E_曜日別時間別人員F ( "
			xStr = xStr & " 企業CD, 店舗CD, 部署CD, 曜日, 時間, 分, 必要人数, 平均売上金額, ﾕｰｻﾞID, 更新日付 "
			xStr = xStr & " ) values ( "
			xStr = xStr & aglngKigyoCd & ", " & xTenpoArray(xIdx) & ", " & xBusyoArray(xIdx) & ", " '' & xJdx
			If xJdx = 7 Then
				'日曜日はDB登録上「1」
				xStr = xStr & "1"
			Else
				xStr = xStr & CInt(xJdx) + 1
			End If
			xStr = xStr & ", 99, 99, " & xNinzuArray((xIdx * 7) + (xJdx - 1)) & ", 0 "
			xStr = xStr & ", '" & Session("LogonId") & "', '" & xNowTime & "' "
			xStr = xStr & ") "

			objConn.Execute xStr,apintRecCont
			xErrNumber = Err.Number
			xErrDescription = Err.Description
			If xErrNumber <> 0 Then
				Call csOutputLogtxt(xErrNumber, "afDataTouroku(meisai.asp):" & xErrDescription & ":" & xStr, "Error", "gef170")
				Call csInsLog(1, xStr, 0, xErrNumber, xErrDescription, false)
				objConn.RollbackTrans	
				Call asDisplayMsg(99)
				Exit Function
			Else
				Call csInsLog(1, xStr, apintRecCont, xErrNumber, xErrDescription, false)
			End If
		Next
	Next

	objConn.CommitTrans
	'データベース接続解除
	call cfCloseDatabase
	afDataTouroku = true
	
end Function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/04 rev 7.12.4 新規作成  by 安倍
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "更新が終了しました"
	case 3
		apstrMsg = "再計算が終了しました<br>変更がある場合は検索してデータを修正してください"
	case 4
		apstrMsg = "勤怠基本マスタが登録されていません"
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = GE_STYLESHEET %>">
	</head>
	<body onload="frmCommand.submit() ">
		<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
			<input type="hidden" name="hidCommandPhase" value="0"></form>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>
