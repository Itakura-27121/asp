<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%= GD_StyleSheet %>">
</head>


<%
'************************************************************************
'*  ファイル名　　: pop_sel_meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/01/20 Rev 6.1.20 新規作成 by Abe
'*  更新履歴　　　: 2007/04/27 Rev7.4.26
'*                : Rev 15.7.22 請求改善対応 by 森川
'************************************************************************
Dim	aglngKigyoCd
Dim aglngTenpoCd
Dim aglngUserCd
Dim agintPopPhase
Dim agintPhase
Dim aglngKigyoKbn
Dim aglngSeteiKbn

Dim agstrTblData()		'検索結果データ
Dim aglngRcdNum			'レコードナンバー
Dim aglngTotalData		'検索データ総数
Dim agstrResultFlg      '検索結果フラグ
Dim aglngCnt			'カウンタ
Dim agintHyoujiKensu

	call asMain	'メイン
	
sub asMain()
	
	if not cfSessionChk then exit sub			'セッションチェック
	
	'ﾌｨｰﾙﾄﾞ項目セット
	aglngKigyoCd = Request("hidKigyoCd")	'企業CD
	aglngTenpoCd = Request("hidTenpoCd")	'店舗CD
	aglngUserCd = Session("LogonID")		'ユーザID						
	agintPopPhase = Request("hidPopPhase")	'フェイズ設定				
	agintPhase = Request("hidPhase")		'フェイズ設定				
	agintHyoujiKensu = 15
	
	select case agintPopPhase 
	case 3 '企業
		aglngKigyoKbn=3
	case 4 '仕入先-営業所
		aglngKigyoKbn=2
	end select

	Select Case agintPhase
		Case 0
			Call asGetMeisai
		Case 8
			' 更新処理
			If afKoushin = True Then
				Call asDisplayMsg(6)
			End If
		Case 9
			' 更新処理を行ってページ遷移
			If afKoushin = True Then
				Call asGetMeisai
			End If
	End Select
End sub
%>

<%
sub asGetMeisai
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/01/20 Rev 6.1.20 新規作成 by 安倍
'************************************************************************
	Dim xStr

	on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if

	If CLng(aglngKigyoKbn) = 3 Then
		' 企業からの呼び出しの場合(仕入先を検索)
		xStr = "select M_企業仕入先.仕入先CD, M_企業仕入先.仕入先略称 "
		xStr = xStr & ", case when D_請求集約.集約企業CD is null then ' ' else 'checked' end "
		xStr = xStr & " from M_企業仕入先 left join ( "
		xStr = xStr & " select 集約企業CD from D_請求集約 where 企業CD = " & aglngKigyoCd
		xStr = xStr & " and 店舗CD = " & aglngTenpoCd  & " and 企業区分 = " & aglngKigyoKbn
		xStr = xStr & " ) as D_請求集約 on "
		xStr = xStr & " M_企業仕入先.仕入先CD = D_請求集約.集約企業CD "
'' add-sta 2006/02/02 by Abe
		xStr = xStr & " inner join D_請求 on "
		xStr = xStr & " M_企業仕入先.仕入先CD = D_請求.企業CD and "
		xStr = xStr & " D_請求.企業区分 = 2 and D_請求.上位企業CD = 0 "
'' add-sta 2006/02/02 by Abe
		xStr = xStr & " where M_企業仕入先.企業CD = " & aglngKigyoCd
		xStr = xStr & " order by M_企業仕入先.仕入先CD "
	Else
		' 仕入先からの呼び出しの場合(企業を検索)
		xStr = "select M_企業仕入先.企業CD, M_企業.企業名称 "
		xStr = xStr & ", case when D_請求集約.集約企業CD is null then ' ' else 'checked' end "
		xStr = xStr & " from M_企業仕入先 inner join M_企業 on "
		xStr = xStr & " M_企業仕入先.企業CD = M_企業.企業CD left join ( "
		xStr = xStr & " select 集約企業CD from D_請求集約 where 企業CD = " & aglngKigyoCd 
		xStr = xStr & " and 店舗CD = " & aglngTenpoCd & " and 企業区分 = " & aglngKigyoKbn
		xStr = xStr & " ) as D_請求集約 on "
		xStr = xStr & " M_企業仕入先.企業CD = D_請求集約.集約企業CD "
		xStr = xStr & " where M_企業仕入先.仕入先CD = " & aglngKigyoCd
		xStr = xStr & " order by M_企業仕入先.企業CD "
	End If

	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,true)
	Select case agstrResultFlg
		Case SQL_NG
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf010")
			Call asDisplayMsg(99)
			Exit Sub
		Case SQL_DATA_NONE
			Call asDisplayMsg(1)
			Exit Sub
	End Select

	call asMeisaiHTML

end sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/01/20 Rev 6.1.20 新規作成 by 安倍
'************************************************************************
	Dim	apstrEnable
	Dim	apblnNextBtn
	Dim	apblnBackBtn
	
%>
<body>
<% 'ページ判定処理
	select case agstrResultFlg
		case BUTTON_NONE
			apblnNextBtn="disabled"
			apblnBackBtn="disabled"
			'初回検索時,残りデータ無しの処理
		case BUTTON_BACK
			'最後のページのときの処理
			apblnNextBtn="disabled"
			apblnBackBtn=""
		case BUTTON_BOTH
			'途中のページのときの処理
			apblnNextBtn=""
			apblnBackBtn=""
		case BUTTON_NEXT
			'最初のページのときの処理
			apblnNextBtn=""
			apblnBackBtn="disabled"
	end select %>

	<br>
	<table WIDTH="340px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<form action="pop_sel_meisai.asp" method="post" name="frmKoushin" target="_self">
		<tr height="27px">
			<td NOWRAP align="center" valign="top">
				<input type="button" value="更新して前へ" id="button1" name="button1" <%=apblnBackBtn%> style="HEIGHT: 23px; WIDTH: 85px"
				onclick="frmKoushin.hidPhase.value=9;frmKoushin.hidKensakuHoukou.value=2;frmKoushin.submit();"></td>
			<td NOWRAP align="center" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%> style="HEIGHT: 23px; WIDTH: 85px"
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.hidKensakuHoukou.value=2;frmKoushin.submit();"></td>
			<td NOWRAP align="center" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%> style="HEIGHT: 23px; WIDTH: 85px"
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.hidKensakuHoukou.value=1;frmKoushin.submit();"></td>
			<td NOWRAP align="center" valign="top">
				<input type="button" value="更新して次へ" id="button1" name="button1" <%=apblnNextBtn%> style="HEIGHT: 23px; WIDTH: 85px"
				onclick="frmKoushin.hidPhase.value=9;frmKoushin.hidKensakuHoukou.value=1;frmKoushin.submit();"></td>
		</tr>
	</table>
	<table WIDTH="340px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr height="27px">
			<td NOWRAP align="center" valign="top">
				<input type="button" value="更新" name="button1" id="button1" style="HEIGHT: 23px; WIDTH: 85px"
					onclick="frmKoushin.hidPhase.value=8;frmKoushin.submit();"></td>
			<td NOWRAP align="center" valign="top">
				<input type="button" value="リセット" name="button1" id="button1" style="HEIGHT: 23px; WIDTH: 85px"
				onclick="frmKoushin.reset();"><td NOWRAP align="center" valign="top">
				<input type="button" value="全選択" name="button2" id="button2" style="HEIGHT: 23px; WIDTH: 85px"
				onclick="csZensentaku(true);"></td>
			<td NOWRAP align="center" valign="top">
				<input type="button" value="全解除" name="button2" id="button2" style="HEIGHT: 23px; WIDTH: 85px"
				onclick="csZensentaku(false);"></td>
		</tr>
	</table>

<%	call asFiledHTML %>
		<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="hidTenpoCd" value="<%=aglngTenpoCd%>">
		<input type="hidden" name="hidSeteiKbn" value="<%=aglngSeteiKbn%>">
		<input type="hidden" name="hidPopPhase" value="<%=agintPopPhase%>">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
	</form>
</body>
</html>

<script language="JavaScript">
<!--

function csZensentaku(bMode)
{
<%	if ubound(agstrTblData,2)=0 then	%>
		frmKoushin.chkSyuyaku.checked=bMode;
<%	else	%>
		var jIdx;
		for (jIdx=0; jIdx< frmKoushin.chkSyuyaku.length;jIdx++){
			frmKoushin.chkSyuyaku[jIdx].checked=bMode;
		}
<%	end if	%>
}

//-->
</script>
<%
End sub
%>

<%
sub asFiledHTML()
'************************************************************************
'*  関数名　　: asFiledHTML 
'*  版数　　　: 001
'*  機能概要　: ﾌｨｰﾙﾄﾞ部HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/01/18 Rev 5.1.20 新規作成
'************************************************************************
	'HTML作成
Dim i

%>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
		<tr ALIGN="center" height="15px">
			<td NOWRAP bgcolor="<% = GD_TABLE_TITLE %>">
				<font color="white">件数：</font>
				<font color="white"><strong><% = aglngTotalData %></strong></font>
				<font color="white">
				件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <%= (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ)</font>
			</td>
		</tr>
	</table>

	<table border="1" cellspacing="0" cellpadding="0" align="center" height="25px" width="500px">
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_TITLE %>" width="80px" align="center"><font color="white">コード</font></td>
			<td bgcolor="<%= GD_TABLE_TITLE %>" width="370px" align="center"><font color="white">名称</font></td>
			<td bgcolor="<%= GD_TABLE_TITLE %>" width="50px" align="center"><font color="white">設定</font></td>
		</tr>
<%		For i = 0 To UBound(agstrTblData, 2) %>
		<tr height="27px">
			<td bgcolor="<%= GD_TABLE_FIELD %>" width="80px" align="right"><label><%=agstrTblData(0, i)%></label></td>
				<input type="hidden" name="hidCode" value="<%=agstrTblData(0, i)%>">
			<td bgcolor="<%= GD_TABLE_FIELD %>" width="370px" align="left"><label><%=agstrTblData(1, i)%></label></td>
			<td bgcolor="<%= GD_TABLE_FIELD %>" width="50px" align="center">
				<input type="checkbox" name="chkSyuyaku" value="<%=agstrTblData(0, i)%>" <%=agstrTblData(2, i)%>>
			</td>
		</tr>
<%		Next %>
	</table>
<%
end sub
%>
<%
Function afKoushin()
'************************************************************************
'*  関数名　　: Function afKoushin() 
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/01/20 Rev 5.1.20 新規作成 by Abe
'*            : Rev 15.7.22 請求改善対応
'*            : (triggerで変更内容が正しく取得できるよう、DELETE→INSERTによる更新を廃止) by 森川
'************************************************************************
	Dim xStr
	Dim apintRecCont	'更新レコード件数
	Dim apIdx			
	Dim i
	Dim apCodeArray
	Dim apCheckArray
    Dim xintTmpKigyoKbn    '[D_請求集約]登録用

	afKoushin = False

	on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit Function
	end if

	objConn.BeginTrans
	
	' 対象企業/仕入先を企業集約テーブルから削除
	xStr = "delete from D_請求集約 "
    xStr = xStr & " where 企業区分 = " & aglngKigyoKbn
	xStr = xStr & " and 企業CD = " & aglngKigyoCd
	xStr = xStr & " and 店舗CD = " & aglngTenpoCd
	xStr = xStr & " and 集約企業CD in (" & Request("hidCode") & ")"
    If CStr(Request("chkSyuyaku")) <> "" Then
        xStr = xStr & " and 集約企業CD not in (" & Request("chkSyuyaku") & ")"
    End If

	objConn.Execute xStr, apintRecCont
	If Err.Number = 0 Then
		' 正常
		Call csInsLog(0, xStr, apintRecCont, Err.Number, Err.Description, false)
	Else
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf010")
		Call csInsLog(0, xStr, 0, Err.Number, Err.Description, false)
		Call asDisplayMsg(99)
		objConn.RollbackTrans
		Exit Function
	End If
	
    If CStr(Request("chkSyuyaku")) <> "" Then

	    ' 請求集約テーブルに登録(既に登録されているものを除く)
        'データ取得元の企業区分をセット(企業の場合仕入先、仕入先の場合、企業)
        Select Case aglngKigyoKbn
        Case 2
            xintTmpKigyoKbn = 3
        Case 3
            xintTmpKigyoKbn = 2
        Case Else
            xintTmpKigyoKbn = 0
        End Select


        xStr = "INSERT INTO D_請求集約(企業区分, 企業CD, 店舗CD, 集約企業CD, 更新日付) "
        xStr = xStr & " SELECT "
        xStr = xStr & aglngKigyoKbn
        xStr = xStr & "," & aglngKigyoCd
        xStr = xStr & "," & aglngTenpoCd
        xStr = xStr & ",D_請求.企業CD"
        xStr = xStr & ",'" & cfSetDateTime() & "'"
        xStr = xStr & " FROM D_請求"
        xStr = xStr & " WHERE D_請求.企業区分 = "& xintTmpKigyoKbn
        xStr = xStr & " AND D_請求.企業CD in (" & Request("chkSyuyaku") & ")"
        xStr = xStr & " AND NOT EXISTS ("
        xStr = xStr & "     SELECT * "
        xStr = xStr & "     FROM D_請求集約"
        xStr = xStr & "     WHERE D_請求集約.企業区分 = " & aglngKigyoKbn
        xStr = xStr & "     AND D_請求集約.企業CD = " & aglngKigyoCd
        xStr = xStr & "     AND D_請求集約.店舗CD = " & aglngTenpoCd
        xStr = xStr & "     AND D_請求集約.集約企業CD = D_請求.企業CD"
        xStr = xStr & " )"

        objConn.Execute xStr
	    If Err.Number = 0 Then
		    Call csInsLog(0, xStr, 1, Err.Number, Err.Description, false)
	    Else
		    Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf010")
		    Call csInsLog(0, xStr, 0, Err.Number, Err.Description, false)
		    Call asDisplayMsg(99)
		    objConn.RollbackTrans
		    Exit Function
	    End If
    
    End If

	'ｺﾐｯﾄ
	objConn.CommitTrans
	CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
''	call asDisplayMsg(6)
	
	call cfCloseDatabase
	afKoushin = True
End Function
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
'*  更新履歴　: 2005/01/20 Rev 5.1.20 新規作成 by Abe
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		If CLng(aglngKigyoKbn) = 3 Then
			apstrMsg = "集約対象の仕入先が登録されていません"
		Else
			apstrMsg = "集約対象の企業が登録されていません"
		End If
	case 6
		apstrMsg = "更新が終了しました"
	case 5
		apstrMsg = "登録が終了しました"
	case 7
		apstrMsg = "削除が終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<%= GD_StyleSheet %>">
	</head>
	
	<body>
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

