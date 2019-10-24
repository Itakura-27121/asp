<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/12/15 Ver 001 版数を001とする  by 志藤
'*          　　　: 2005/02/18 Ver 002 全面ソース見直し  by 山村
'*          　　　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<SCRIPT Language="JavaScript">
<!--
	history.forward();	//ブラウザの戻るボタンを無効化
//-->
</SCRIPT>
</head>

<%
	Dim apstrShiiresakiTbl()	'仕入先格納配列
	Dim aplngShiiresakiCnt		'仕入先データ数
	Dim aplngRecNum				'先頭データナンバー
	Dim apstrResult				'検索結果
'	Dim aplngShiireCd_top		'現ページ先頭仕入先CD
'	Dim aplngShiireCd_bottom	'現ページ最終仕入先CD
	Dim aplngKigyoCd			'企業CD
	Dim aplngUserCd				'ユーザID
	Dim apstrShiireCdFrom
	Dim apstrShiireCdTo
	Dim apstrShiireKana
	Dim apintSentaku
    Dim apstrSiiresakiCD        'M_企業仕入先に存在する仕入先CD
    
    Const P_CON_MKIGYOSIIRESAKI_NOT_EXIST = 0           '企業仕入先設定存在ﾌﾗｸﾞ：存在しない
	Const P_CON_MKIGYOSIIRESAKI_EXIST     = 1           '企業仕入先設定存在ﾌﾗｸﾞ：存在する
    Const P_CON_MKIGYOSIIRESAKI_EXIST_FLG = 3           '企業仕入先設定存在ﾌﾗｸﾞ
    Const P_CON_SIIRESAKI_CD              = 0           '仕入先CD
    Const P_CON_RESULT_CODE_MKIGYOSIIRESAKI_EXIST = 4   'M_企業仕入先に存在する

	'メイン
	call asMain
	
Sub asMain()

Dim apstrPhase

	'セッションチェック
	if not cfSessionChk then exit sub
	
	apstrShiireCdFrom = Request("hidShiireCdFrom")
	apstrShiireCdTo = Request("hidShiireCdTo")
	apstrShiireKana = Request("hidShiireKana")
	apstrPhase = Request("hidPhase")					'フェイズ設定
	aplngKigyoCd = Request("hidKigyoCd")				'企業CD
	aplngUserCd = Session("LogonID")					'ユーザID
	apintSentaku = Request("hidSentakuChk")				'選択分/未選択分/全部
	
	select Case apstrPhase
	Case 0
	'仕入先表示
		call asMeisaiHTML
	Case 1
	'更新終了
		if (asKoushin) then
			call asDispHtml(1)
		end if
'		call asKoushinEndHTML
	Case 2
	'更新して次のページを表示
		if (asKoushin) then
			call asMeisaiHTML
		end if
'		call asKoushinMeisaiHTML
	End select
End sub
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
'*  更新履歴　: 2000/12/15 Ver 001 版数を001とする  by 志藤
'*          　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
Dim xWhere

	aplngRecNum = Request("hidRecNum")
	
	'SQL文作成
	xStr = " SELECT M_仕入先.仕入先CD,M_仕入先.仕入先略称"
	xStr = xStr & ",CASE WHEN TBL_選択.企業CD Is Null THEN '' ELSE 'CHECKED' END"
    xStr = xStr & ",CASE WHEN M_企業仕入先.仕入先CD IS NULL THEN 0 ELSE 1 END AS 企業仕入先設定存在ﾌﾗｸﾞ"
	xStr = xStr & " FROM M_仕入先 WITH(NOLOCK) "
	xStr = xStr & " LEFT JOIN (SELECT * FROM M_企業選択 WITH(NOLOCK) WHERE 企業CD=" & aplngKigyoCd & ") TBL_選択"
	xStr = xStr & "   ON M_仕入先.仕入先CD=TBL_選択.仕入先CD"
    xStr = xStr & " LEFT JOIN M_企業仕入先 WITH(NOLOCK)"
	xStr = xStr & "   ON M_企業仕入先.仕入先CD = M_仕入先.仕入先CD"
    xStr = xStr & "   AND M_企業仕入先.企業CD = TBL_選択.企業CD"

	'WHERE
	xWhere = " WHERE M_仕入先.仕入先CD >= " & apstrShiireCdFrom 
	xWhere = xWhere & " AND M_仕入先.仕入先CD <= " & apstrShiireCdTo
	if apstrShiireKana <> "" then
	'略称絞込み有り
		xWhere = xWhere & " AND M_仕入先.仕入先略称 like '%" & apstrShiireKana & "%' "
	end if
	if apintSentaku <> "0" then
	'略称絞込み有り
		if apintSentaku="1" then
			xWhere = xWhere & " AND Not TBL_選択.企業CD is Null"
		else
			xWhere = xWhere & " AND TBL_選択.企業CD is Null"
		end if
	end if
	xStr = xStr & xWhere
	xStr = xStr & " ORDER BY M_仕入先.仕入先CD" 
	'仕入先データ取得
	apstrResult = cfMkSearchTbl(xStr,Request("hidPageHoukou"),15,aplngRecNum,aplngShiiresakiCnt,apstrShiiresakiTbl,true)
	
	select case apstrResult
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し
		call asDispHtml(2)
	case SQL_NG
		'エラー
		call asDispHtml(99)
	case else
		'仕入先表示
		call asMeisaiMakeHTML()
	end select
End sub
%>

<%
Sub asMeisaiMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/15 Ver 001 版数を001とする  by 志藤
'*          　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
Dim btnNext
Dim btnBack
Dim xIdx
Dim apstrKigyoNm
Dim xDisabled
Dim xName

	'企業略称取得
	xStr = "SELECT 企業略称 FROM M_企業 WHERE 企業CD = " & aplngKigyoCd 
	if cfGetSearchData(xStr,apstrKigyoNm,true) <> SQL_SUCCESS then
		call asDispHtml(3)
		exit sub
	end if

%>	
<body>

	<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidSentakuChk" value=<% = apintSentaku %>>
		<input type="hidden" name="hidKigyoCd" value=<% = aplngKigyoCd %>>
		<input type="hidden" name="hidShiiresakiCnt" value=<% = aplngShiiresakiCnt - 1 %>>
		<input type="hidden" name="hidDataCnt" value=<% = ubound(apstrShiiresakiTbl,2) %>>
		<input type="hidden" name="hidRecNum" value="<% = aplngRecNum %>">
		<input type="hidden" name="hidShiireCdFrom" value="<% = apstrShiireCdFrom %>"> 
		<input type="hidden" name="hidShiireCdTo" value="<% = apstrShiireCdTo %>">  
		<input type="hidden" name="hidShiireKana" value="<% = apstrShiireKana %>">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%" align="center">
	<tr align="center">
		<td NOWRAP align="center" valign="top">
	<!-- 企業略称表示 -->
		<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr height="22px">
			<td width="80px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">企業コード</font></td>
			<td width="270px" bgcolor=<% = MASTER_TABLE_FIELD %>><% = aplngKigyoCd %></td></tr>
		<tr height="22px">
			<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">企業略称</font></td>
			<td bgcolor=<% = MASTER_TABLE_FIELD %>><% = apstrKigyoNm %></td></tr>
		</table>
<%
	select case apstrResult
	case BUTTON_NONE
		btnBack="disabled"
		btnNext="disabled"
	case BUTTON_NEXT
		btnBack="disabled"
		btnNext=""
	case BUTTON_BACK
		btnBack=""
		btnNext="disabled"
	case BUTTON_BOTH
		btnBack=""
		btnNext=""
	end select
%>
		<input type="hidden" name="hidPageHoukou">
		<table align="center" border="0" cellPadding="0" cellSpacing="0">
		<tr height="23px">
			<td width="85px">
				<input type="button" value="更新して前へ" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.hidPageHoukou.value=2;frmKoushin.submit();" id="button1" name="button1" <%=btnBack%>></td>
			<td width="85px">
				<input type="button" value="前のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.hidPageHoukou.value=2;frmKoushin.submit();" id="button1" name="button1" <%=btnBack%>></td>
			<td width="85px">
				<input type="button" value="次のデータ" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=0;frmKoushin.hidPageHoukou.value=1;frmKoushin.submit();" id="button1" name="button1" <%=btnNext%>></td>
			<td width="85px">
				<input type="button" value="更新して次へ" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=2;frmKoushin.hidPageHoukou.value=1;frmKoushin.submit();" id="button1" name="button1" <%=btnNext%>></td></tr>
		<tr height="23px">
			<td width="85px">
				<input type="button" value="更新" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=1;frmKoushin.submit();" id="button1" name="button1"></td>
			<td width="85px">
				<input type="reset" value="入力リセット" style="HEIGHT: 23px; WIDTH: 85px" id="reset1" name="reset1"></td>
			<td width="85px">
				<input type="button" value="全選択" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="zensentaku();" id="button2" name="button2"></td>
			<td width="85px">
				<input type="button" value="選択解除" style="HEIGHT: 23px; WIDTH: 85px" 
				onclick="zensentaku_off();" id="button2" name="button2"></td></tr>
		</table>
		
		<!-- 仕入先テーブル表示 -->
		<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr height="24px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<td width="80px" align="center"><font color="white">仕入先コード</font></td>
			<td width="220px" align="right"><font color="white">仕入先略称　　　　(<%=aplngShiiresakiCnt%>件)</font></td>
			<td width="40px" align="center"><font color="white">選択</font></td></tr>
<%
	for xIdx=0 to ubound(apstrShiiresakiTbl,2)
        If apstrShiiresakiTbl(P_CON_MKIGYOSIIRESAKI_EXIST_FLG,xIdx) = P_CON_MKIGYOSIIRESAKI_EXIST Then
            xDisabled = "disabled"
            xName     = ""
        Else
            xDisabled = ""
            xName     = "chkSentaku"
        End If
%>
		<tr height="24px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<td align="right"><% = apstrShiiresakiTbl(0,xIdx) %>
				<input type="hidden" name="hidShiireCd" value="<% = apstrShiiresakiTbl(0,xIdx) %>"></td>
			<td align="left"><% = apstrShiiresakiTbl(1,xIdx) %></td>
			<td  align="center">
				<INPUT type="checkbox" name="<%cwStr(xName)%>" <%cwStr(xDisabled)%> value="<% = apstrShiiresakiTbl(0,xIdx) %>" <% = apstrShiiresakiTbl(2,xIdx) %>></td></tr>
                <input type="hidden" name="hidCheckFlg" value=<%cwStr(apstrShiiresakiTbl(P_CON_MKIGYOSIIRESAKI_EXIST_FLG,xIdx))%>>
                <%If apstrShiiresakiTbl(P_CON_MKIGYOSIIRESAKI_EXIST_FLG,xIdx) = P_CON_MKIGYOSIIRESAKI_EXIST Then%>
                    <input type="hidden" name="chkSentaku" value="<%cwStr(apstrShiiresakiTbl(P_CON_SIIRESAKI_CD,xIdx))%>">
                <%End If%>
<%
	next
%>
		</table>
	</form></td></tr></table>
	
<script Language="JavaScript">
<!--
//全選択
function zensentaku()
{
<%	if ubound(apstrShiiresakiTbl,2)=0 then	%>
		frmKoushin.chkSentaku.checked=true;
<%	else	%>
	var jIdx;
	for (jIdx=0; jIdx< frmKoushin.chkSentaku.length;jIdx++){
		frmKoushin.chkSentaku[jIdx].checked=true;
	}
<%	end if	%>
}
//全選択解除
function zensentaku_off()
{
    <%	if ubound(apstrShiiresakiTbl,2)=0 then	%>
            frmKoushin.chkSentaku.checked=false;
    <%	else	%>
        var jIdx;
    for (jIdx=0; jIdx< frmKoushin.chkSentaku.length;jIdx++){
        if(frmKoushin.hidCheckFlg[jIdx].value == <%cwStr(P_CON_MKIGYOSIIRESAKI_EXIST)%>){
            frmKoushin.chkSentaku[jIdx].checked=true;
        }else{
	        frmKoushin.chkSentaku[jIdx].checked=false;
        }
    }
<%	end if	%>
}
//-->
</script>
	</body>
	</html>
	<%
End sub
%>

<%
function asKoushin()
'************************************************************************
'*  関数名　　: Sub asKoushinMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/20 Ver 001 版数を001とする  by 志藤
'*  　　　　　: 2001/04/20 Ver 002 更新後、ﾛｸﾞをはくように変更  by 林田
'*  　　　　　: 2005/02/18 Ver 003 完全見直し by 山村
'*      　　　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
dim apstrTemp
dim apstrChkNm
dim xIdx
dim aplngRecCnt		'更新件数
dim xlngDataCnt
dim xResult
dim xDataTbl()
const X_CON_SIIRESAKI_CD = 0    '仕入先CD

	on error resume next
	
	asKoushin=false
    apstrSiiresakiCD = ""
	
	'企業マスタ内データ存在チェック
	xStr = "select 企業略称 from M_企業 where 企業CD = " & aplngKigyoCd 
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		call asDispHtml(3)
		exit function
	end if
	
    'チェックボックスOFFの仕入先CDがM_企業仕入先に存在するかチェック
    xStr = ""
    xStr = xStr & " SELECT 仕入先CD"
    xStr = xStr & " FROM M_企業仕入先"
    xStr = xStr & " WHERE 企業CD = " & aplngKigyoCd
    If Request("chkSentaku") <> "" Then
        xStr = xStr & " AND 仕入先CD NOT IN (" & Request("chkSentaku") & ")"
    End If
    xStr = xStr & " AND 仕入先CD IN (" & Request("hidShiireCd") & ")"
    xResult = cfMkArraySearchData(xStr,xlngDataCnt,xDataTbl,true)
    Select Case xResult
    Case SQL_SUCCESS
        'メッセージに表示する仕入先CDをセット        
        For xIdx = 0 To xlngDataCnt - 1
            If xIdx <> 0 Then
                apstrSiiresakiCD = apstrSiiresakiCD & ","
            End If
            apstrSiiresakiCD = apstrSiiresakiCD & xDataTbl(X_CON_SIIRESAKI_CD,xIdx)
        Next
    Case SQL_NG
        Call csInsLog(0,xStr,xlngDataCnt,ERR.NUMBER,ERR.DESCRIPTION,True)
		Call asDispHtml(99)
		Exit Function
    End Select

	if cfConnectDatabase = false then	'DB接続
		call asDispHtml(99)
		exit function
	end if

	objConn.BeginTrans
	
	'企業選択マスタのデータ削除
	xStr = "DELETE FROM M_企業選択 WHERE 企業CD = " & aplngKigyoCd 
	xStr = xStr & " AND 仕入先CD IN (" & Request("hidShiireCd") & ")"
    If apstrSiiresakiCD <> "" Then
        xStr = xStr & " AND 仕入先CD NOT IN (" & apstrSiiresakiCD & ")"
    End If

	'************* 変更 -S- Hayashida **************
	objConn.execute xStr,aplngRecCnt

		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			objConn.RollbackTrans
			call asDispHtml(99)
			exit function
		End If

	'************* 変更 -E- Hayashida **************

    apstrChkNm=Split(Request("chkSentaku"),",")
	'企業選択マスタにデータ登録
	for xIdx=0 to Ubound(apstrChkNm)
		'仕入先マスタのデータ存在確認
		xStr = "SELECT 仕入先CD FROM M_仕入先 WHERE 仕入先CD = " & apstrChkNm(xIdx)
		if cfGetSearchData(xStr,apstrTemp,false) = SQL_SUCCESS then
			'登録
			xStr = "INSERT INTO M_企業選択(企業CD,仕入先CD,更新日付,ﾕｰｻﾞID)"
			xStr = xStr & " VALUES("
			xStr = xStr & aplngKigyoCd & "," & apstrChkNm(xIdx) & ",'" & cfSetDatetime & "','" & aplngUserCd & "')"

		'************* 変更 -S- Hayashida **************
			objConn.execute xStr

			If ERR.NUMBER = 0 Then
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Else
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				objConn.RollbackTrans
				call asDispHtml(99)
				exit function
			End If

		'************* 変更 -E- Hayashida **************

		end if
	next
	
	objConn.CommitTrans

	call cfCloseDatabase
	
    If apstrSiiresakiCD <> "" Then
		Call asDispHtml(P_CON_RESULT_CODE_MKIGYOSIIRESAKI_EXIST)
		Exit Function
    End If
    	
	asKoushin=true
	
End function
%>

<% 
Sub asDispHtml(pPhase)
'************************************************************************
'*  関数名　　: asDispHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/18 Ver 001 版数を001とする  by 山村
'*        　　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
Dim xMsg

	select case pPhase
	case 1
		xMsg = "更新が終了しました"
	case 2
		xMsg = "検索データがありませんでした"
	case 3
		xMsg = "企業コード『" & aplngKigyoCd & "』が削除されています"
	case P_CON_RESULT_CODE_MKIGYOSIIRESAKI_EXIST
        xMsg = "以下の仕入先と企業仕入先マスタ設定が存在するため、選択を取り消すことができません。<br>企業仕入先マスタ設定を削除してから、選択の取り消しを行ってください。<br><br>仕入先コード[" & apstrSiiresakiCD & "]"
	case else
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
%>
<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<font color="red"><b><%=xMsg%></b></font>
		<input type="hidden" name="hidErr" value="<%=err.Description%>"></td></tr>
	</table>

</body>
</html>
<%	
end Sub
%>