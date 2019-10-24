<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名    : meisai.asp
'*  機能概要      : 明細画面を表示
'*  備考          :
'*  更新履歴      : 2009/10/27 Ver 001 版数を001とする  by Seike
'*                : 2014/2/17 INSERT文の修正 by 鈴木
'************************************************************************
%>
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
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<SCRIPT Language="JavaScript">
<!--
	history.forward();	//ブラウザの戻るボタンを無効化
//-->
</SCRIPT>
</head>
<%
	'変数宣言
	Dim apstrSiireTbl()			'仕入先格納配列
	Dim aplngSiireCnt			'仕入先データ数
	Dim aplngRecNum				'先頭データナンバー
	Dim apstrResult				'検索結果
	Dim aplngSiireCD			'仕入先CD
	Dim aplngSiireNm			'仕入先略称
	Dim aplngLogonUserCd		'ログオンユーザID
	Dim apstrSiireCdFrom		'検索範囲(仕入先CD範囲 From)
	Dim apstrSiireCdTo			'検索範囲(仕入先CD範囲 To)
	Dim apstrSiireKana			'検索文字(仕入先略称)
	Dim xSQL					'SQL文
	Dim apstrPhase				'フェーズ
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	'現在のフェーズを設定
	apstrPhase = Request("hidPhase")				'フェイズ設定(0:表示,1:更新)
	'選択仕入先情報
	aplngSiireCD = Request("hidSiireCD")			'仕入先CD
	aplngSiireNm = Request("hidSiireNm")			'仕入先略称
	'更新ユーザ情報
	aplngLogonUserCd = Session("LogonID")			'ログオンユーザID
	'仕入先絞込み情報
	apstrSiireCdFrom = Request("hidKigyoCdFrom")	'検索範囲(仕入先CD範囲 From)
	apstrSiireCdTo = Request("hidKigyoCdTo")		'検索範囲(仕入先CD範囲 To)
	apstrSiireKana = Request("hidKigyoKana")		'検索範囲(仕入先略称)

	select Case apstrPhase
	Case 0
	'仕入先表示
		call asMeisaiHTML
	Case 1
	'更新終了
		if (asKoushin) then
			call asDispHtml(1)
		end if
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
'*  更新履歴　: 2009/10/27 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xWhere
	'表示ページ情報(aplngRecNumページから表示)
	aplngRecNum = Request("hidRecNum")
	
	'SQL文作成
	xSQL = " select 仕入先CD ,仕入先略称"
	xSQL = xSQL & " ,case When TBL_関連仕入先.関連仕入先CD is Null then '' else 'Checked' end "
	xSQL = xSQL & " from M_仕入先 (nolock)"
	xSQL = xSQL & " left join (Select 関連仕入先CD from M_仕入先ｸﾞﾙｰﾌﾟ (nolock)"
	xSQL = xSQL & " Where 仕入先CD = " & aplngSiireCD
	xSQL = xSQL & ") as TBL_関連仕入先 ON M_仕入先.仕入先CD = TBL_関連仕入先.関連仕入先CD"
	'WHERE
	xWhere = "			Where 仕入先CD <> " & aplngSiireCD
	xWhere = xWhere & " AND M_仕入先.仕入先CD >= " & apstrSiireCdFrom 
	xWhere = xWhere & " AND M_仕入先.仕入先CD <= " & apstrSiireCdTo
	if apstrSiireKana <> "" then
		'略称絞込み有り
		xWhere = xWhere & " AND M_仕入先.仕入先略称 like '%" & apstrSiireKana & "%' "
	end if
	xSQL = xSQL & xWhere
	xSQL = xSQL & " ORDER BY M_仕入先.仕入先CD" 
	
	'仕入先データ取得
	apstrResult = cfMkArraySearchData(xSQL,aplngSiireCnt,apstrSiireTbl,true)
	select case apstrResult
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し
		call asDispHtml(2)
	case SQL_NG
		'エラー
		Call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gmfg70")		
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
'*  更新履歴　: 2009/10/27 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim btnNext
Dim btnBack
Dim xIdx

DIm P_CON_WIDTH_DISPLAY
	P_CON_WIDTH_DISPLAY = 400
%>	
<body style="text-align:center;">
	<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidSiireCD" value=<% = aplngSiireCD %>>
		<input type="hidden" name="hidSiireNm" value=<% = aplngSiireNm %>>
		<input type="hidden" name="hidKigyosakiCnt" value=<% = aplngSiireCnt - 1 %>>
		<input type="hidden" name="hidDataCnt" value=<% = ubound(apstrSiireTbl,2) %>>
		<input type="hidden" name="hidRecNum" value="<% = aplngRecNum %>">
		<input type="hidden" name="hidKigyoCdFrom" value="<% = apstrSiireCdFrom %>"> 
		<input type="hidden" name="hidKigyoCdTo" value="<% = apstrSiireCdTo %>">  
		<input type="hidden" name="hidKigyoKana" value="<% = apstrSiireKana %>">
		<table align="center" width="<%= (P_CON_WIDTH_DISPLAY - 15)%>px" height="100%" border="0" cellspacing="0" cellpadding="0">
			<%'******** 明細上部 ********%>
			<tr height="80px">
				<td>
					<div id="divTop" style="width:<%= (P_CON_WIDTH_DISPLAY - 30)%>px; height:100%;">
						<table align="left" width="100%"  border="0" cellspacing="0" cellpadding="0">
							<%'明細タイトルヘッダ%>
							<tr>
								<td>
									<table width="100%" cellspacing="1" cellpadding="2" border="1">
										<tr height="20px" bgcolor=<% = MASTER_TABLE_TITLE %>>
											<td nowrap width="25%" align="left"><font color="white">仕入先コード</font></td>
											<td nowrap width="75%" align="left" bgcolor=<% = MASTER_TABLE_FIELD%> colspan="3"><% = aplngSiireCD %></td>
										</tr>
										<tr height="20px" bgcolor=<% = MASTER_TABLE_TITLE %>>
											<td nowrap width="25%" align="left"><font color="white">仕入先略称</font></td>
											<td nowrap width="75%" align="left" bgcolor=<% = MASTER_TABLE_FIELD%> colspan="3"><% = aplngSiireNm %></td>
										</tr>
									</table>
								</td>
							</tr>
							<tr>
								<td>
									<table cellspacing="0" cellpadding="0" border="0" align="center">
										<tr height="20px">
											<td width="85px">
												<input type="button" value="更新" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
													   onclick="frmKoushin.hidPhase.value=1;frmKoushin.submit();" id="button1" name="button1">
											</td>
											<td width="85px">
												<input type="reset" value="入力リセット" style="HEIGHT: 23px; WIDTH: 85px" id="reset1" name="reset1">
											</td>
											<td width="85px">
												<input type="button" value="全選択" style="HEIGHT: 23px; WIDTH: 85px" 
													   onclick="zensentaku();" id="button2" name="button2">
											</td>
											<td width="85px">
												<input type="button" value="選択解除" style="HEIGHT: 23px; WIDTH: 85px" 
													   onclick="zensentaku_off();" id="button2" name="button2">
											</td>
										</tr>
									</table>
								</td>
							</tr>
							<tr>
								<td>
									<table width="100%" cellspacing="1" cellpadding="2" border="1">
										<tr height="20px" bgcolor=<% = MASTER_TABLE_TITLE %>>
											<td nowrap width="25%" align="center"><font color="white">仕入先コード</font></td>
											<td nowrap width="62%" align="right" colspan="2"><font color="white">仕入先略称　　　　　(<%=aplngSiireCnt%>件)</font></td>
											<td nowrap width="13%" align="center"><font color="white">選択</font></td>
										</tr>
									</table>
								</td>
							</tr>
						</table>
					</div>
				</td>
			</tr>
			<%'******** 明細下部 ********%>
			<tr height="*">
				<td>
					<div id="divBottom" style="width:100%; height:100%; overflow-y:auto; overflow-x:hidden;">
						<table width="<%= (P_CON_WIDTH_DISPLAY - 30)%>px" cellspacing="1" cellpadding="2" border="1">
							<%'明細内容%>
							<%for xIdx=0 to ubound(apstrSiireTbl,2)%>
							<tr height="24px" bgcolor=<% = MASTER_TABLE_FIELD %>>
								<td nowrap width="25%" align="right"><% = apstrSiireTbl(0,xIdx) %></td>
								<td nowrap width="62%" align="left" colspan="2"><% = apstrSiireTbl(1,xIdx) %></td>
								<td nowrap width="13%" align="center"><INPUT type="checkbox" name="chkSentaku" value="<%=apstrSiireTbl(0,xidx)%>" <%=apstrSiireTbl(2,xIdx)%>></td>
							</tr>
							<%Next%>
						</table>
					</div>
				</td>
			</tr>
		</table>
	</form>
<script Language="JavaScript">
<!--
//全選択
function zensentaku()
{
<%	if ubound(apstrSiireTbl,2)=0 then	%>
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
<%	if ubound(apstrSiireTbl,2)=0 then	%>
		frmKoushin.chkSentaku.checked=false;
<%	else	%>
	var jIdx;
	for (jIdx=0; jIdx< frmKoushin.chkSentaku.length;jIdx++){
		frmKoushin.chkSentaku[jIdx].checked=false;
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
'*  関数名　　: Sub asKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/10/27 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim apstrChkCD		'チェックされた仕入先の仕入先CDTBL
Dim apstrDeleteCD	'デリート用仕入先CDTBL
Dim xIdx			'Index用変数
Dim aplngRecCnt		'更新件数
Dim TBL_Delete()	'Delete仕入先TBL

	on error resume next

	asKoushin=false

	if cfConnectDatabase = false then	'DB接続
		Call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "接続ｴﾗｰ", "Error","gmfg70")
		call asDispHtml(99)
		exit function
	end if

	objConn.BeginTrans

	if Request("chkSentaku") <> "" then

		'SQL文作成(Delete用) 
		xSQL = " select 仕入先CD ,仕入先略称"
		xSQL = xSQL & " ,case When TBL_関連仕入先.関連仕入先CD is Null then '' else 'Checked' end "
		xSQL = xSQL & " from M_仕入先 (nolock)"
		xSQL = xSQL & " left join (Select 関連仕入先CD from M_仕入先ｸﾞﾙｰﾌﾟ (nolock)"
		xSQL = xSQL & " Where 仕入先CD = " & aplngSiireCD
		xSQL = xSQL & ") as TBL_関連仕入先 ON M_仕入先.仕入先CD = TBL_関連仕入先.関連仕入先CD"
		'WHERE
		xWhere = "			Where 仕入先CD <> " & aplngSiireCD
		xWhere = xWhere & " AND M_仕入先.仕入先CD >= " & apstrSiireCdFrom 
		xWhere = xWhere & " AND M_仕入先.仕入先CD <= " & apstrSiireCdTo
		if apstrSiireKana <> "" then
		'略称絞込み有り
			xWhere = xWhere & " AND M_仕入先.仕入先略称 like '%" & apstrSiireKana & "%' "
		end if
		xSQL = xSQL & xWhere
		xSQL = xSQL & " AND TBL_関連仕入先.関連仕入先CD is Not Null "
		xSQL = xSQL & " AND 仕入先CD NOT IN (" & Request("chkSentaku") & ")"
		xSQL = xSQL & " ORDER BY M_仕入先.仕入先CD" 

		call cfMkArraySearchData(xSQL,aplngRecCnt,TBL_Delete,false)

		if aplngRecCnt <> 0 then
			for xIdx = 0 to aplngRecCnt-1
				if xIdx=0 then
					apstrDeleteCD = TBL_Delete(0,xIdx)
				else
					apstrDeleteCD = apstrDeleteCD & "," & TBL_Delete(0,xIdx)
				end if
			next
			xSQL = " DELETE M_仕入先ｸﾞﾙｰﾌﾟ "
			xSQL = xSQL & "  Where  関連仕入先CD IN (" & apstrDeleteCD & ")"
			xSQL = xSQL & "  or     仕入先CD IN (" & apstrDeleteCD & ")"
			objConn.execute xSQL
			If ERR.NUMBER = 0 Then
				Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Else
				'ｴﾗｰﾛｸﾞ
				Call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gmfg70")
				objConn.RollbackTrans
				call asDispHtml(99)
				exit function
			End If
		end if
		'選択仕入先ＣＤをテーブル化
		apstrChkCD=Split(Request("chkSentaku"),",")

		'M_仕入先グループマスタ登録
		'登録(全グループの相互登録)
		xSQL = ""
		xSQL = xSQL & "INSERT INTO M_仕入先ｸﾞﾙｰﾌﾟ"
		xSQL = xSQL & "     ( 仕入先CD"
		xSQL = xSQL & "     , 関連仕入先CD"
		xSQL = xSQL & "     , ﾕｰｻﾞID"
		xSQL = xSQL & "     , 更新日付"
		xSQL = xSQL & ") "
		xSQL = xSQL & "SELECT DISTINCT"
		xSQL = xSQL & "       W_INSERT_TBL.仕入先CD "
		xSQL = xSQL & "     , W_INSERT_TBL.関連仕入先CD "
		xSQL = xSQL & "     , W_INSERT_TBL.ユーザID "
		xSQL = xSQL & "     , W_INSERT_TBL.更新日付 "
		xSQL = xSQL & "  from ( "
		xSQL = xSQL & "		select "
		xSQL = xSQL & "		TBL_A.仕入先CD "
		xSQL = xSQL & "	,	TBL_B.仕入先CD as 関連仕入先CD "
		xSQL = xSQL & "	,	'" & Session("LogonID") & "' as ユーザID "
		xSQL = xSQL & "	,	'" & cfSetDatetime & "' as 更新日付 "
		xSQL = xSQL & "		from ("
		xSQL = xSQL & "		select distinct 仕入先CD from M_仕入先グループ "
		xSQL = xSQL & "		where 仕入先CD IN ( " & aplngSiireCD & "," & Request("chkSentaku") & ")"
		xSQL = xSQL & "		or 関連仕入先CD IN ( " & aplngSiireCD & "," & Request("chkSentaku") & ")"
		xSQL = xSQL & "		union select " & aplngSiireCD & " as 仕入先CD "
		for xIdx=0 To Ubound(apstrChkCD)
			xSQL = xSQL & " union select " & apstrChkCD(xIdx) & " as 仕入先CD "
		next
		xSQL = xSQL & "		) as TBL_A "
		xSQL = xSQL & " , ("
		xSQL = xSQL & "		select distinct 仕入先CD from M_仕入先グループ "
		xSQL = xSQL & "		where 仕入先CD IN ( " & aplngSiireCD & "," & Request("chkSentaku") & ")"
		xSQL = xSQL & "		or 関連仕入先CD IN ( " & aplngSiireCD & "," & Request("chkSentaku") & ")"
		for xIdx=0 To Ubound(apstrChkCD)
			xSQL = xSQL & " union select " & apstrChkCD(xIdx) & " as 仕入先CD "
		next
		xSQL = xSQL & "		) as TBL_B "
		xSQL = xSQL & "		Where TBL_A.仕入先CD <> TBL_B.仕入先CD"
		xSQL = xSQL & "		) as W_INSERT_TBL"
		'すでに関連済みのCDをはじく(キー違反防止)
		xSQL = xSQL & "		left join ( "
		xSQL = xSQL & "		select distinct 仕入先CD,関連仕入先CD from M_仕入先グループ "
		xSQL = xSQL & "		) as W_Me_TBL "
		xSQL = xSQL & "		on W_INSERT_TBL.仕入先CD = W_Me_TBL.仕入先CD AND W_INSERT_TBL.関連仕入先CD = W_Me_TBL.関連仕入先CD "
		xSQL = xSQL & "		where W_Me_TBL.仕入先CD is Null "		
		objConn.execute xSQL
		If ERR.NUMBER = 0 Then
			Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
		'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gmfg70")
			objConn.RollbackTrans
			call asDispHtml(99)
			exit function
		End If
		'相互登録
		xSQL = ""
		xSQL = xSQL & "INSERT INTO M_仕入先ｸﾞﾙｰﾌﾟ"
		xSQL = xSQL & "     ( 仕入先CD"
		xSQL = xSQL & "     , 関連仕入先CD"
		xSQL = xSQL & "     , ﾕｰｻﾞID"
		xSQL = xSQL & "     , 更新日付"
		xSQL = xSQL & ") "
		xSQL = xSQL & "SELECT DISTINCT"
		xSQL = xSQL & "		W_INSERT_TBL.仕入先CD "
		xSQL = xSQL & " ,	W_INSERT_TBL.関連仕入先CD "
		xSQL = xSQL & " ,	W_INSERT_TBL.ユーザID "
		xSQL = xSQL & " ,	W_INSERT_TBL.更新日付 from ( "
		xSQL = xSQL & "		select "
		xSQL = xSQL & "		TBL_B.仕入先CD "
		xSQL = xSQL & " ,	TBL_A.仕入先CD as 関連仕入先CD "
		xSQL = xSQL & " ,	'" & Session("LogonID") & "' as ユーザID "
		xSQL = xSQL & " ,	'" & cfSetDatetime & "' as 更新日付 from ( "
		xSQL = xSQL & "		select distinct 仕入先CD from M_仕入先グループ "
		xSQL = xSQL & "		where 仕入先CD IN ( " & aplngSiireCD & "," & Request("chkSentaku") & ")"
		xSQL = xSQL & "		or 関連仕入先CD IN ( " & aplngSiireCD & "," & Request("chkSentaku") & ")"
		xSQL = xSQL & "		union select " & aplngSiireCD & " as 仕入先CD "
		for xIdx=0 To Ubound(apstrChkCD)
			xSQL = xSQL & " union select " & apstrChkCD(xIdx) & " as 仕入先CD "
		next
		xSQL = xSQL & "		) as TBL_A "
		xSQL = xSQL & " , ( "
		xSQL = xSQL & "		select distinct 仕入先CD from M_仕入先グループ "
		xSQL = xSQL & "		where 仕入先CD IN ( " & aplngSiireCD & "," & Request("chkSentaku") & ")"
		xSQL = xSQL & "		or 関連仕入先CD IN ( " & aplngSiireCD & "," & Request("chkSentaku") & ")"
			xSQL = xSQL & "		union select " & aplngSiireCD & " as 仕入先CD "
		for xIdx=0 To Ubound(apstrChkCD)
			xSQL = xSQL & " union select " & apstrChkCD(xIdx) & " as 仕入先CD "
		next
		xSQL = xSQL & "		) as TBL_B "
		xSQL = xSQL & "		Where TBL_A.仕入先CD <> TBL_B.仕入先CD"
		xSQL = xSQL & "		) as W_INSERT_TBL"
		'すでに関連済みのCDをはじく(キー違反防止)
		xSQL = xSQL & "		left join ( "
		xSQL = xSQL & "		select distinct 仕入先CD,関連仕入先CD from M_仕入先グループ "
		xSQL = xSQL & "		) as W_Group_TBL "
		xSQL = xSQL & "		on ( W_INSERT_TBL.仕入先CD = W_Group_TBL.仕入先CD " 
		xSQL = xSQL & "		and W_INSERT_TBL.関連仕入先CD = W_Group_TBL.関連仕入先CD) "
		xSQL = xSQL & "		where W_Group_TBL.仕入先CD is Null "
		objConn.execute xSQL
		If ERR.NUMBER = 0 Then
			Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gmfg70")
			objConn.RollbackTrans
			call asDispHtml(99)
			exit function
		End If
	
	else	'ひとつもチェックがない場合はグルーピング解除
		'SQL文作成(Delete用) 
		xSQL = " select 仕入先CD ,仕入先略称"
		xSQL = xSQL & " ,case When TBL_関連仕入先.関連仕入先CD is Null then '' else 'Checked' end "
		xSQL = xSQL & " from M_仕入先 (nolock)"
		xSQL = xSQL & " left join (Select 関連仕入先CD from M_仕入先ｸﾞﾙｰﾌﾟ (nolock)"
		xSQL = xSQL & " Where 仕入先CD = " & aplngSiireCD
		xSQL = xSQL & ") as TBL_関連仕入先 ON M_仕入先.仕入先CD = TBL_関連仕入先.関連仕入先CD"
		'WHERE
		xWhere = "			Where 仕入先CD <> " & aplngSiireCD
		xWhere = xWhere & " AND M_仕入先.仕入先CD >= " & apstrSiireCdFrom 
		xWhere = xWhere & " AND M_仕入先.仕入先CD <= " & apstrSiireCdTo
		if apstrSiireKana <> "" then
		'略称絞込み有り
			xWhere = xWhere & " AND M_仕入先.仕入先略称 like '%" & apstrSiireKana & "%' "
		end if
		xSQL = xSQL & xWhere
		xSQL = xSQL & " AND TBL_関連仕入先.関連仕入先CD is Not Null "
		xSQL = xSQL & " ORDER BY M_仕入先.仕入先CD" 

		call cfMkArraySearchData(xSQL,aplngRecCnt,TBL_Delete,false)

		if aplngRecCnt <> 0 then
			for xIdx = 0 to aplngRecCnt-1
				if xIdx=0 then
					apstrDeleteCD = TBL_Delete(0,xIdx)
				else
					apstrDeleteCD = apstrDeleteCD & "," & TBL_Delete(0,xIdx)
				end if
			next
			xSQL = " DELETE M_仕入先ｸﾞﾙｰﾌﾟ "
			xSQL = xSQL & "  Where  関連仕入先CD IN (" & apstrDeleteCD & ")"
			xSQL = xSQL & "  or     仕入先CD IN (" & apstrDeleteCD & ")"
			objConn.execute xSQL
			If ERR.NUMBER = 0 Then
				Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Else
				'ｴﾗｰﾛｸﾞ
				Call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gmfg70")
				objConn.RollbackTrans
				call asDispHtml(99)
				exit function
			End If
		end if
	end if
	
	if err = 0 then
		objConn.CommitTrans
	else
		objConn.RollbackTrans
	end if
	
	call cfCloseDatabase
	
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
'*  更新履歴　: 2009/10/27 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xMsg

	select case pPhase
	case 1
		xMsg = "登録が完了しました"
	case 2
		xMsg = "検索データがありませんでした"
	case 3
		xMsg = "仕入先コード『" & aplngSiireCD & "』が削除されています"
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