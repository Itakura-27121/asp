<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2009/10/23 Ver 001 版数を001とする  by Seike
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
	Dim aplngASPITMCD			'ASPITメーカーCD
	Dim aplngASPITMUserID		'ASPITメーカーユーザID
	Dim aplngLogonUserCd		'ログオンユーザID
	Dim apstrSiireCdFrom		'検索範囲(仕入先CD範囲 From)
	Dim apstrSiireCdTo			'検索範囲(仕入先CD範囲 To)
	Dim apstrSiireKana			'検索文字(仕入先略称)
	Dim xSQL					'SQL文

	'メイン
	call asMain

Sub asMain()

Dim apstrPhase

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'現在のフェーズを設定
	apstrPhase = Request("hidPhase")				'フェイズ設定(0:表示,1:更新)
	'選択ASPITメーカ情報
	aplngASPITMCD = Request("hidASPITMCD")			'ASPITメーカーCD
	aplngASPITMUserID	= Request("hidMUserID")		'ASPITユーザID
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
'*  更新履歴　: 2009/10/23 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xWhere
	'表示ページ情報(aplngRecNumページから表示)
	aplngRecNum = Request("hidRecNum")
	
	'SQL文作成
	xSQL = "		SELECT M_ユーザ.ユーザID,M_仕入先.仕入先CD,M_ユーザ.店舗CD,M_仕入先.仕入先略称"
	xSQL = xSQL & ",case when M_ユーザ.ユーザ名 is NULL then '' else M_ユーザ.ユーザ名 end  "
	'M_ユーザ関連付けにデータ無し→処理無し
	xSQL = xSQL & ",case when M_ユーザ関連付け.関連ユーザID is Null then '' "
	'M_ユーザ関連付けに他ユーザID→チェックボックスDisabled
	xSQL = xSQL & " else case when M_ユーザ関連付け.関連ユーザID <> '" & aplngASPITMUserID & "' then 'disabled' "
	'M_ユーザ関連付けに他企業CD→チェックボックスDisabled
	xSQL = xSQL & " else case when M_ユーザ関連付け.関連企業CD <> " & aplngASPITMCD & " then 'disabled'" 
	'それ以外は自分→チェックボックスChecked
	xSQL = xSQL & " else 'Checked' end end end"	
	'Chkbox選択ユーザ判別用ナンバー
	xSQL = xSQL & ",ROW_NUMBER() OVER(ORDER BY M_ユーザ.ユーザID,M_ユーザ.企業CD,M_ユーザ.店舗CD)"
	xSQL = xSQL & "	from M_ユーザ(nolock) "
	xSQL = xSQL & " inner join M_仕入先(nolock) on M_ユーザ.企業CD = M_仕入先.仕入先CD "
	xSQL = xSQL & " inner join M_メーカー仕入先(nolock) on M_仕入先.仕入先CD = M_メーカー仕入先.関連仕入先CD "
	xSQL = xSQL & " inner join M_メーカー(nolock) on M_メーカー仕入先.AspitメーカーCD = M_メーカー.AspitメーカーCD "
	xSQL = xSQL & " left join M_ユーザ関連付け on M_ユーザ.ユーザID =M_ユーザ関連付け.ユーザID "
	xSQL = xSQL & " AND M_ユーザ.企業CD =M_ユーザ関連付け.企業CD "
	xSQL = xSQL & " AND M_ユーザ.店舗CD =M_ユーザ関連付け.店舗CD "
	'WHERE
	xWhere = "			Where M_ユーザ.利用者区分 = 2 "
	xWhere = xWhere & "	AND M_メーカー.AspitメーカーCD = " & aplngASPITMCD
	xWhere = xWhere & " AND M_仕入先.仕入先CD >= " & apstrSiireCdFrom 
	xWhere = xWhere & " AND M_仕入先.仕入先CD <= " & apstrSiireCdTo
	if apstrSiireKana <> "" then
	'略称絞込み有り
		xWhere = xWhere & " AND M_仕入先.仕入先略称 like '%" & apstrSiireKana & "%' "
	end if
	xSQL = xSQL & xWhere
	xSQL = xSQL & " ORDER BY M_ユーザ.ユーザID,M_ユーザ.企業CD,M_ユーザ.店舗CD" 
	
	'仕入先データ取得
	'apstrResult = cfMkSearchTbl(xSQL,Request("hidPageHoukou"),15,aplngRecNum,aplngSiireCnt,apstrSiireTbl,true)
	apstrResult = cfMkArraySearchData(xSQL,aplngSiireCnt,apstrSiireTbl,true)
	select case apstrResult
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し
		call asDispHtml(2)
	case SQL_NG
		'エラー
		Call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gmfg60")		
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
'*  更新履歴　: 2009/10/23 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim btnNext
Dim btnBack
Dim xIdx
Dim apstrKigyoNm

Const P_CON_WIDTH_DISPLAY = 500

	'仕入先略称取得	
	xSQL = "SELECT メーカー名称 FROM M_メーカー (nolock) WHERE ASPITメーカーCD = " & aplngASPITMCD & ""	
	
	if cfGetSearchData(xSQL,apstrKigyoNm,true) <> SQL_SUCCESS then
		Call csOutputLogTxt(err.number, "asMeisaiMakeHTML(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gmfg60")	
		call asDispHtml(3)
		exit sub
	end if

%>	
<body>

	<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidASPITMCD" value=<% = aplngASPITMCD %>>
		<input type="hidden" name="hidKigyosakiCnt" value=<% = aplngSiireCnt - 1 %>>
		<input type="hidden" name="hidDataCnt" value=<% = ubound(apstrSiireTbl,2) %>>
		<input type="hidden" name="hidRecNum" value="<% = aplngRecNum %>">
		<input type="hidden" name="hidKigyoCdFrom" value="<% = apstrSiireCdFrom %>"> 
		<input type="hidden" name="hidKigyoCdTo" value="<% = apstrSiireCdTo %>">  
		<input type="hidden" name="hidKigyoKana" value="<% = apstrSiireKana %>">
		<input type="hidden" name="hidMUserID" value="<% = aplngASPITMUserID %>">
		<table align="center" width="<%= (P_CON_WIDTH_DISPLAY - 15)%>px" height="100%" border="0" cellspacing="0" cellpadding="0">
			<%'******** 明細上部 ********%>
			<tr height="80px">
				<td>
					<div id="divTop" style="width:<%= (P_CON_WIDTH_DISPLAY - 30)%>px; height:100%;">
						<table align="left" width="100%"  border="0" cellspacing="0" cellpadding="0">
							<%'明細タイトルヘッダ%>
							<tr>
								<td>
									<table width="100%" CELLSPACING="1" CELLPADDING="2" border="1">
										<tr height="20px" bgcolor=<% = MASTER_TABLE_TITLE %>>
											<td width="35%" align="left"><font color="white">ユーザID</font></td>
											<td width="65%" align="left" bgcolor=<% = MASTER_TABLE_FIELD%> colspan="3"><% = aplngASPITMUserID %></td>
										</tr>
										<tr height="20px" bgcolor=<% = MASTER_TABLE_TITLE %>>
											<td width="35%" align="left"><font color="white">ASPITメーカーコード</font></td>
											<td width="65%" align="left" bgcolor=<% = MASTER_TABLE_FIELD%> colspan="3"><% = aplngASPITMCD %></td>
										</tr>
										<tr height="20px" bgcolor=<% = MASTER_TABLE_TITLE %>>
											<td width="35%" align="left"><font color="white">メーカー名称</font></td>
											<td width="65%" align="left" bgcolor=<% = MASTER_TABLE_FIELD%> colspan="3"><% = apstrKigyoNm %></td>
										</tr>
									</table>
								</td>
							</tr>
							<tr>
								<td align="center">
									<table cellspacing="0" cellpadding="0" border="0">
										<tr>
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
											<td width="15%" align="center"><font color="white">ユーザID</font></td>
											<td width="17%" align="center"><font color="white">仕入先コード</font></td>
											<td width="58%" align="right"><font color="white">仕入先略称(ユーザ名)　　　　　(<%=aplngSiireCnt%>件)</font></td>
											<td width="20%" align="center"><font color="white">選択</font></td>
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
								<td width="15%" align="left"><% = apstrSiireTbl(0,xIdx) %>
									<input type="hidden" name="hidKigyoCd" value="<% = apstrSiireTbl(0,xIdx) %>">	
								</td>
								<td width="17%" align="right"><% = apstrSiireTbl(1,xIdx) %></td>
								<td width="58%" align="left">
									<% = apstrSiireTbl(3,xIdx) %>
									<%if apstrSiireTbl(4,xIdx) <> "" then%>
									<% = "(" & apstrSiireTbl(4,xIdx) & ")"%>
									<%end if%>
								</td>
								<td nowrap width="20%" align="center">
									<INPUT	type="checkbox" name="chkSentaku" value="<%=apstrSiireTbl(6,xidx)%>" <% = apstrSiireTbl(5,xIdx)%>>
									<INPUT	type="hidden" name="hidSUser<%=apstrSiireTbl(6,xidx)%>" value="<%=apstrSiireTbl(0,xidx)%>" >
									<INPUT	type="hidden" name="hidSKigyo<%=apstrSiireTbl(6,xidx)%>" value="<%=apstrSiireTbl(1,xidx)%>">
									<INPUT	type="hidden" name="hidSTenpo<%=apstrSiireTbl(6,xidx)%>" value="<%=apstrSiireTbl(2,xidx)%>">
								</td>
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
		if (frmKoushin.chkSentaku.disabled==false){
			frmKoushin.chkSentaku.checked=true;
		}
<%	else	%>
	var jIdx;
	
	for (jIdx=0; jIdx< frmKoushin.chkSentaku.length;jIdx++){
		if (frmKoushin.chkSentaku[jIdx].disabled==false){
			frmKoushin.chkSentaku[jIdx].checked=true;
		}
	}
<%	end if	%>
}
//全選択解除
function zensentaku_off()
{
<%	if ubound(apstrSiireTbl,2)=0 then	%>
		if (frmKoushin.chkSentaku.disabled==false){
		frmKoushin.chkSentaku.checked=false;
		}
<%	else	%>
	var jIdx;
	for (jIdx=0; jIdx< frmKoushin.chkSentaku.length;jIdx++){
		if (frmKoushin.chkSentaku[jIdx].disabled==false){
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
'*  関数名　　: Sub asKoushin() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/10/23 Ver 001 版数を001とする  by Seike
'************************************************************************
dim apstrTemp
dim apstrChkNm
dim apstrChkNm2
dim xIdx
dim xIdx2
dim aplngRecCnt		'更新件数

Dim xNumber
Dim xUser
Dim xKIgyo
Dim xTenpo

	on error resume next

	asKoushin=false
	
	if cfConnectDatabase = false then	'DB接続
		Call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "接続ｴﾗｰ", "Error","gmfg60")
		call asDispHtml(99)
		exit function
	end if

	objConn.BeginTrans
	
	xSQL = "DELETE M_ユーザ関連付け Where 関連ユーザID = '" & aplngASPITMUserID & "' and 関連企業CD = " & aplngASPITMCD
	objConn.execute xSQL
	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gmfg60")
		objConn.RollbackTrans
		call asDispHtml(99)
		exit function
	End If
	
	apstrChkNm=Split(Request("chkSentaku"),",")
	
	'M_ユーザ関連付けにデータ登録
	for xIdx=0 to Ubound(apstrChkNm)
		xNumber = trim(apstrChkNm(xIdx))
		xUser = Request("hidSUser" & xNumber)
		xKIgyo = Request("hidSKIgyo" & xNumber)
		xTenpo = Request("hidSTenpo" & xNumber)
		'登録
		xSQL = "INSERT INTO M_ユーザ関連付け( "
		xSQL = xSQL & "ユーザID, "
		xSQL = xSQL & "企業CD, "
		xSQL = xSQL & "店舗CD, "
		xSQL = xSQL & "関連ユーザID, "
		xSQL = xSQL & "関連企業CD, "
		xSQL = xSQL & "更新ユーザID, "
		xSQL = xSQL & "更新日付 "
		xSQL = xSQL & ")"
		xSQL = xSQL & " VALUES ( '"
		xSQL = xSQL & xUser & "',"			'ユーザID
		xSQL = xSQL & xKIgyo & ","				'企業CD
		xSQL = xSQL & xTenpo & ",'"			'店舗CD
		xSQL = xSQL & aplngASPITMUserID & "',"		'関連ユーザID
		xSQL = xSQL & aplngASPITMCD & ",'"		'関連企業CD
		xSQL = xSQL & Session("LogonID") & "','"	'更新ユーザID
		xSQL = xSQL & cfSetDatetime & "')"			'更新日付

		objConn.execute xSQL

		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gmfg60")
			objConn.RollbackTrans
			call asDispHtml(99)
			exit function
		End If
	next
	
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
'*  更新履歴　: 2009/10/23 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xMsg

	select case pPhase
	case 1
		xMsg = "登録が完了しました"
	case 2
		xMsg = "検索データがありませんでした"
	case 3
		xMsg = "ASPITメーカーコード『" & aplngASPITMCD & "』が削除されています"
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