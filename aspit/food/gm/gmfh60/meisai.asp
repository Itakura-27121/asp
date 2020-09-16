<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/03/23 Ver 001 版数を001とする  by 樋野
'*                : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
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
	'物流センター利用企業CD
	Const P_CON_BUTSURYU_KIGYO_CODE = "92005000"
	'変数宣言
	Dim apstrTenpoTbl()			'店舗格納配列
	Dim aplngTenpoCnt			'仕入先データ数
	Dim aplngRecNum				'先頭データナンバー
	Dim apstrResult				'検索結果
	Dim aplngShireCd			'仕入先CD
	Dim aplngShireNm			'仕入先名
	Dim aplngButuCd				'物流ｾﾝﾀｰCD
	Dim aplngButuNm				'物流ｾﾝﾀｰ名	
	Dim aplngEigyoCd			'営業所CD
	Dim aplngEigyoNm			'営業所名	
	Dim aplngChkUmu				'チェック有無
	
	
	Dim aplngASPITMUserID		'ASPITメーカーユーザID
	Dim aplngLogonUserCd		'ログオンユーザID
	Dim apstrButuCdFrom			'検索範囲(コード範囲 From)
	Dim apstrButuCdTo			'検索範囲(コード範囲 To)
	Dim apstrButuKana			'検索文字(名称)
	Dim xSQL					'SQL文

	'メイン
	call asMain

Sub asMain()

Dim apstrPhase

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'現在のフェーズを設定
	apstrPhase = Request("hidPhase")				'フェイズ設定(0:表示,1:更新)
	
	'選択営業所情報
	aplngShireCd = Request("hidShireCd")			'仕入先CD
	aplngShireNm = Request("hidShireNm")			'仕入先名
	aplngButuCd  = Request("hidButuCd")				'物流ｾﾝﾀｰCD
	aplngButuNm  = Request("hidButuNm")				'物流ｾﾝﾀｰ名
	aplngEigyoCd = Request("hidEigCd")				'営業所CD
	aplngEigyoNm = Request("hidEigNm")				'営業所名
	aplngChkUmu  = Request("hidChkUmu")				'チェック有無		
	
	'更新ユーザ情報
	aplngLogonUserCd = Session("LogonID")			'ログオンユーザID
	
	'物流ｾﾝﾀｰ絞込み情報
	apstrButuCdFrom = Request("hidKigyoCdFrom")	'検索範囲(コード範囲 From)
	apstrButuCdTo = Request("hidKigyoCdTo")		'検索範囲(コード範囲 To)
	apstrButuKana = Request("hidKigyoKana")		'検索範囲(名称)

	select Case apstrPhase
	Case 0
	'店舗名表示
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
'*  更新履歴　: 2011/03/23 Ver 001 版数を001とする  by 樋野
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
Dim xWhere
	'表示ページ情報(aplngRecNumページから表示)
	aplngRecNum = Request("hidRecNum")

	'SQL文作成
	xSQL = "SELECT "
	xSQL = xSQL & " TBL.企業CD,"
	xSQL = xSQL & " TBL.店舗CD,"
	xSQL = xSQL & " TBL.店舗名称,"
	xSQL = xSQL & " TBL.仕入先CD,"
	xSQL = xSQL & " TBL.チェック欄,"
	xSQL = xSQL & " ROW_NUMBER() OVER(ORDER BY TBL.企業CD,TBL.店舗CD) AS 番号"
	xSQL = xSQL & " FROM ("
	xSQL = xSQL & " SELECT "
	xSQL = xSQL & " MAIN_店舗.企業CD,"
	xSQL = xSQL & " MAIN_店舗.店舗CD,"
	xSQL = xSQL & " MAIN_店舗.店舗名称,"	
	xSQL = xSQL & " M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD,"
	xSQL = xSQL & " CASE WHEN M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD IS NOT NULL"
	xSQL = xSQL & "      THEN "
	xSQL = xSQL & "          CASE WHEN (ISNULL(M_物流ｾﾝﾀｰ.ﾊﾞｯﾁ起動日時,'') <> '') "
	xSQL = xSQL & "               THEN 'DISABLED'"
	xSQL = xSQL & "               ELSE 'CHECK'"
	xSQL = xSQL & "               END"
	xSQL = xSQL & "      ELSE 'NOCHECK'"
	xSQL = xSQL & "      END AS ﾁｪｯｸ欄, "	
	xSQL = xSQL & " ROW_NUMBER() OVER(ORDER BY MAIN_店舗.企業CD,MAIN_店舗.店舗CD) AS 順番 "
	xSQL = xSQL & " FROM M_店舗 AS MAIN_店舗"
	xSQL = xSQL & " LEFT JOIN M_物流ｾﾝﾀｰ営業所店舗関連"
	xSQL = xSQL & "      ON   M_物流ｾﾝﾀｰ営業所店舗関連.企業CD   = MAIN_店舗.企業CD AND "
	xSQL = xSQL & "           M_物流ｾﾝﾀｰ営業所店舗関連.店舗CD   = MAIN_店舗.店舗CD AND " 
	xSQL = xSQL & "           M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = " & aplngButuCd  & " AND " 
	xSQL = xSQL & "           M_物流ｾﾝﾀｰ営業所店舗関連.営業所CD   = " & aplngEigyoCd & " AND "  
	xSQL = xSQL & "           M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD   = " & aplngShireCd 
	xSQL = xSQL & " LEFT JOIN M_物流ｾﾝﾀｰ "
	xSQL = xSQL & "        ON M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = M_物流ｾﾝﾀｰ.仕入先CD AND "
	xSQL = xSQL & "	          M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD "
	If Session("wk_ComCD") = P_CON_BUTSURYU_KIGYO_CODE Then
		xSQL = xSQL & " WHERE MAIN_店舗.企業CD IN (SELECT DISTINCT 新企業CD "
		xSQL = xSQL & "                           FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
        '移行店舗は移行先と移行元とで２レコード抽出されてしまうので、２件以上ある場合は移行先企業のみで絞り込む。
        xSQL = xSQL & "                          WHERE 新企業CD <> CASE WHEN ( "
        xSQL = xSQL & "                                                       SELECT COUNT(*) "
        xSQL = xSQL & "                                                         FROM M_店舗 WITH(NOLOCK) "
        xSQL = xSQL & "                                                        INNER JOIN MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
        xSQL = xSQL & "                                                           ON MNT_物流ｾﾝﾀｰ利用企業CD切替.新企業CD = M_店舗.企業CD "
        xSQL = xSQL & "                                                        WHERE M_店舗.店舗CD = MAIN_店舗.店舗CD "
        xSQL = xSQL & "                                                      ) > 1 "
        xSQL = xSQL & "                                                 THEN 旧企業CD "
        xSQL = xSQL & "                                                 ELSE 999999999 "
        xSQL = xSQL & "                                            END "
		xSQL = xSQL & "                        ) "
	Else
		xSQL = xSQL & " WHERE MAIN_店舗.企業CD = " & Session("wk_ComCD")
	End If
	xSQL = xSQL & " ) AS TBL "
	xSQL = xSQL & " WHERE  ( " 
	xSQL = xSQL & "	      TBL.店舗CD NOT IN (SELECT 店舗CD FROM M_店舗仕入先選択"
	xSQL = xSQL & "                             WHERE  企業CD   = TBL.企業CD AND"
	xSQL = xSQL & "                                    仕入先CD = " & aplngShireCd        & ") AND"
	xSQL = xSQL & "       TBL.店舗CD NOT IN (SELECT 店舗CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 "
	xSQL = xSQL & "                             WHERE  企業CD     = TBL.企業CD AND"
    xSQL = xSQL & "                                    仕入先CD   = " & aplngShireCd        & ") ) OR "
    xSQL = xSQL & " (TBL.仕入先CD IS NOT NULL AND " 
    xSQL = xSQL & "  TBL.チェック欄 <> 'NOCHECK') "
	xSQL = xSQL & " ORDER BY TBL.企業CD,TBL.店舗CD "
	'データ取得
	apstrResult = cfMkArraySearchData(xSQL,aplngTenpoCnt,apstrTenpoTbl,true)
	select case apstrResult
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し
		call asDispHtml(2)
	case SQL_NG
		'エラー
		Call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gmfh60")		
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
'*  更新履歴　: 2011/03/23 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim btnNext
Dim btnBack
Dim xIdx
Dim apstrKigyoNm

Const P_CON_WIDTH_DISPLAY = 500


%>	
<body>

	<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidTenpoCnt" value=<% = aplngTenpoCnt %>>
		<input type="hidden" name="hidShireCd" value="<% = aplngShireCd %>">
		<input type="hidden" name="hidShireNm" value="<% = aplngShireNm %>">
		<input type="hidden" name="hidButuCd" value="<% = aplngButuCd %>">
		<input type="hidden" name="hidButuNm" value="<% = aplngButuNm %>">
		<input type="hidden" name="hidEigCd" value="<% = aplngEigyoCd %>"> 
		<input type="hidden" name="hidEigNm" value="<% = aplngEigyoNm %>">  
		<input type="hidden" name="hidChkUmu" value="<% = aplngChkUmu %>">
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
											<td width="35%" align="left"><font color="white">仕入先</font></td>
											<td width="15%" align="right" bgcolor=<% = MASTER_TABLE_FIELD%> ><% = aplngShireCd %></td>
											<td width="50%" align="left" bgcolor=<% = MASTER_TABLE_FIELD%> ><% = aplngShireNm %></td>
										</tr>
										<tr height="20px" bgcolor=<% = MASTER_TABLE_TITLE %>>
											<td width="35%" align="left"><font color="white">物流センター</font></td>
											<td width="15%" align="right" bgcolor=<% = MASTER_TABLE_FIELD%> ><% = aplngButuCd %></td>
											<td width="50%" align="left" bgcolor=<% = MASTER_TABLE_FIELD%> ><% = aplngButuNm %></td>
										</tr>
										<tr height="20px" bgcolor=<% = MASTER_TABLE_TITLE %>>
											<td width="35%" align="left"><font color="white">営業所</font></td>
											<td width="15%" align="right" bgcolor=<% = MASTER_TABLE_FIELD%> ><% = aplngEigyoCd %></td>
											<td width="50%" align="left" bgcolor=<% = MASTER_TABLE_FIELD%> ><% = aplngEigyoNm %></td>
										</tr>
									</table>
								</td>
							</tr>
							<tr><td><br></td></tr>
							<tr><td>
								<STRONG><FONT color=red>※上記仕入先と取引のある店舗は表示対象外です。<BR>
							</td></tr>
							<tr><td>
								<STRONG><FONT color=red>※上記営業所以外に設定された店舗は表示対象外です。<BR>
							</td></tr>
							<tr><td>
								<STRONG><FONT color=red>※店舗集計後は店舗の選択解除はできません。<BR>
							</td></tr>
							<tr><td><br></td></tr>
							<tr>
								<td align="center">
									<table cellspacing="0" cellpadding="0" border="0">
										<tr>
											<td width="85px">
												<input type="button" value="更新" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
												onclick="disabledFalse();frmKoushin.hidPhase.value=1;frmKoushin.submit();" id="button1" name="button1">
											</td>
											<td width="30px">
											</td>
											<td width="85px">
												<input type="reset" value="入力リセット" style="HEIGHT: 23px; WIDTH: 85px" id="reset1" name="reset1">
											</td>
										</tr>
									</table>
								</td>
							</tr>
							<tr>
								<td>
									<table width="100%" cellspacing="1" cellpadding="2" border="1">
										<tr height="20px" bgcolor=<% = MASTER_TABLE_TITLE %>>
											<td width="15%" align="center"><font color="white">店舗コード</font></td>
											<td width="70%" align="center"><font color="white">店舗名</font></td>
											<td width="15%" align="center"><font color="white">選択</font></td>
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
							<%for xIdx=0 to ubound(apstrTenpoTbl,2)%>
								<td width="15%" align="right" bgcolor=<% = MASTER_TABLE_FIELD%>><% = apstrTenpoTbl(1,xIdx) %></td>
								<td width="70%" align="left"  bgcolor=<% = MASTER_TABLE_FIELD%>><% = apstrTenpoTbl(2,xIdx) %></td>								
								<td nowrap width="15%" align="center" bgcolor=<% = MASTER_TABLE_FIELD%>>
									<% select case apstrTenpoTbl(4,xIdx) %>
									<% case "NOCHECK"%>
										<INPUT	type="checkbox" name="chkSentaku" value="<%=apstrTenpoTbl(5,xidx)%>">
									<% case "CHECK"%>
										<INPUT	type="checkbox" name="chkSentaku" value="<%=apstrTenpoTbl(5,xidx)%>" checked>
									<% case "DISABLED"%>
										<INPUT	type="checkbox" name="chkSentaku" value="<%=apstrTenpoTbl(5,xidx)%>" checked disabled>
									<% case else %>
									<%end select%>	
									<INPUT	type="hidden" name="hidSKigyo<%=apstrTenpoTbl(5,xidx)%>" value="<%=apstrTenpoTbl(0,xidx)%>">
									<INPUT	type="hidden" name="hidSTenpo<%=apstrTenpoTbl(5,xidx)%>" value="<%=apstrTenpoTbl(1,xidx)%>">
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
<%	if ubound(apstrTenpoTbl,2)=0 then	%>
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
<%	if ubound(apstrTenpoTbl,2)=0 then	%>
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
//Disabled解除
function disabledFalse()
{
<%	if ubound(apstrTenpoTbl,2)=0 then	%>
		frmKoushin.chkSentaku.disabled=false;
<%	else	%>
	var jIdx;
	
	for (jIdx=0; jIdx< frmKoushin.chkSentaku.length;jIdx++){
		frmKoushin.chkSentaku[jIdx].disabled=false;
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
'*  更新履歴　: 2011/03/23 Ver 001 版数を001とする  by 樋野
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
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
		Call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "接続ｴﾗｰ", "Error","gmfh60")
		call asDispHtml(99)
		exit function
	end if

	objConn.BeginTrans
	
	xSQL = "DELETE M_物流ｾﾝﾀｰ営業所店舗関連 "
	xSQL = xSQL & " WHERE 物流ｾﾝﾀｰCD = '" & aplngButuCd  & "' AND "
	xSQL = xSQL & "       仕入先CD   = '" & aplngShireCd & "' AND "
	xSQL = xSQL & "       営業所CD   = '" & aplngEigyoCd & "' AND "
	If Session("wk_ComCD") = P_CON_BUTSURYU_KIGYO_CODE Then
		xSQL = xSQL & "       企業CD IN (SELECT DISTINCT 新企業CD "
		xSQL = xSQL & "                    FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
		xSQL = xSQL & "                 ) "
	Else
		xSQL = xSQL & "       企業CD = '" & Session("wk_ComCD") & "'"
	End If
	objConn.execute xSQL
	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gmfh60")
		objConn.RollbackTrans
		call asDispHtml(99)
		exit function
	End If
	
	apstrChkNm=Split(Request("chkSentaku"),",")
	
	'M_物流ｾﾝﾀｰ営業所店舗関連にデータ登録
	for xIdx=0 to Ubound(apstrChkNm)
		xNumber = trim(apstrChkNm(xIdx))
		xKigyo = Request("hidSKigyo" & xNumber)
		xTenpo = Request("hidSTenpo" & xNumber)
		'登録
		xSQL = "INSERT INTO M_物流ｾﾝﾀｰ営業所店舗関連 ("
		xSQL = xSQL & "物流ｾﾝﾀｰCD, "
		xSQL = xSQL & "仕入先CD, "
		xSQL = xSQL & "営業所CD, "
		xSQL = xSQL & "企業CD, "
		xSQL = xSQL & "店舗CD, "
		xSQL = xSQL & "ﾕｰｻﾞID, "
		xSQL = xSQL & "更新日付 "
		xSQL = xSQL & ")"
		xSQL = xSQL & " VALUES ( '"
		xSQL = xSQL & aplngButuCd & "',"				'物流ｾﾝﾀｰCD
		xSQL = xSQL & aplngShireCd & ","				'仕入先CD
		xSQL = xSQL & aplngEigyoCd & ","				'営業所CD
		xSQL = xSQL & xKigyo & ","			'企業ID
		xSQL = xSQL & xTenpo & ",'"						'店舗CD
		xSQL = xSQL & Session("LogonID") & "','"		'更新ユーザID
		xSQL = xSQL & cfSetDatetime & "')"				'更新日付
		objConn.execute xSQL

		If ERR.NUMBER = 0 Then
			'ｴﾗｰﾛｸﾞ
			Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
			'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(err.number, "asKoushin(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gmfh60")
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
'*  更新履歴　: 2011/03/23 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim xMsg

	select case pPhase
	case 1
		xMsg = "登録が完了しました"
	case 2
		xMsg = "検索データがありませんでした"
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