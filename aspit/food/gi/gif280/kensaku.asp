<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: GIS分析用ﾃﾞｰﾀDLのﾃｰﾌﾞﾙﾘｽﾄを作成
'*  備考　　　　　:
'*  更新履歴　	　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'*  更新履歴	  : 2009/06/15 Rev 9.6.15 PF2次フェーズ by 片平
'*  更新履歴　　　: 2011/08/21 Rev 11.8.21 未来日チェックを無効化  by 山村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 



//-->
</script>

<%
	Dim aglngKigyoCd			'ﾛｸﾞｲﾝ企業CD
	Dim apintTenpoCD			'ﾛｸﾞｲﾝ店舗CD
	Dim agintComType			'利用区分(0:共通,1:管理者,2:業者,3:企業本部,4:店舗,5:SVR(ﾛｸﾞｲﾝ情報))
	Dim agDLDataTotal			'ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ総数
	Dim agDLTblData()			'ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ(配列)
	Dim agintPhase				'ﾌｪｲｽﾞ(0:ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ表示,1:ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ表示,2:削除処理)
	Dim agDataNasiFlg			'ﾃﾞｰﾀ有無(0:有,1:無)
	Dim agintDelPhase			'0:通常 , 1:削除方向
	Dim agintError

	const CON_SUBKBN =2			'(GIS分析用)

	'メイン
	call asMain

	
sub asMain()


	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ログイン情報から変数に格納
	aglngKigyoCd   = Session("wk_ComCD")
	apintTenpoCD   = Session("wk_BrcCD")
	agintComType   = Session("wk_ComType")
	if request("hidPhase")<>"" then
		agintPhase=cint(request("hidPhase"))
	else
		agintPhase=0
	end if
	if request("hidDelPhase")<>"" then
		agintDelPhase = request("hidDelPhase")
	else
		agintDelPhase = 0
	end if

	if cint(agintDelPhase)=1 then
		'ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ削除
		if not (afDelDLPattern()) then
			exit sub
		end if
	end if

	select case agintPhase	
		case 0
			'ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ取得
			if not (afDLGetData()) then 
				exit sub
			end if
			
			call asEditHTML()
			
		case 1
			'ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ取得
			if not (afDLGetPatternData()) then 
				exit sub
			end if
			
			call asEditHTML()
		
	end select

end sub
		
%>
<%
function afDLGetData()
'************************************************************************
'*  関数名　　: afDLGetData
'*  版数　　　: 001
'*  機能概要　: ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************
Dim xStr

	afDLGetData=false

	xStr = " SELECT M_DL管理.DLﾃｰﾌﾞﾙID"
	xStr = xStr & ",M_ﾃｰﾌﾞﾙ管理.正式名称"
	xStr = xStr & ",M_ﾃｰﾌﾞﾙ管理.月日区分"
	xStr = xStr & ",M_DL管理.利用区分"
	xStr = xStr & ",M_DL管理.企業CD "
	xStr = xStr & " FROM M_DL管理"
	xStr = xStr & " LEFT JOIN M_ﾃｰﾌﾞﾙ管理"
	xStr = xStr &   " ON M_DL管理.DLﾃｰﾌﾞﾙID=M_ﾃｰﾌﾞﾙ管理.DLﾃｰﾌﾞﾙID"
	xStr = xStr & " WHERE M_DL管理.ｻﾌﾞ区分=" & CON_SUBKBN
	xStr = xStr &   " AND M_DL管理.企業CD = (SELECT MAX(企業CD) FROM M_DL管理"
	xStr = xStr &                           " WHERE 企業CD IN (" & aglngKigyoCd & ",0) AND ｻﾌﾞ区分=" & CON_SUBKBN
	xStr = xStr &                             " AND M_DL管理.利用区分 IN (0," & agintComType & "))"
	xStr = xStr &   " AND M_DL管理.利用区分 IN (0," & agintComType & ")"
	xStr = xStr & " GROUP BY M_DL管理.DLﾃｰﾌﾞﾙID,M_ﾃｰﾌﾞﾙ管理.正式名称,M_ﾃｰﾌﾞﾙ管理.月日区分,M_DL管理.利用区分,M_DL管理.企業CD"
	xStr = xStr & " ORDER BY M_DL管理.DLﾃｰﾌﾞﾙID,M_DL管理.利用区分"

	select case cfMkArraySearchData(xStr,agDLDataTotal,agDLTblData,True)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afDLGetData(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		agintError = 99
		asErrorHTML()
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 6
		asErrorHTML()
		exit function
	case SQL_SUCCESS
	end select
	
	afDLGetData=true

end function
%>
<%
function afDLGetPatternData()
'************************************************************************
'*  関数名　　: afDLGetPatternData
'*  版数　　　: 001
'*  機能概要　: ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'*  更新履歴  : 2009/06/15 Rev 9.6.15 PF2次フェーズ by 片平
'************************************************************************
Dim xStr

	afDLGetPatternData=false

	if cint(agintComType)<>4 then
		xStr = "select M_DL管理.DLﾃｰﾌﾞﾙID,ﾊﾟﾀｰﾝ名称,月日区分,M_DLﾊﾟﾀｰﾝ.利用区分,M_DLﾊﾟﾀｰﾝ.企業CD,ﾊﾟﾀｰﾝID,0,1 as 削除ﾎﾞﾀﾝﾌﾗｸﾞ "
	else
		xStr = "select M_DL管理.DLﾃｰﾌﾞﾙID,ﾊﾟﾀｰﾝ名称,月日区分,M_DLﾊﾟﾀｰﾝ.利用区分,M_DLﾊﾟﾀｰﾝ.企業CD,ﾊﾟﾀｰﾝID,M_DLﾊﾟﾀｰﾝ.店舗CD,(case when 店舗CD<>0 then 1 else 0 end)削除ﾎﾞﾀﾝﾌﾗｸﾞ "
	end if
	xStr = xStr & " FROM M_DL管理,M_ﾃｰﾌﾞﾙ管理,M_DLﾊﾟﾀｰﾝ "
	xStr = xStr & " where M_DL管理.DLﾃｰﾌﾞﾙID = M_ﾃｰﾌﾞﾙ管理.DLﾃｰﾌﾞﾙID "
	xStr = xStr & " and M_DL管理.DLﾃｰﾌﾞﾙID = M_DLﾊﾟﾀｰﾝ.DLﾃｰﾌﾞﾙID "
	xStr = xStr & " and M_DL管理.ｻﾌﾞ区分=" & CON_SUBKBN
	if cint(agintComType)<>4 then
		xStr = xStr & " and M_DL管理.利用区分 = M_DLﾊﾟﾀｰﾝ.利用区分 "
	end if
	xStr = xStr & " and M_DLﾊﾟﾀｰﾝ.企業CD=" & aglngKigyoCd 
	xStr = xStr & " and (M_DLﾊﾟﾀｰﾝ.利用区分 = 0 or M_DLﾊﾟﾀｰﾝ.利用区分 = " & agintComType & ") "
'2009/06/15:UPD-start by katahira
	'本部店舗の場合は本部のみ対象として店舗の場合も店舗のみ対象となるように修正
'	if cint(agintComType)<>4 then
'		xStr = xStr & " and 店舗CD=0 "
'		xStr = xStr & " group by M_DL管理.DLﾃｰﾌﾞﾙID,ﾊﾟﾀｰﾝ名称,月日区分,M_DLﾊﾟﾀｰﾝ.利用区分,M_DLﾊﾟﾀｰﾝ.企業CD,ﾊﾟﾀｰﾝID "
'	else
'		xStr = xStr & " and 店舗CD in(0," & apintTenpoCD & ") "
'		xStr = xStr & " group by M_DL管理.DLﾃｰﾌﾞﾙID,ﾊﾟﾀｰﾝ名称,月日区分,M_DLﾊﾟﾀｰﾝ.利用区分,M_DLﾊﾟﾀｰﾝ.企業CD,ﾊﾟﾀｰﾝID,店舗CD "
'	end if
	
	if cint(agintComType)<>4 then
		xStr = xStr & " and 店舗CD=0 "
		xStr = xStr & " group by M_DL管理.DLﾃｰﾌﾞﾙID,ﾊﾟﾀｰﾝ名称,月日区分,M_DLﾊﾟﾀｰﾝ.利用区分,M_DLﾊﾟﾀｰﾝ.企業CD,ﾊﾟﾀｰﾝID "
	else
		xStr = xStr & " and 店舗CD in(" & apintTenpoCD & ") "
		xStr = xStr & " group by M_DL管理.DLﾃｰﾌﾞﾙID,ﾊﾟﾀｰﾝ名称,月日区分,M_DLﾊﾟﾀｰﾝ.利用区分,M_DLﾊﾟﾀｰﾝ.企業CD,ﾊﾟﾀｰﾝID,店舗CD "
	end if	
'2009/06/15:UPD-end by katahira

	xStr = xStr & " order by M_DL管理.DLﾃｰﾌﾞﾙID "

	select case cfMkArraySearchData(xStr,agDLDataTotal,agDLTblData,True)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afDLGetPatternData(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		agintError = 99
		call asErrorHTML
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agDataNasiFlg=1
	case SQL_SUCCESS
		agDataNasiFlg=0
	end select
	
	afDLGetPatternData=true

end function
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************
Dim xIdx
Dim apintKensakuJokenChecked(1)


	for xIdx=0 to 1
		apintKensakuJokenChecked(xIdx) = ""
	next
	
	apintKensakuJokenChecked(agintPhase) = "checked"
	


'html作成

%>
	<body>
			<form action="kensaku.asp" method="post" name="frmKensaku" target="fraKensaku">
				<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolor="<% = GI_TABLE_BORDERCOLOR %>">
					<tr bgcolor="<% = GI_TABLE_FIELD %>" height="20px">
						<td NOWRAP align="center" width="50%">
							<input type="radio" name="rdoDLKensakuData" value="0" <% =apintKensakuJokenChecked(0) %> onclick="afKensakuSubmit(0);">データ検索
						</td>
						<td NOWRAP align="center" width="50%">
							<input type="radio" name="rdoDLKensakuData" value="1" <% =apintKensakuJokenChecked(1) %> onclick="afKensakuSubmit(1);">パターン指定
						</td>
					</tr>
				</table>
				<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolor="<% = GI_TABLE_BORDERCOLOR %>">						
<%	if cint(agintPhase)=0 then	'ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ表示
%>					<tr height="20px">
						<td bgcolor="<% = GI_TABLE_TITLE %>" ><font color=white>ダウンロードデータ</font>
						</td>
					</tr>
<%		for xIdx = 0 to agDLDataTotal -1
			if xIdx=0 then
%>					<tr height="23px">
						<td nowrap bgcolor="<% = GI_TABLE_FIELD %>">
							<a href='javascript:afDataSet(<%=agDLTblData(0,xIdx)%>,<%=agDLTblData(2,xIdx)%>,<%=agDLTblData(3,xIdx)%>,<%=agDLTblData(4,xIdx)%>);'>
								<%=agDLTblData(1,xIdx)%>
							</a>
						</td>
					</tr>
<%			else
				if cint(agDLTblData(0,xIdx -1))=cint(agDLTblData(0,xIdx)) then
					if cint(agDLTblData(3,xIdx -1))<>cint(agDLTblData(3,xIdx)) then
%>					<tr height="23px">
						<td nowrap bgcolor="<% = GI_TABLE_FIELD %>">
							<a href='javascript:afDataSet(<%=agDLTblData(0,xIdx)%>,<%=agDLTblData(2,xIdx)%>,<%=agDLTblData(3,xIdx)%>,<%=agDLTblData(4,xIdx)%>);'>
								<%=agDLTblData(1,xIdx)%>
							</a>
						</td>
					</tr>
<%					end if
				else
%>					<tr height="23px">
						<td nowrap bgcolor="<% = GI_TABLE_FIELD %>">
							<a href='javascript:afDataSet(<%=agDLTblData(0,xIdx)%>,<%=agDLTblData(2,xIdx)%>,<%=agDLTblData(3,xIdx)%>,<%=agDLTblData(4,xIdx)%>);'>
								<%=agDLTblData(1,xIdx)%>
							</a>
						</td>
					</tr>
<%				end if
			end if
		next
	else	'ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ表示
		if cint(agDataNasiFlg)<>1 then
%>					<tr height="23px">
						<td nowrap bgcolor="<% = GI_TABLE_TITLE %>" ><font color=white>ダウンロードパターン</font>
						</td>
						<td nowrap align=center bgcolor="<% = GI_TABLE_TITLE %>" ><font color=white>削除</font>
						</td>
					</tr>
<%			for xIdx=0 to agDLDataTotal -1
%>					<tr height="23px">
						<td nowrap bgcolor="<% = GI_TABLE_FIELD %>">
							<a href='javascript:afDataSet(<%=agDLTblData(0,xIdx)%>,<%=agDLTblData(2,xIdx)%>,<%=agDLTblData(3,xIdx)%>,<%=agDLTblData(4,xIdx)%>,<%=agDLTblData(5,xIdx)%>,<%=agDLTblData(6,xIdx)%>);'>
								<%=agDLTblData(1,xIdx)%>
							</a>
						</td>
						<td nowrap align="center" bgcolor="<% = GI_TABLE_FIELD %>">
<%				if cint(agDLTblData(7,xIdx))<>0 then
%>							<input type="checkbox" value="0" name="chkDelFlg<%=xIdx%>" style="heignt:15px" onclick='afSetChksu("<%=xIdx%>");'>
<%				else
%>							&nbsp;
<%				end if
%>						</td>
					</tr>
					<input type=hidden name=hidSyokiDLTblID value="<%=agDLTblData(0,xIdx)%>">
					<input type=hidden name=hidSyokiPatternID value="<%=agDLTblData(5,xIdx)%>">
<%			next
%>				</table>
				<table align="center" border="0" cellpadding="0" cellspacing="2" width="100%">
					<tr height="23px">
						<td nowrap valign=bottom align=right>
							<input type="button" value="削除" name="btnDelete" style="HEIGHT: 25px; WIDTH: 80px" disabled onclick='if(askDel()){afDelHoukouSet(<%=agDLDataTotal%>);}'>
						</td>
					</tr>
<%		else
%>					<tr height="23px">
						<td bgcolor=<%=GI_TABLE_TITLE%>><font color=white>ダウンロードパターン</font>
						</td>		
						<td width=40px align=center bgcolor=<%=GI_TABLE_TITLE%>><font color=white>削除</font>
						</td>
					</tr>
<%		end if
	end if
%>				</table>
				<input type="hidden" name="hidDLTblID" >
				<input type="hidden" name="hidPhase" value="<%=agintPhase%>">
				<input type="hidden" name="hidchksu" value="0">
				<input type="hidden" name="hidRiyoKbn" value="0">
				<input type="hidden" name="hidDLKigyoCd" value="0">
				<input type="hidden" name="hidTukihiKbn">
				<input type="hidden" name="hidPatternID" >
				<input type="hidden" name="hidDelPhase" value="0">
			</form>
			<form action="meisai.asp" method="post" name="frmKensakuData" target="fraMeisai">
				<input type="hidden" name="hidPhase" value="<%=agintPhase%>">
				<input type="hidden" name="hidDLTblID" >
				<input type="hidden" name="hidRiyoKbn" value="0">
				<input type="hidden" name="hidDLKigyoCd" value="0">
				<input type="hidden" name="hidTukihiKbn">
				<input type="hidden" name="hidDLPatternID">
				<input type="hidden" name="hidDLTenpoCd">
			</form>
		</body>
		</html>
<%
end sub
%>
<%
function afDelDLPattern()
'************************************************************************
'*  関数名    : function afDelDLPattern() 
'*  版数      : 001
'*  機能概要  : ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ項目削除
'*  引数      : 無し
'*  戻り値    : 無し
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************
Dim xStr
Dim xCnt
Dim apDLTblID
Dim apDelPatternID

on error resume next

	afDelDLPattern=false

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit function
	end if	
	
	apDLTblID = request("hidDLTblID")
	apDelPatternID = request("hidPatternID")
	
	objConn.BeginTrans
	

	xStr = "delete from M_DLﾊﾟﾀｰﾝ where 企業CD=" & aglngKigyoCd & " and ﾊﾟﾀｰﾝID in (" & apDelPatternID & ")"
	
	objConn.execute xStr,xCnt
						
	if err<>0 then
		Call csOutputLogTxt(Err.Number,"afDelDLPattern(kensaku.asp):" & Err.Description & "【SQL】" & xStr, "Error", Session("PROCID"))
		call asDisplayMsg(99)
		objConn.RollbackTrans
		exit function
	end if	

	xStr = "delete from M_DLﾊﾟﾀｰﾝ詳細 where ﾊﾟﾀｰﾝID in (" & apDelPatternID & ")"
	
	objConn.execute xStr,xCnt
						
	if err<>0 then
		Call csOutputLogTxt(Err.Number,"afDelDLPattern(kensaku.asp):" & Err.Description & "【SQL】" & xStr, "Error", Session("PROCID"))
		call asDisplayMsg(99)
		objConn.RollbackTrans
		exit function		
	end if	

	objConn.CommitTrans


	afDelDLPattern=true

end function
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
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
<%
'************************************************************************
'javascript 処理
'************************************************************************
%>
<script Language="JavaScript">
<!--

//ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ(ﾊﾟﾀｰﾝ)押下処理
function afDataSet(apDLTblID,apTukihiKbn,apRiyoKbn,apDLKigyoCd,apDLPatternID,apTenpoCd){
	if(parent.fraSearch.frmSearch.hidKikanFlg.value!=apTukihiKbn){
		parent.fraSearch.ajSetHTML(apTukihiKbn)
		parent.fraSearch.frmSearch.hidKikanFlg.value=apTukihiKbn
	}
	frmKensakuData.hidDLTblID.value=apDLTblID
	frmKensakuData.hidRiyoKbn.value=apRiyoKbn
	frmKensakuData.hidDLKigyoCd.value=apDLKigyoCd
	frmKensakuData.hidTukihiKbn.value=apTukihiKbn
	frmKensakuData.hidDLPatternID.value=apDLPatternID
	frmKensakuData.hidDLTenpoCd.value=apTenpoCd
	<% if agintPhase<>1 then	%>
		frmKensakuData.hidPhase.value=0
		frmKensakuData.target="fraMeisai"
		frmKensakuData.action="meisai.asp"
	<% else	%>
		frmKensakuData.hidPhase.value=2
	<% end if	%>
	frmKensakuData.submit();
	
	<% if agintPhase<>1 then	%>
		frmKensaku.hidDLTblID.value=apDLTblID
		frmKensaku.hidRiyoKbn.value=apRiyoKbn
		frmKensaku.hidDLKigyoCd.value=apDLKigyoCd
		frmKensaku.hidTukihiKbn.value=apTukihiKbn
		frmKensaku.target="fraList"
		frmKensaku.action="list.asp"
		frmKensaku.submit();
	<% else	%>
		frmKensaku.target="fraList"
		frmKensaku.action="../null.asp"
		frmKensaku.submit();
	<% end if	%>
	if (parent.fraMeisai.frmMeisai!=undefined){
		if (parent.fraMeisai.frmMeisai.btnDL!=undefined){
			parent.fraMeisai.frmMeisai.btnDL.disabled=false
		}
	}
}

//削除ﾁｪｯｸﾎﾞｯｸｽﾁｪｯｸ処理
function afSetChksu(xBasyo){
	var jIchksu=""
	jIchksu=frmKensaku.hidchksu.value
	if (frmKensaku.elements["chkDelFlg"+xBasyo].checked==true){
		jIchksu=eval(jIchksu) +1
	}else{
		jIchksu=eval(jIchksu) -1
	}
	frmKensaku.hidchksu.value=jIchksu
	if (eval(jIchksu)==0){
		frmKensaku.btnDelete.disabled=true
	}else{
		frmKensaku.btnDelete.disabled=false
	}
}

//削除確認
function askDel(){
	if (confirm("削除しますか？")==false)return false;
	return true;
}

//削除ﾌｪｰｽﾞｾｯﾄ
function afDelHoukouSet(apKoumokuSousu){
	var xjIdx
	var apDelDLTblID=""
	var apDelPatternID=""
	
	if(apKoumokuSousu>1){
		for (xjIdx=0;xjIdx<apKoumokuSousu;xjIdx++){
			if(frmKensaku.elements["chkDelFlg"+xjIdx]!=undefined){
				if(frmKensaku.elements["chkDelFlg"+xjIdx].checked==true){
					apDelDLTblID = apDelDLTblID + "," + frmKensaku.hidSyokiDLTblID[xjIdx].value
					apDelPatternID = apDelPatternID + "," + frmKensaku.hidSyokiPatternID[xjIdx].value
				}
			}
		}
	frmKensaku.hidDLTblID.value=apDelDLTblID.substr(1);
	frmKensaku.hidPatternID.value=apDelPatternID.substr(1);	
	}else{
		frmKensaku.hidDLTblID.value=frmKensaku.hidSyokiDLTblID.value
		frmKensaku.hidPatternID.value=frmKensaku.hidSyokiPatternID.value		
	}
	
	frmKensaku.hidDelPhase.value=1
	frmKensaku.action='kensaku.asp'
	frmKensaku.target='fraKensaku'
	frmKensaku.submit();
	
	if (parent.fraMeisai.frmMeisai!=undefined){
		parent.fraMeisai.frmMeisai.action='../null.asp'
		parent.fraMeisai.frmMeisai.target='_self'
		parent.fraMeisai.frmMeisai.submit();
	}
	if (parent.fraList.frmlist!=undefined){
		parent.fraList.frmlist.action='../null.asp'
		parent.fraList.frmlist.target='_self'
		parent.fraList.frmlist.submit();
	}
	
}
//ラジオボタン押下処理
function afKensakuSubmit(xFlg){
	if (xFlg==0){
		frmKensaku.hidPhase.value=0
	}else{
		frmKensaku.hidPhase.value=1
	}
	frmKensaku.target="_self"
	frmKensaku.action="kensaku.asp"
	frmKensaku.submit();
}

//-->
</script>