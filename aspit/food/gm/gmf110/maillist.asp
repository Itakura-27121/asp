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
'*  ファイル名　  : update.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 登録画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2006/12/27 Ver 001 版数を001とする  by 山村
'*                : 2012/10/11 Rev 12.10.1 掲示板ﾒｰﾙ送信対応 by 井上
'************************************************************************
Const CON_DEBUG="Debug"
'Const CON_DEBUG=""

Const COL_MAIL=0		'ﾒｰﾙｱﾄﾞﾚｽ
Const COL_SOUSIN=1		'送信区分
Const COL_EIGYO=2		'営業所名称
Const COL_KIGYO=3		'企業名称
Const COL_TENPO=4		'店舗名称
Const COL_TIME=5		'送信時刻
Const COL_SETTEI=6		'送信設定
Const COL_EIGYOCD=7		'営業所CD
Const COL_KIGYOCD=8		'企業CD
Const COL_TENPOCD=9		'店舗CD


Dim apstrData()			'登録ﾃﾞｰﾀ格納配列
Dim apintCnt			'ﾃﾞｰﾀ件数
Dim aplngShiiresakiCd	'仕入先CD
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function ajUpdate(jMail,jEigyo,jKigyo,jTenpo){
	frmIchiran.txtMail.value=jMail;
	frmIchiran.selEigyo.value=jEigyo;
	frmIchiran.selKigyo.value=jKigyo;
	frmIchiran.selTenpo.value=jTenpo;
	frmIchiran.submit();
}

function ajOpenerSet(jText){
	parent.opener.idJutyu.innerText=jText;
}

//-->
</script>
</head>
<%
	'メイン
	call Main
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if Not(cfConnectDatabase) then
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "Main(mailupdate.asp):ﾃﾞｰﾀﾍﾞｰｽ接続失敗", "Error","gmf110")
		call asDisplayMsg(99)
		exit sub
	end if

	aplngShiiresakiCd	= Request("hidShiiresaki")
	
	'データ取得
	if Not(afGetData) then exit sub
	call asEditHTML

End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/12/27 Ver 001 版数を001とする  by 山村
'*            : 2012/10/11 Rev 12.10.1 業務区分の条件を削除 by 井上
'************************************************************************
Dim xSql
Dim xResult
	
	afGetData=false
	
	xSql = "SELECT"
	xSql = xSql & " TBL_ﾒｲﾝ.ﾒｰﾙｱﾄﾞﾚｽ"
	xSql = xSql & ",TBL_ﾒｲﾝ.送信区分"
	xSql = xSql & ",CASE WHEN TBL_ﾒｲﾝ.営業所CD=9999 THEN '全営業所' ELSE IsNull(M_仕入先営業所.営業所名称,'') END"
	xSql = xSql & ",IsNull(M_企業.企業略称,'')"
	xSql = xSql & ",IsNull(M_店舗.店舗名称,'')"
	xSql = xSql & ",TBL_ﾒｲﾝ.送信時刻"
	xSql = xSql & ",TBL_ﾒｲﾝ.業務区分"
	xSql = xSql & ",TBL_ﾒｲﾝ.営業所CD"
	xSql = xSql & ",TBL_ﾒｲﾝ.企業CD"
	xSql = xSql & ",TBL_ﾒｲﾝ.店舗CD"
	'FROM
	xSql = xSql & " FROM (SELECT * FROM M_送信ﾒｰﾙ管理 WHERE 仕入先CD=" & aplngShiiresakiCd & ") TBL_ﾒｲﾝ"
	'JOIN
	xSql = xSql & " LEFT JOIN M_仕入先営業所"
	xSql = xSql &   " ON TBL_ﾒｲﾝ.仕入先CD=M_仕入先営業所.仕入先CD"
	xSql = xSql &  " AND CONVERT(MONEY,TBL_ﾒｲﾝ.営業所CD)=CONVERT(MONEY,M_仕入先営業所.営業所CD)"
	'JOIN
	xSql = xSql & " LEFT JOIN M_企業"
	xSql = xSql &   " ON TBL_ﾒｲﾝ.企業CD=M_企業.企業CD"
	'JOIN
	xSql = xSql & " LEFT JOIN M_店舗"
	xSql = xSql &   " ON TBL_ﾒｲﾝ.企業CD=M_店舗.企業CD"
	xSql = xSql &  " AND TBL_ﾒｲﾝ.店舗CD=M_店舗.店舗CD"
	'ORDER
	xSql = xSql & " ORDER BY TBL_ﾒｲﾝ.ﾒｰﾙｱﾄﾞﾚｽ,TBL_ﾒｲﾝ.営業所CD,TBL_ﾒｲﾝ.企業CD,TBL_ﾒｲﾝ.店舗CD"
		
	xResult = cfMkArraySearchData(xSql, apintCnt, apstrData, false)

	Select Case xResult
	Case SQL_NG			'SQLエラー発生
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afGetData(mailList.asp):ﾃﾞｰﾀ(送信ﾒｰﾙ管理)取得[" & ERR.DESCRIPTION & "]", "Error","gmf110")
		Call asDisplayMsg(99)
		Exit Function
	End Select

	afGetData=true
	
End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/12/27 Ver 001 版数を001とする  by 山村
'*            : 2012/10/11 Rev 12.10.1 送信設定を追加 by 井上
'************************************************************************
Dim xIdx
Dim xKbnNm
Dim xSetteiNm
Dim xBgcolor
Dim xMsg

	if apintCnt=0 then
		xMsg="設定なし"
	else
		xMsg=apintCnt & "件"
	end if
	
'HTML作成
%>
<body onload="ajOpenerSet('<%=xMsg%>');">

	<form action="mailupdate.asp" method="post" name="frmIchiran" target="fraUpdate" onsubmit="return false">
		<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="300px"
		  bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="22px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="center">
				<font color="white">件数：</font>
				<font color="white"><strong><% = apintCnt %>件</strong></font></td>
		</table>
		<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="935px"
		  bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="22px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<td width="19%" NOWRAP ALIGN="center"><font color="white">ﾒｰﾙｱﾄﾞﾚｽ</font></td>
			<td width="8%" NOWRAP ALIGN="center"><font color="white">送信区分</font></td>
			<td width="15%" NOWRAP ALIGN="center"><font color="white">営業所名</font></td>
			<td width="22%" NOWRAP ALIGN="center"><font color="white">企業名</font></td>
			<td width="21%" NOWRAP ALIGN="center"><font color="white">店舗名</font></td>
			<td width="6%" NOWRAP ALIGN="center"><font color="white">送信時刻</font></td>
			<td width="9%" NOWRAP ALIGN="center"><font color="white">送信設定</font></td></tr>
<%
	for xIdx=0 to apintCnt-1
		if apstrData(COL_SOUSIN,xIdx)="0" then
			xKbnNm="常時"
		else
			xKbnNm="受注有時"
		end if
		Select Case apstrData(COL_SETTEI,xIdx)
		Case "0"
			xSetteiNm="受注のみ"
		Case "1"
			xSetteiNm="掲示板のみ"
		Case else
			xSetteiNm="両方"
		End Select
		if xIdx mod 2 = 0 then
			xBgcolor="#ffefd5"
		else
			xBgcolor=MASTER_TABLE_FIELD
		end if
%>
		<tr height="22px" bgcolor="<% = xBgcolor %>">
			<td width="19%" NOWRAP ALIGN="left">
				&nbsp;<a href="Javascript:ajUpdate('<%=apstrData(COL_MAIL,xIdx)%>',<%=apstrData(COL_EIGYOCD,xIdx)%>,<%=apstrData(COL_KIGYOCD,xIdx)%>,<%=apstrData(COL_TENPOCD,xIdx)%>)"><%=apstrData(COL_MAIL,xIdx)%></a></td>
			<td width="8%" NOWRAP ALIGN="center">&nbsp;<%=xKbnNm%></td>
			<td width="15%" NOWRAP ALIGN="left">&nbsp;<%=apstrData(COL_EIGYO,xIdx)%></td>
			<td width="22%" NOWRAP ALIGN="left">&nbsp;<%=apstrData(COL_KIGYO,xIdx)%></td>
			<td width="21%" NOWRAP ALIGN="left">&nbsp;<%=apstrData(COL_TENPO,xIdx)%></td>
			<td width="6%" NOWRAP ALIGN="center">&nbsp;<%=apstrData(COL_TIME,xIdx)%>&nbsp;</td>
			<td width="9%" NOWRAP ALIGN="center">&nbsp;<%=xSetteiNm%></td></tr>
<%
	next
%>	
	</table>
		<input type="hidden" name="hidPhase" value="0"> 
		<input type="hidden" name="hidShiiresaki" value="<%=aplngShiiresakiCd%>">
		<input type="hidden" name="txtMail">
		<input type="hidden" name="selEigyo">
		<input type="hidden" name="selKigyo">
		<input type="hidden" name="selTenpo">
	</form>
</body>
</html>
<%
end sub
%>

<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/12/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case pErr
	case else
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select

'HTML作成
%>
<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
		<center><font color="red" ><strong><%=xMsg%></strong></font></center></td></tr>
	</table>
	
</body>
</html>
<%	
end sub
%>
