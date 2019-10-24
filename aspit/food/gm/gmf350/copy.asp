<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : copysearch.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 店舗仕入先検索の複写登録検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2007/03/13 Ver 001 版数を001とする  by 山村
'*	更新履歴　    : 2008/03/25 Rev 8.3.25 取扱終了日入力機能追加 by 大庭
'************************************************************************
%>
<HTML>
<HEAD><meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft FrontPage 4.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>

<%
Dim aplngKigyoCd				'企業CD
Dim apselMotoTenpo				'複写元店舗CD
Dim apintSearchFlg				'絞込条件(0:地区,1:業態)
Dim apselGyotai					'選択業態CD(絞込用)
Dim apselChiku					'選択地区CD(絞込用)

'Const CON_DEBUG="Debug"
Const CON_DEBUG=""

	call main()
	call csChkChgVal("frmUpd.chkcopy")
	'DB接続解除
	call cfCloseDatabase

sub main()
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/08/09 Ver 001 版数を001とする  by toho大森
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aplngKigyoCd = Session("wk_ComCD")					'企業CD
	apselMotoTenpo = Request("selMotoTenpo")			'複写元店舗CD
	
	'DB接続
	if Not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(copy.asp)" & err.Description, "Error","gmf350")
		exit sub
	end if

	select case request("hidphase") 
	case "1"	'複写登録実行
		if Not(afUpdData) then exit sub
	case else	'複写初期画面
		apselGyotai = Request("selToGyotai")		'複写先業態CD(絞込用)
		apselChiku = Request("selToChiku")			'複写先地区CD(絞込用)
		apintSearchFlg = Request("radCopyTo")		'複写元店舗CD
		call asKakuninHTML
	end select

end sub

Sub asKakuninHTML()
'************************************************************************
'*  関数名　　: Sub asKakuninHTML() 
'*  版数　　　: 001
'*  機能概要　: 確認用HTML
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2007/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xCnt
Dim xTaisyoTenpo()			'複写先候補店舗格納配列
Dim xMotoTenpo()			'複写元店舗情報格納配列
Dim xMotoKensuHTML			'複写元設定件数
Dim xSakiKensuHTML			'複写先設定件数
Dim xLoopCnt				'ﾙｰﾌﾟｶｳﾝﾀ
	
	xSql = "SELECT"
	xSql = xSql & " M_店舗.店舗CD"
	xSql = xSql & ",M_店舗.店舗名称"
	xSql = xSql & ",IsNull(TMP_店舗仕入先選択.設定件数,0)"
	'FROM
	xSql = xSql & " FROM M_店舗"
	'JOIN
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,COUNT(仕入先CD) 設定件数 FROM M_店舗仕入先選択 WHERE 企業CD=" & aplngKigyoCd & " GROUP BY 企業CD,店舗CD) TMP_店舗仕入先選択"
	xSql = xSql & " ON M_店舗.企業CD=TMP_店舗仕入先選択.企業CD"
	xSql = xSql & " AND M_店舗.店舗CD=TMP_店舗仕入先選択.店舗CD"
	'WHERE
	xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd
	xSql = xSql & " AND M_店舗.店舗CD<>" & apselMotoTenpo
	if cint(apintSearchFlg)=0 then		'地区
		if LEFT(apselChiku,8)<>"NOSELECT" then
			xSql = xSql & " AND M_店舗.地区CD IN (" & apselChiku & ")"
		end if
	else								'業態
		if LEFT(apselGyotai,8)<>"NOSELECT" then
			xSql = xSql & " AND M_店舗.業態CD IN (" & apselGyotai & ")"
		end if
	end if
		
	select case cfMkArraySearchData(xSql,xCnt,xTaisyoTenpo,false)
	case SQL_SUCCESS
	case SQL_DATA_NONE
		call asErrorHTML(1)
		exit sub
	case SQL_NG
		call csOutputLogTxt(err.number, "asKakuninHTML(copy.asp)" & err.Description, "Error","gmf350")
		call asErrorHTML(SQL_NG)
		exit sub
	end select

	'複写元データ取得
	xSql = "SELECT"
	xSql = xSql & " M_店舗.店舗CD"
	xSql = xSql & ",M_店舗.店舗名称"
	xSql = xSql & ",IsNull(TMP_店舗仕入先選択.設定件数,0)"
	'FROM
	xSql = xSql & " FROM M_店舗"
	'JOIN
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,COUNT(仕入先CD) 設定件数 FROM M_店舗仕入先選択 WHERE 企業CD=" & aplngKigyoCd & " GROUP BY 企業CD,店舗CD) TMP_店舗仕入先選択"
	xSql = xSql & " ON M_店舗.企業CD=TMP_店舗仕入先選択.企業CD"
	xSql = xSql & " AND M_店舗.店舗CD=TMP_店舗仕入先選択.店舗CD"
	'WHERE
	xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd
	xSql = xSql & " AND M_店舗.店舗CD=" & apselMotoTenpo
	select case cfMkArraySearchData(xSql,xCnt,xMotoTenpo,false)
	case SQL_SUCCESS
	case SQL_DATA_NONE
		call asErrorHTML(2)
		exit sub
	case SQL_NG
		call csOutputLogTxt(err.number, "asKakuninHTML(copy.asp)" & err.Description, "Error","gmf350")
		call asErrorHTML(SQL_NG)
		exit sub
	end select
	
	'HTML作成
%>
<body>

	<form id="form1" name="frmUpd" action="copy.asp?hidPhase=1" method="POST" target="_self">
	<div id="Layer_Top" style="position:absolute;width:530px; height:60px; z-index:1;top:5px;left:17%">
		<!-- 登録ボタン -->
		<table border="0" cellspacing="0" cellpadding="0" align="center">
		<tr align="center">
			<td width="90px">
				<input type="button" value="全選択" name="btnUp" style="WIDTH: 75px" width="75" onclick="csChkChgVal(true);"></td>
			<td width="90px">
				<input type="button" value="選択解除" name="btnUp" style="WIDTH: 75px" width="75" onclick="csChkChgVal(false);"></td>
			<td align="right" width="180px">
				<input type="button" value="登録" id="button1" name="button1" style="width:65px" 
				 onclick="if(afChk()){if (confirm('複写登録を実行しますが、よろしいですか？')){frmUpd.submit();}};"></td>		
		</tr></table>
<%
	if clng(xMotoTenpo(2,0))=0 then
	'複写元が設定件数"0"件
		xMotoKensuHTML="<font color=red>0</font>"  
	else
		xMotoKensuHTML=xMotoTenpo(2,0)
	end if
%>
	<!-- 複写元 -->
	<table border="1" cellspacing="1" cellpadding="1" align="left" width="530px">
	<tr height="23px" bgcolor="<%=MASTER_TABLE_FIELD%>">
		<td nowrap colspan="4" bgcolor="<%=MASTER_TABLE_TITLE%>" align="center">
			<font color="white">複写元</font></td></tr>
	<tr height="23px" bgcolor="<%=MASTER_TABLE_FIELD%>">
		<td nowrap align="center" width="15%" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">店舗名</font></td>
		<td nowrap align="left" width="47%"><%=xMotoTenpo(1,0)%></td>
		<td nowrap align="center" width="19%" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">現行登録件数</font></td>
		<td nowrap align="center" width="19%"><%=xMotoKensuHTML%></td>
	</tr>

	<!-- 複写先 -->
	<tr height="23px" bgcolor="<%=MASTER_TABLE_FIELD%>">
		<td nowrap colspan="4" bgcolor="<%=MASTER_TABLE_TITLE%>" align="center">
			<font color="white">複写先</font></td></tr>
	<tr height="23px" bgcolor="<%=MASTER_TABLE_FIELD%>">
		<td nowrap align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">店舗コード</font></td>
		<td nowrap align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">店舗名</font></td>
		<td nowrap align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">現行登録件数</font></td>
		<td nowrap align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
			<font color="white">複写選択</font></td></tr>
	</table>
	</div>
	<div id="Layer_List" style="position:absolute;width:550px; height:78%; z-index:2;overflow: auto;z-index:0;left:17%; top:122px;">
	<table border="1" cellspacing="1" cellpadding="1" align="left" width="530px">
<%		
	for xLoopCnt=0 to ubound(xTaisyoTenpo,2) 
		if clng(xTaisyoTenpo(2,xLoopCnt))<>0 then
		'複写元が設定件数"0"件
			xSakiKensuHTML="<font color=red>" & xTaisyoTenpo(2,xLoopCnt) & "</font>"  
		else
			xSakiKensuHTML=xTaisyoTenpo(2,xLoopCnt)
		end if
%>
	<tr height="25px" bgcolor="<%=MASTER_TABLE_FIELD%>">
		<td nowrap align="right" width="15%"><%=xTaisyoTenpo(0,xLoopCnt)%></td>
		<td nowrap align="left" width="47%"><%=xTaisyoTenpo(1,xLoopCnt)%></td>
		<td nowrap align="center" width="19%"><%=xSakiKensuHTML%></td>
		<td nowrap align="center" width="19%">
			<input type="checkbox" name="chkcopy" value="<%=xTaisyoTenpo(0,xLoopCnt)%>"></td></tr>
<%
	next 
%>
	</table>
	</div>
	
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="selMotoTenpo" value="<%=apselMotoTenpo%>">
	</form>

<script Language="JavaScript">
<!--
function afChk(){
	//★★★★複写登録前チェック★★★★
	//複写先チェック
	var i;
	var to = <%=ubound(xTaisyoTenpo,2)%>;
	for(i=0; i<=to; i++){
		if(to == 0){
			if(frmUpd.chkcopy.checked == true){
				return true;
			}
		}else{
			if(frmUpd.chkcopy(i).checked == true){
				return true;
			}
		}
	}
	alert("複写先を選択してください");
	return false;
}
//-->
</script>

</body>
</html>
<%
end sub%>

<%
function afUpdData()
'************************************************************************
'*  関数名　　: afUpdData() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2007/03/13 Ver 001 版数を001とする  by 山村
'*	更新履歴　: 2008/03/25 Rev 8.3.25 取扱終了日入力機能追加 by 大庭
'************************************************************************
Dim xSql
Dim xUpdTenpo
Dim xLoopIdx
Dim xCnt
Dim xErr
Dim xErrDescription

	afUpdData=false

On error resume next

	xUpdTenpo = split(Request("chkcopy"),",")	'選択複写先配列の展開
		
	objConn.BeginTrans					'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	
	for xLoopIdx=0 to ubound(xUpdTenpo)

		'既存データのﾊﾞｯｸｱｯﾌﾟ
		xSql = "INSERT INTO MK_店舗仕入先選択 ("
		xSql = xSql & " 企業CD,仕入先CD,優先順位,OB表改ﾍﾟｰｼﾞ有無,OB表出力有無,自動検品区分,取引終了日,店舗CD,ﾕｰｻﾞID,更新日付,削除ﾕｰｻﾞID,削除日時)"
		'SELECT
		xSql = xSql & " SELECT 企業CD,仕入先CD,優先順位,OB表改ﾍﾟｰｼﾞ有無,OB表出力有無,自動検品区分,取引終了日,店舗CD,ﾕｰｻﾞID,更新日付"
		xSql = xSql & ",'" & Session("LogonID") & "','" & cfSetdatetime() & "'"
		xSql = xSql & " FROM M_店舗仕入先選択"
		xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd 
		xSql = xSql &   " AND 店舗CD = " & xUpdTenpo(xLoopIdx)
		objConn.execute xSql,xCnt
		if err<>0 then
			xErr=err.number
			xErrDescription=Replace(err.Description,"'","")
			call csOutputLogTxt(xErr, "afUpdData(copy.asp)" & xErrDescription ,"Error","gmf350")
			objconn.rollbackTrans			'ロールバック
			Call csInsLog(0,xSql,0,xErr,xErrDescription,FALSE)
			call asErrorHTML(SQL_NG)
			exit function
		end if
		
		'既存データの削除
		xSql = "DELETE FROM M_店舗仕入先選択"
		xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd 
		xSql = xSql & " AND 店舗CD=" & xUpdTenpo(xLoopIdx)
		objConn.execute xSql,xCnt
		
		if err<>0 then
			xErr=err.number
			xErrDescription=Replace(err.Description,"'","")
			call csOutputLogTxt(xErr, "afUpdData(copy.asp)" & xErrDescription, "Error","gmf350")
			objconn.rollbackTrans			'ロールバック
			Call csInsLog(0,xSql,0,xErr,xErrDescription,FALSE)
			call asErrorHTML(SQL_NG)
			exit function
		else
			Call csInsLog(0,xSql,xCnt,0,"",FALSE)
		end if

		'複写元データを複写先へ
		xSql = "INSERT INTO M_店舗仕入先選択 ("
		xSql = xSql & " 企業CD,仕入先CD,優先順位,OB表改ﾍﾟｰｼﾞ有無,OB表出力有無,自動検品区分,取引終了日,店舗CD,ﾕｰｻﾞID,更新日付)"
		'SELECT
		xSql = xSql & " SELECT 企業CD,仕入先CD,優先順位,0,0,自動検品区分,取引終了日"
		xSql = xSql & "," & xUpdTenpo(xLoopIdx) & ",'" & Session("LogonID") & "','" & cfSetdatetime() & "'"
		xSql = xSql & " FROM M_店舗仕入先選択"
		xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd 
		xSql = xSql &   " AND 店舗CD = " & apselMotoTenpo
		objConn.execute xSql,xCnt
		
		if err<>0 then
			xErr=err.number
			xErrDescription=Replace(err.Description,"'","")
			call csOutputLogTxt(xErr, "afUpdData(copy.asp)" & xErrDescription, "Error","gmf350")
			objconn.rollbackTrans			'ロールバック
			Call csInsLog(0,xSql,0,xErr,xErrDescription,FALSE)
			call asErrorHTML(SQL_NG)
			exit function
		else
			Call csInsLog(0,xSql,xCnt,0,"",FALSE)
		end if
	next

	objConn.CommitTrans					'ｺﾐｯﾄ
	call asErrorHTML(9)								
	
	afUpdData=true

end function
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラー＆終了時HTML文作成
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2007/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg  'エラーメッセージ
	
	'エラー分別
	select case cint(pErr)
	case 1
		xMsg = "複写先店舗がありませんでした"
	case 2
		xMsg = "複写元店舗が削除されています"
	case 9
		xMsg = "複写登録が終了しました"
	case else
		xMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
	end select
	'HTML作成
	
	%>
	
<body onload="">

	<form>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center">
		<font color="red"><strong><% = xMsg%><strong></font>
	</td></tr></table></center>
	</form>
	
</body>
</html>
<%
end sub%>