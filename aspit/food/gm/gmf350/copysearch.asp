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
'************************************************************************
%>
<HTML>
<HEAD><meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft FrontPage 4.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajCheck(){
	if (frmCopy.radCopyTo[0].checked){
		if (frmCopy.selToChiku.value=="") {
			alert("地区を選択してください");
			return false;}
	}
	else{
		if (frmCopy.selToGyotai.value=="") {
			alert("業態を選択してください");
			return false;}
	}
	return true;
}

function ajSettei(){
	if (frmCopy.radCopyTo[0].checked){
		idChikuNm.style.visibility="visible";
		idChikuNm.style.display="block";
		idChikuSel.style.visibility="visible";
		idChikuSel.style.display="block";
		idGyotaiNm.style.visibility="hidden";
		idGyotaiNm.style.display="none";
		idGyotaiSel.style.visibility="hidden";
		idGyotaiSel.style.display="none";
	}
	else{
		idGyotaiNm.style.visibility="visible";
		idGyotaiNm.style.display="block";
		idGyotaiSel.style.visibility="visible";
		idGyotaiSel.style.display="block";
		idChikuNm.style.visibility="hidden";
		idChikuNm.style.display="none";
		idChikuSel.style.visibility="hidden";
		idChikuSel.style.display="none";
	}
}
var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

//-->
</script>
<%
Dim aplngKigyoCd						'所属企業コード
Dim apstrTenpoDataTbl()					'店舗保存配列
Dim apintTenpoCnt						'店舗保存配列・件数
Dim apstrGyotaiDataTbl()				'業態保存配列
Dim aintGyotaiCnt						'業態保存配列・件数
Dim apstrChikuDataTbl()					'地区保存配列
Dim aintChikuCnt						'地区保存配列・件数
'Const CON_DEBUG="Debug"
Const CON_DEBUG=""

	call csOpenTenpoSubWin
	call main()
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
'*  更新履歴　: 2007/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	
	aplngKigyoCd = Session("wk_ComCD")

	'DB接続
	if Not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(copysearch.asp)" & err.Description, "Error","gmf350")
		exit sub
	end if
			
	'検索条件の店舗データ取得
	if Not (afGetTenpo()) then
		exit sub
	end if
	'検索条件の業態データ取得
	if Not (afGetGyotai()) then
		exit sub
	end if	
	'検索条件の地区データ取得
	if Not (afGetChiku()) then
		exit sub
	end if	
			
	call CopyHTML()

end sub

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql

	afGetTenpo= false
	
	'店舗マスタからデータ取得(企業側起動時)
	xSql = "SELECT 店舗CD,店舗名称"
	xSql = xSql & " FROM M_店舗" 
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd 
	xSql = xSql & " ORDER BY 店舗CD"
			
	select case cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpoDataTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(copysearch.asp)" & err.Description, "Error","gmf350")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(3)
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpo= true
	
End function

function afGetChiku()
'************************************************************************
'*  関数名　　: function afGetChiku() 
'*  版数　　　: 001
'*  機能概要　: 地区データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql

	afGetChiku= false
	
	'店舗マスタからデータ取得(企業側起動時)
	xSql = "SELECT 地区CD,地区名称"
	xSql = xSql & " FROM M_地区" 
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd 
	xSql = xSql & " ORDER BY 地区CD"
			
	select case cfMkArraySearchData(xSql,aintChikuCnt,apstrChikuDataTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetChiku(copysearch.asp)" & err.Description, "Error","gmf350")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	case SQL_SUCCESS
	end select
	
	afGetChiku= true
	
End function

function afGetGyotai()
'************************************************************************
'*  関数名　　: function afGetGyotai() 
'*  版数　　　: 001
'*  機能概要　: 業態データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql

	afGetGyotai= false
	
	'店舗マスタからデータ取得(企業側起動時)
	xSql = "SELECT 業態CD,業態名称"
	xSql = xSql & " FROM M_業態" 
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd 
	xSql = xSql & " ORDER BY 業態CD"
			
	select case cfMkArraySearchData(xSql,aintGyotaiCnt,apstrGyotaiDataTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetGyotai(copysearch.asp)" & err.Description, "Error","gmf350")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(2)
		exit function
	case SQL_SUCCESS
	end select
	
	afGetGyotai= true
	
End function

sub CopyHTML()
'************************************************************************
'*  関数名　　: Sub CopyHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<BODY onload="ajSettei();" onunload="asWindowChk();">

	<form action="copy.asp" method="POST" name="frmCopy" target="fraCopyMeisai" onsubmit="return false">
	<!--複写登録ヘッダ-->
	<table width="700px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>
	<tr height="25px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" nowrap>
			<font color="white">複写元店舗名</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap colspan="2">
			<select name="selMotoTenpo" style="WIDTH:100%">
			<%call csMakeList(apstrTenpoDataTbl,0,1,null,false,apintTenpoCnt)%>
			</select></td>
		<td NOWRAP WIDTH="100px" bgcolor="<% = MASTER_TABLE_FIELD %>"  align="center">
			<INPUT type="button" value="店舗検索" name="btnSearchTenpo" style="WIDTH: 90px" onclick="csOpenTenpoSubWin('frmCopy.selMotoTenpo',<%=aplngKigyoCd%>)"></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
			<input type="button" value="検　索" id=button1 name=button1 style="width:70px" onclick="if(ajCheck()){frmCopy.submit();}">
			&nbsp;&nbsp
			<input type="button" value="閉じる" id=reset1  name=reset1  style="width:70px" 
			 onclick="if (confirm('複写登録画面を終了します。よろしいですか？')==true){top.window.close();}">
		</td></tr>
	<tr height="25px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" nowrap>
			<font color="white">複写先絞込</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap>
			<input type="radio" value="0" name="radCopyTo" checked onclick="ajSettei();">地区
			<input type="radio" value="1" name="radCopyTo" onclick="ajSettei();">業態
		</td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="70px" nowrap id="idChikuNm">
			<font color="white">地区名</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap id="idChikuSel" colspan="2">
			<select name="selToChiku" style="WIDTH:100%" multiple size="4">
			<%call csMakeList(apstrChikuDataTbl,0,1,"NOSELECT",true,aintChikuCnt)%>
			</select></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="70px" nowrap id="idGyotaiNm">
			<font color="white">業態名</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" nowrap id="idGyotaiSel" colspan="2">
			<select name="selToGyotai" style="WIDTH:100%" multiple size="4">
			<%call csMakeList(apstrGyotaiDataTbl,0,1,"NOSELECT",true,aintGyotaiCnt)%>
			</select></td></tr>
	</table>
	</form>

</BODY>
</HTML>

<%
end sub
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
		xMsg = "業態マスタに必要なデータが存在しませんでした"
	case 2
		xMsg = "地区マスタに必要なデータが存在しませんでした"
	case 3
		xMsg = "店舗マスタに必要なデータが存在しませんでした"
	case else
		xMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
	end select
	'HTML作成
	
	%>
	
	<body>
	<form>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red" ><strong><% = xMsg%><strong></font>
	</td></tr></table></center>
	</form>
	</body>
	</html>
<%
end sub%>