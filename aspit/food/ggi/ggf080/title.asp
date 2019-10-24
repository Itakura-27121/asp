<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?^?C?g???d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2002/02/14 Ver 001 ?A???d001?A?・?e  by ???{
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
</head>

<%
	'食材検索共通画面
	call asOpenMenuSubWin()
    'JavaScript関数作成
    call cfFormatNumber()

%>

<body>
<table border="0" cellspacing="0" cellpadding="0" height="45px">
<tr>
	<td nowrap width="175px" valign="top">
	<!--タイトル画像-->
	<img src="images/ggf080.gif" WIDTH="180" HEIGHT="40">
	</td>
</tr>
</table>

<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	
<tr>
	<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" bgcolor="<% = GG_TABLE_FIELD %>" height="12px" nowrap>
		<% = Session("LogonID") %>
	</td>
</tr>
<tr>
	<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = GG_TABLE_FIELD %>" height="12px" nowrap>
		<% = Session("wk_ComName") %>
	</td>
</tr>
	<tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = GG_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("wk_BrcName") %></td></tr>
</table>

</body>
</html>

<% sub asOpenMenuSubWin()
'************************************************************************
'*  関数名　　: sub asOpenMenuSubWin()
'*  版数　　　: 001
'*  機能概要　: メニュー検索SUB WINDOW を OPEN する。
'*  JAVA引数　: apstrKaishibi	IN 仕入先開始日
'*  戻り値　　: 無し
'*  備考　　　:
'*  履歴    　: Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
%>
<script language="JavaScript">
<!--

var subWin

// Upd -S- Rev 13.7.9
//function asOpenMenuSubWin(apstrMenuKbn,apstrTenpoCd,apstrGyotaiCd,apstrProc,apstrHaikiDate){
function asOpenMenuSubWin(apstrMenuKbn,apstrTenpoCd,apstrGyotaiCd,apstrProc,apstrHaikiDate, apstrBumonCd){
// Upd -E- Rev 13.7.9
	var url	
	var option
	
	url = './subwin_menu/menu_serch.asp?cgstrMenuKbn=' + apstrMenuKbn
	url = url + '&cgstrTenpoCd=' + apstrTenpoCd   	
	url = url + '&cgstrGyotaiCd=' + apstrGyotaiCd   	
	url = url + '&cgstrProc=' + apstrProc	
	url = url + '&cgstrHaikiDate=' + apstrHaikiDate
// Add -S- Rev 13.7.9
	url = url + '&cgstrBumonCd=' + apstrBumonCd;
// Add -S- Rev 13.7.9
// Upd -S- Rev 13.7.9
//	option = 'width=350,height=550,'
	option = 'width=375,height=550,'
// Upd -E- Rev 13.7.9
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

//サブウィンドウから食材名表示 
// Upd -S- Rev 13.7.9
//function afMenuNmSet(apstrMenuCd,apstrMenuNm,apstrBaika,apstrGenka,apstrShinKyuKbn,apstrGyoTenKbn)
function afMenuNmSet(apstrMenuCd,apstrMenuNm,apstrBaika,apstrGenka,apstrShinKyuKbn,apstrGyoTenKbn, apintTenkaiFlg, apstrTanniNm)
// Upd -E- Rev 13.7.9
{
	var apintSyosuketa;
	var apstrNm;
	apstrNm = apstrMenuNm;

	parent.fraUpdate.document.frmNyuryoku.hidMenuCd.value = apstrMenuCd;
	//parent.fraUpdate.fntMenuNm.innerText = apstrNm.slice(0,12);
	parent.fraUpdate.fntMenuNm.innerText = apstrNm;

	//売価ｾｯﾄ（ﾒﾆｭｰ指定時のみ）
	if(parent.fraUpdate.document.frmNyuryoku.hidMenuKbn.value == 0){
		//売価	
		parent.fraUpdate.document.frmNyuryoku.hidBaika.value = apstrBaika;
		if (cfFormatNumber(parent.fraUpdate.document.frmNyuryoku.hidBaika,8,0)==false){
		    parent.fraUpdate.fntBaika.innerText = "0";
		}else{
			parent.fraUpdate.fntBaika.innerText = parent.fraUpdate.document.frmNyuryoku.hidBaika.value;
		}
		apintSyosuketa = 0;		
	}else{
// Upd -S- Rev 13.7.9
/*
		parent.fraUpdate.document.frmNyuryoku.hidBaika.value = "0";
		parent.fraUpdate.fntBaika.innerHTML = "&nbsp;";
*/
	parent.fraUpdate.fntTanniNm.innerHTML = apstrTanniNm;
	// Upd -E- Rev 13.7.9
		apintSyosuketa = 2;		
	}
	
	//原価	
	parent.fraUpdate.document.frmNyuryoku.hidGenka.value = apstrGenka;
    if (cfFormatNumber(parent.fraUpdate.document.frmNyuryoku.hidGenka,8,apintSyosuketa)==false){
        parent.fraUpdate.fntGenka.innerText = "0";
    }else{
    	parent.fraUpdate.fntGenka.innerText = parent.fraUpdate.document.frmNyuryoku.hidGenka.value;
    }
    	
// Add -S- Rev 13.7.9
	if (apintTenkaiFlg == 1){
		parent.fraUpdate.fncUpdateTanka(apstrMenuCd);
	}
// Add -E- Rev 13.7.9
	
	if (parent.fraUpdate.asChgHaikiSu(false)==false){
        parent.fraUpdate.document.frmNyuryoku.hidSuryo.focus();
		return true;
    }
    //新旧区分
	parent.fraUpdate.document.frmNyuryoku.hidShinKyuKbn.value = apstrShinKyuKbn;
	//業店区分
	parent.fraUpdate.document.frmNyuryoku.hidGyoTenKbn.value = apstrGyoTenKbn;
	return true;
}

//ウインドウを閉じる
function asSyokuzaiWindowChk()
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
end sub 
%>