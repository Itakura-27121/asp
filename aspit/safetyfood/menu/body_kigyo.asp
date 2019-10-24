<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../food/common/include.asp"-->

<HTML>
<HEAD>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="ss_subwin.css">
</HEAD>


<%
'変数宣言
	Dim agstrKigyoData()	'検索結果データ(企業・仕入先用)
	Dim aglngKigyoCnt		'検索データ総数(企業・仕入先用)
	Dim agstrTenpoData()	'検索結果データ(店舗・営業所用)
	Dim aglngTenpoCnt		'検索データ総数(店舗・営業所用)
	
	Dim agblnResultFlg      '検索結果フラグ
	Dim apintKigyo_From		'検索条件(FROM)
	Dim apintKigyo_To		'検索条件(TO)
	Dim apstrKigyo_Nm		'検索条件(名称)
	Dim apstrSQL			'SQL文格納変数
	
	Dim apstrJouiTitle		'ﾀｲﾄﾙ用変数
	Dim apstrKaiTitle		'ﾀｲﾄﾙ用変数
	
	Dim agstrKigyoData2()
	
	Call asMain()
	
%>

<%
Sub asMain()

	'検索条件設定
	if Request("txtFrom")="" then
		apintKigyo_From = 0
	else
		apintKigyo_From = clng(Request("txtFrom"))
	end if

	if Request("txtTo")="" then
		apintKigyo_To = 99999999
	else
		apintKigyo_To = clng(Request("txtTo"))
	end if
	
	if Request("txtKana")="" then
		apstrKigyo_Nm = ""
	else
		apstrKigyo_Nm = Request("txtKana")
	end if
	
	call asEditHTML()
	
end sub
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
'*  更新履歴　: 2001/04/16 Ver 001 版数を001とする  by 山村
'************************************************************************
	'HTML作成
	
		dim xTemp()
		dim xCnt
		dim xResult
		dim j
		
		apstrJouiTitle = "企業選択"
		
		'SQL文
		apstrSQL =  "SELECT M_企業.企業CD,M_企業.企業略称 " & _
					"FROM M_企業 " & _
					"WHERE M_企業.企業CD >= " & apintKigyo_From & " " & _
					"AND M_企業.企業CD <= " & apintKigyo_To

		if apstrKigyo_Nm <> "" then
			apstrSQL = apstrSQL & " and 企業略称 like '%" & apstrKigyo_Nm & "%'"
		end if
		apstrSQL = apstrSQL & " ORDER BY M_企業.企業CD"
		xResult = cfMkArraySearchData(apstrSQL,xCnt,xTemp,true)
		select case xResult 
		case SQL_SUCCESS
%>

<%
		end select
%>
		
	<SCRIPT Language="JavaScript">
	<!--
	//選択行のセット
	function asSetData(intValue,strValue){
	var apvalTenpo;
		//企業コード
		frmSearch.hidComCd.value=intValue;
		//企業名称
		frmSearch.hidComName.value=strValue;
		//frmSearch.action="default.asp"
		var strurl
		//strurl = "head.asp?hidKigyoType=1&hidComCd=" + intValue + "&hidComName=" + strValue 
		//parent.opener.parent.fraTop.location.href=strurl
		strurl = "default.asp?hidKigyoType=1&hidComCd=" + intValue + "&hidComName=" + strValue 
		parent.opener.parent.top.location.href=strurl
		//frmSearch.submit();
		//parent.opener.parent.fraTop.frmSearch.submit();
		//parent.opener.parent.fraTop.LogonName.innerText=
		parent.close();
	}
	//-->
	</script>
<%
	'検索結果データ表示
	call asKekkaTbl(apstrSQL,xStr)
%>
	</BODY>
	</HTML>
	
<%
end sub
%>

<%
Sub asKekkaTbl(apsqlJoui,apsqlKai)
'************************************************************************
'*  関数名　　: Sub KekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/16 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(apsqlJoui,aglngKigyoCnt,agstrKigyoData,true)
	select case agblnResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asDisplayMsg(1)
		exit sub
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDisplayMsg(2)
		exit sub
	case SQL_NG
	'DBエラー時の処理
		call asDisplayMsg(99)		
		exit sub
	end select   

	call csChgSecondListValue
	
	call csMoveArray(agstrKigyoData,cgintFirst)						'配列セット(企業)

	%>
	<BODY onload="">

	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
	bordercolor=black bordercolordark=gray bordercolorlight=dimgray>
	<form name="frmSearch" method="post" action="body_kigyo.asp" target="_parent">
	<TR ALIGN="center">
		<td width="10%" valign=center align=center bgcolor=tomato><FONT color=white><%=apstrJouiTitle%></FONT></td> 
		<TD NOWRAP bgcolor=lemonchiffon width=90%>
		<select name="selComCD" size="10" style="width:100%" 
		onchange="" onclick="asSetData(this.value,this[this.selectedIndex].text);
		//parent.opener.parent.fraTop.LogonName.innerText=this[this.selectedIndex].text">
<%
		call csMakeList(agstrKigyoData,0,1,agstrKigyoData(0,0),false,aglngKigyoCnt)
%>
		</select>
		<input name="hidComCd" type="hidden">
		<input name="hidComName" type="hidden">
		<input name="hidKigyoType" type="hidden" value="1">
		</td></tr>
	</form>
	</TABLE>
	<%
end sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	

%>
<body>
	<center>
	<strong><font color="red"><%=apstrMsg%></font></strong>
	</center>
</body>
</html>
<%
	
end sub
%>
