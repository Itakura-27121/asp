<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: M_企業食材のデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/02 Ver 001 版数を001とする  by 林田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
	Dim agstrSql			'SQL文字列
	Dim agstrButtonNm		'フォームボタン名(value)
	Dim agstrSiireKBN		'仕入区分
	Dim agstrKeihiKBN		'経費区分
	Dim agstrHanseihin		'半製品区分
	Dim aglngKyuSiire		'旧仕入先コード
	Dim aglngSinSiire		'新仕入先コード
	Dim aglngTyubunruiCd	'中分類コード(選択なしのときは0に変換する)
	Dim aglngDaibunruiCd	'中分類コード(選択なしのときは0に変換する)
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

/*********検索実行後のコマンド画面の変更処理(検索データ無し)*************/
function CommandRedrawNone2(aplngHyojiKensu,apstrProgID,apstrTankaFlg)
{
	if (apstrProgID=='GMF220'){
		parent.fraCommand.location.href="command.asp?hidCommandPhase=2&selHyoujiList=" + aplngHyojiKensu;
	}else if (apstrProgID=='GMF480'){
		parent.fraCommand.location.href="../gmf480/command_input.asp?hidProcFlg=0&hidCommandPhase=1";
	}else{
		parent.fraCommand.location.href="../gmf430/command.asp?hidCommandPhase=1&selHyoujiList=" + aplngHyojiKensu + "&hdnTankaFlg=" + apstrTankaFlg;
	}
}

-->
</SCRIPT>

<%

	'メイン
	call Main
	
Sub Main()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'****************************************
	'	仕入区分・経費区分・消費税区分セット
	'****************************************
	
	'半製品区分
	'食材のみに変更
'		if Request("selHanseihin") = "0" then
			agstrHanseihin = "食材"
'		else
'			agstrHanseihin = "半製品"
'		end if
	'仕入区分
		if Request("selSiireKBN") = "0" then
			agstrSiireKBN = "仕入"
		else
			agstrSiireKBN = "本部出庫"
		end if
	'経費区分
		if Request("selKeihiKBN") = "0" then
			agstrKeihiKBN = "仕入"
		else
			agstrKeihiKBN = "消耗品"
		end if
	
		if Request("selKyuSiiresaki") = "" then
			aglngKyuSiire = Request("hdnKyuSiire")
		else
			aglngKyuSiire = Request("selKyuSiiresaki")
		end if

		if Request("selSinSiiresaki") = "" then
			aglngSinSiire = Request("hdnSinSiire")
		else
			aglngSinSiire = Request("selSinSiiresaki")
		end if
	
		'NOSELECTのときは0を入れる
		if Request("selDaibunrui") = "NOSELECT" then
			aglngDaibunruiCd = 0
		else
			aglngDaibunruiCd = Request("selDaibunrui")
		end if
		'NOSELECTのときは0を入れる
		if Request("selTyubunrui") = "NOSELECT" then
			aglngTyubunruiCd = 0
		else
			aglngTyubunruiCd = Request("selTyubunrui")
		end if
		
	Select case Request("hidPhase")
	case 2
	'削除
	agstrButtonNm = "削除"
	case 3
	'更新
	agstrButtonNm = "更新"
	case 4
	'登録
	agstrButtonNm = "登録"
	End select
	%>
	<body onload="CommandRedrawNone2(<%=Request("selHyoujiList")%>,'<%=Request("hdnprogID")%>','<%=Request("hdnTankaFlg")%>');">
	<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
	<p align="center">
	
	<%Select case Request("hidPhase")
	case 2
	'削除
		'データチェック
		if not afKoushinChk(1) then exit sub
		call asbuttonHTML
		%>
			<p><center><font color="red">以下の内容を削除しますか？</font></center>
		<%
		
		call asEditHTML
	case 3
	'更新
		'データチェック
		if not afKoushinChk(2) then exit sub
		call asbuttonHTML
		%>
			<p><center><font color="red">以下の内容で更新しますか？</font></center>
		<%
		
		call asEditHTML
	case 4
	'登録
		'データチェック
		if not afKoushinChk(3) then exit sub
		call asbuttonHTML
		%>
			<p><center><font color="red">以下の内容で登録しますか？</font></center>
		<%
		
		call asEditHTML
	End select
End sub
%>
<%
sub asbuttonHTML()
'************************************************************************
'*  関数名　　: asbuttonHTML
'*  版数　　　: 001
'*  機能概要　: 確認画面のbuttonHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/05/09 Ver 001 版数を001とする  by みやぎ
'************************************************************************
%>
<table align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
	<td align=center>
	  	<input type="button" value="<% = agstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 100px"
	  		   onclick= "frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;
	  				  frmKoushin.submit();" 
	  	       id=button1 name=button1>
	</td>	  
	<td align=center>
	  	<input type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" 
	  		   onclick= "frmKoushin.hidPhase.value=5;
	  					 frmKoushin.submit();" 
	  		   id="button2" name="button2">
	</td>
	</table>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
<%
end sub
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 確認画面のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 林田
'************************************************************************

	Dim agblnResultFlg      '検索結果フラグ
	Dim xTemp

	'HTML作成
%>
	  <center>
	  <table border="1" width="500px" height="26px" cellspacing="1" align=center
		bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	
	  
		<!--企業食材コード-->
	    <tr>
	      <td width="22%" align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">企業食材コード</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpace(Request("hdnSyokuzaiCd"))%>
			</label>
		  </td>
	    </tr>
	  
		<!--企業食材名称-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">企業食材名称</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpace(Request("txtSyokuzaiNM"))%>
			</label>
		  </td>
	    </tr>
	  
		<!--企業食材カナ名称-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">企業食材カナ名称</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpace(Request("txtSyokuzaiKanaNM"))%>
			</label>
		  </td>
	    </tr>
	  
		<!--半製品区分-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">半製品区分</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpace(agstrHanseihin)%>
			</label>
		  </td>
	    </tr>
	  
		<!--規格-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">規格</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpace(Request("hdnKikaku"))%>
			</label>
		  </td>
	    </tr>
	  
		<!--規格カナ名称-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">規格カナ名称</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpace(Request("hdnKikakuKana"))%>
			</label>
		  </td>
	    </tr>
	  
		<!--取扱開始日-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">取扱開始日</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%=cfSetSpaceDate(Request("hdnKaishiYMD"))%>
		  </td>
	    </tr>
	  
		<!--取扱終了日-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">取扱終了日</font>
		  </td>
	      <td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%=cfSetSpaceDate(Request("hdnSyuryoYMD"))%>
		  </td>
	    </tr>
	  
		<!--大分類-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">大分類</font>
		  </td>
		  <td noWrap HEIGHT="26px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<label><%=cfSetSpace(Request("hdnDaibunruiNM"))%>
			</label>
	    </tr>
	  
		<!--中分類-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">中分類</font>
		  </td>
		  <td noWrap HEIGHT="26px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<label><%=cfSetSpace(Request("hdnTyubunruiNM"))%>
			</label>
	    </tr>
	  
		<!--配送部門-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">配送部門</font>
		  </td>
		  <td noWrap HEIGHT="26px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<label><%=cfSetSpace(Request("hdnHaisoBumonNM"))%>
			</label>
	    </tr>
	  
		<!--単位名称-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">調理単位</font>
		  </td>
		  <td noWrap HEIGHT="26px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<label><%=cfSetSpace(Request("hdnTanniNM"))%>
			</label>
	    </tr>
	  
		<!--調理倍率-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">調理倍率</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Formatnumber(cfSetZero(Request("txtBairitu")),3,-1)%>
			</label>
		  </td>
	    </tr>
	  
		<!--廃棄率-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">廃棄率</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Formatnumber(cfSetZero(Request("txtHaiki")),1,-1)%>
			</label>
		  </td>
	    </tr>
	  
		<!--仕入区分-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">仕入区分</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpace(agstrSiireKBN)%>
			</label>
		  </td>
	    </tr>
	  
		<!--経費区分-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">経費区分</font>
		  </td>
	      <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpace(agstrKeihiKBN)%>
			</label>
		  </td>
	    </tr>
	  
		<!--棚番-->
	    <tr>
	      <td align="left" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>>
			<font color="white">棚番</font>
		  </td>
		  <td noWrap HEIGHT="26px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<label><%=cfSetSpace(Request("hdnTanabanNM"))%>
			</label>
		  </td>
	    </tr>
	  </table>
	  </div>
	  <P>
	  
<% if Request("hdnHaisoBumonNM") <> "選択なし" then %>

	<table WIDTH='500px' ALIGN='center' BORDER='1' CELLSPACING='1' CELLPADDING='2' 
		bordercolor='<% = MASTER_TABLE_BORDERCOLOR %>' 
		bordercolordark='<% = MASTER_TABLE_BORDERCOLORDARK %>' 
		bordercolorlight='<% = MASTER_TABLE_BORDERCOLORLIGHT %>'>
		
		<tr height='26px'>
			<td bgcolor='<% = MASTER_TABLE_TITLE %>' align='center' COLSPAN='4'>
				<font color='white'>本部発注情報</font>
			</td>
		</tr>
		
		<tr height='26px'>
			<td width='22%' bgcolor='<% = MASTER_TABLE_TITLE %>'>
				<font color='white'>在庫単位</font>
			</td>
			<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>
				<label><%=cfSetSpace(Request("hdnZaikoNM"))%>
				</label>
			</td>
		</tr>
		
		<tr height='26px'>
			<td bgcolor='<% = MASTER_TABLE_TITLE %>'>
				<font color='white'>発注単位</font>
			</td>
			<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>
				<label><%=cfSetSpace(Request("hdnHattyuNM"))%>
				</label>
			</td>
		</tr>
		
		<tr height='26px'>
			<td bgcolor='<% = MASTER_TABLE_TITLE %>'>
				<font color='white'>入数</font>
			</td>
			<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>
				<label><%=Formatnumber(cfSetZero(Request("txtIrisu")),3,-1)%>
				</label>
			</td>
		</tr>
		
		<tr height='26px'>
			<td bgcolor='<% = MASTER_TABLE_TITLE %>'>
				<font color='white'>振替単価</font>
			</td>
			<td noWrap bgcolor='<% = MASTER_TABLE_FIELD %>'>
				<label><%=Formatnumber(cfSetZero(Request("txtHurikae")),2,-1)%>
				</label>
			</td>
		</tr>
		
	</table>
	<P>

<% end if %>

	  <table border="1" width="500px" height="1" cellspacing="1" align=center>
	    <tr>
	      <td width="23%" bgcolor="<% = MASTER_TABLE_TITLE %>" height="26px">　</td>
	      <td width="40%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px" colspan="2">
			<font color="white">現状</font>
		  </td>
	      <td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px" colspan="2">
			<font color="white">変更後</font>
		  </td>
	    </tr>
	  
		<!--仕入先-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">仕入先</font>
		  </td>
		  <td align="left" height="26" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpace(Request("hdnGSiiresekiNM"))%>
			</label>
		  </td>
          <td align="left" height="26" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpace(Request("hdnHSiiresekiNM"))%>
			</label>
		  </td>
	    </tr>
	  
		<!--業者食材-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材</font>
		  </td>
		  <td align="left" height="26" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpace(Request("hdnGGyosyaNM"))%>
			</label>
		  </td>
          <td align="left" height="26" colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpace(Request("hdnHGyosyaNM"))%>
			</label>
		  </td>
	    </tr>
	    <tr>
	      <td width="20%" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">企業食材名称</font></td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" height="26px" colspan="2">
			<font id="idgKigyosyokuzaiNm"><%=cfSetSpace(Request("hdnKigyoSyokuzaiNm"))%></font>
		  </td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" height="26px" colspan="2">
			<font id="idgNewKigyosyokuzaiNm"><%=cfSetSpace(Request("hdnNewKigyoSyokuzaiNm"))%></font>
		  </td>
		</tr>
	    <tr>
	      <td width="20%" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">企業食材ｶﾅ名称</font></td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" height="26px" colspan="2">
			<font id="idgKigyosyokuzaikanaNm"><%=cfSetSpace(Request("hdnKigyoSyokuzaiKanaNm"))%></font>
		  </td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" height="26px" colspan="2">
			<font id="idgNewKigyosyokuzaikanaNm"><%=cfSetSpace(Request("hdnNewKigyoSyokuzaiKanaNm"))%></font>
		  </td>
		</tr>
	    <tr>
	      <td width="20%" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">大分類</font></td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" height="26px" colspan="2">
			<font id="idgDaibunrui"><%=cfSetSpace(Request("hdnGDaibunruiNm"))%></font>
		  </td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" height="26px" colspan="2">
			<font id="idgNewDaibunrui"><%=cfSetSpace(Request("hdnNewGDaibunruiNm"))%></font>
		  </td>
		</tr>
	    <tr>
	      <td width="20%" height="26px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">中分類</font></td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" height="26px" colspan="2">
			<font id="idgChubunrui"><%=cfSetSpace(Request("hdnGChubunruiNm"))%></font>
		  </td>
	      <td width="17%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" height="26px" colspan="2">
			<font id="idgNewChubunrui"><%=cfSetSpace(Request("hdnNewGChubunruiNm"))%></font>
		  </td>
		</tr>
	  
		<!--新仕入先開始日-->
	    <tr>
	      <td align="left" height="23" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新仕入先開始日</font>
		  </td>
		</center>
	      <td align="left" height="23" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="4">
	        <p align="left">
				<label><%=cfSetSpaceDate(Request("hdnSinSiireYMD"))%>
				</label>
	        </p>
	    </td>
	    </tr>
	    
	  <center>
	    <tr>
	      <td width="23%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="22px">　</td>
	      <td width="19%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
			<font color="white">企業</font>
		  </td>
	      <td width="19%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
			<font color="white">業者</font>
		  </td>
	      <td width="19%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
			<font color="white">企業</font>
		  </td>
	      <td bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
			<font color="white">業者</font>
		  </td>
	    </tr>
	  
		<!--新単価開始日-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
	      <font color="white">新単価開始日</font></td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<label><%=cfSetSpaceDate(Request("hdnGKSinTanka"))%>
				</label>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<label><%=cfSetSpaceDate(Request("hdnGSinTanka"))%>
				</label>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<label><%=cfSetSpaceDate(Request("hdnHKSinTanka"))%>
				</label>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<label><%=cfSetSpaceDate(Request("hdnHSinTanka"))%>
				</label>
		  </td>
	    </tr>
	  
		<!--本部売価-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">本部売価</font>
			</td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Formatnumber(cfSetZero(Request("hdnKGHBaika")),2,-1,0,-1)%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnGGHBaika")%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpaceBaika(Request("hdnKHHBaika"))%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnGHHBaika")%>
			</label>
		  </td>
	    </tr>
	  
		<!--本部新単価-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">本部新売価</font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Formatnumber(cfSetZero(Request("hdnKGHSinBaika")),2,-1,0,-1)%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnGGHSinBaika")%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpaceBaika(Request("hdnKHHSinBaika"))%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnGHHSinBaika")%>
			</label>
		  </td>
	    </tr>
	  
		<!--店舗売価-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗売価</font>
			</td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Formatnumber(cfSetZero(Request("hdnKGTBaika")),2,-1,0,-1)%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnGGTBaika")%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpaceBaika(Request("hdnKHTBaika"))%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnGHTBaika")%>
			</label>
		  </td>
	    </tr>
	  
		<!--店舗新売価-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗新売価</font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Formatnumber(cfSetZero(Request("hdnKGTSinBaika")),2,-1,0,-1)%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnGGTSinBaika")%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpaceBaika(Request("hdnKHTSinBaika"))%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnGHTSinBaika")%>
			</label>
		  </td>
	    </tr>
	  
		<!--前回新単価開始日-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回新単価開始日</font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpaceDate(Request("hdnKGZSinTankaYMD"))%>
			</label>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpaceDate(Request("hdnGGZSinTankaYMD"))%>
			</label>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpaceDate(Request("hdnKHZSinTankaYMD"))%>
			</label>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=cfSetSpaceDate(Request("hdnGHZSinTankaYMD"))%>
			</label>
		  </td>
	    </tr>
	  
		<!--前回本部売価-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回本部売価</font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnKGHZBaika")%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnGGHZBaika")%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnKHHZBaika")%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnGHHZBaika")%>
			</label>
		  </td>
	    </tr>
	  
		<!--前回本部新売価-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回本部新売価</font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnKGHZSinBaika")%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnGGHZSinBaika")%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnKHHZSinBaika")%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnGHHZSinBaika")%>
			</label>
		  </td>
	    </tr>
	  
		<!--前回店舗売価-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回店舗売価</font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnKGTZBaika")%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnGGTZBaika")%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnKHTZBaika")%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnGHTZBaika")%>
			</label>
		  </td>
	    </tr>
	  
		<!--前回店舗新売価-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回店舗新売価</font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnKGTZSinBaika")%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnGGTZSinBaika")%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnKHTZSinBaika")%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=Request("hdnGHTZSinBaika")%>
			</label>
		  </td>
	    </tr>
	  
		<!--単価単位コード-->
	    <tr>
	      <td width="23%" align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">単価単位コード</font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hdnKGTanka" value="<%=Request("hdnKGTanka")%>">
			<label><%=cfSetSpace(Request("hdnKGTanka"))%>
			</label>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hdnGTanka" value="<%=Request("hdnGTanka")%>">
			<label><%=cfSetSpace(Request("hdnGTanka"))%>
			</label>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hdnKHTanka" value="<%=Request("hdnKHTanka")%>">
			<label><%=cfSetSpace(Request("hdnKHTanka"))%>
			</label>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hdnHTanka" value="<%=Request("hdnHTanka")%>">
			<label><%=cfSetSpace(Request("hdnHTanka"))%>
			</label>
		  </td>
	    </tr>
	  
		<!--発注単位コード-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注単位コード</font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hdnKGHattyu" value="<%=Request("hdnKGHattyu")%>">
			<label><%=cfSetSpace(Request("hdnKGHattyu"))%>
			</label>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hdnGHattyu" value="<%=Request("hdnGHattyu")%>">
			<label><%=cfSetSpace(Request("hdnGHattyu"))%>
			</label>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hdnKHHattyu" value="<%=Request("hdnKHHattyu")%>">
			<label><%=cfSetSpace(Request("hdnKHHattyu"))%>
			</label>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hdnHHattyu" value="<%=Request("hdnHHattyu")%>">
			<label><%=cfSetSpace(Request("hdnHHattyu"))%>
			</label>
		  </td>
	    </tr>
	  
		<!--発注入数-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注入数</font>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hdnKGIrisu" value="<%=ccur(cfSetZero(Request("txtKGIrisu")))%>">
			<label><%=Formatnumber(cfSetZero(Request("txtKGIrisu")),3,-1,0,-1)%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hdnGIrisu" value="<%=ccur(cfSetZero(Request("hdnGIrisu")))%>">
			<label><%=Request("hdnGIrisu")%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hdnKHIrisu" value="<%=ccur(cfSetZero(Request("txtKHIrisu")))%>">
			<label><%=Formatnumber(cfSetZero(Request("txtKHIrisu")),3,-1,0,-1)%>
			</label>
		  </td>
	      <td align="right" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hdnHIrisu" value="<%=ccur(cfSetZero(Request("hdnHIrisu")))%>">
			<label><%=Request("hdnHIrisu")%>
			</label>
		  </td>
	    </tr>
	  
		<!--消費税区分-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">消費税区分</font>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hdnKGSyohizei" value="<%=Request("hdnKGSyohizei")%>">
			<label><%=cfSetSpace(Request("hdnKGSyohizei"))%>
			</label>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hdnGSyohizei" value="<%=Request("hdnGSyohizei")%>">
			<label><%=cfSetSpace(Request("hdnGSyohizei"))%>
			</label>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hdnKHSyohizei" value="<%=Request("hdnKHSyohizei")%>">
			<label><%=cfSetSpace(Request("hdnKHSyohizei"))%>
			</label>
		  </td>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hdnHSyohizei" value="<%=Request("hdnHSyohizei")%>">
			<label><%=cfSetSpace(Request("hdnHSyohizei"))%>
			</label>
		  </td>
	    </tr>
		<!--諸口区分-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">諸口区分</font>
		  </td>
<%	
	if Request("hdnGSyokuti")="1" then
		xTemp="諸口"
	else
		xTemp="　"
	end if	%>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<label><%=xTemp%>
			</label>
		  </td>
<%	
	if Request("hdnHSyokuti")="1" then
		xTemp="諸口"
	else
		xTemp="　"
	end if	%>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<label><%=xTemp%>
			</label>
		  </td>
	    </tr>
		<!--相場品区分-->
	    <tr>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">相場品区分</font>
		  </td>
<%	if Request("hdnGSyokuti")="1" then
		xTemp="　"
	else
		select case Request("hdnKOSoubahin")
		case "1"
			xTemp="相場品(通常)"
		case "2"
			xTemp="相場品"
		case else
			xTemp="　"
		end select
	end if	%>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=xTemp%>
			</label>
		  </td>
<%	if Request("hdnGSyokuti")="1" then
		xTemp="　"
	else
		select case Request("hdnGSoubahin")
		case "1"
			xTemp="相場品(通常)"
		case "2"
			xTemp="相場品"
		case else
			xTemp="　"
		end select
	end if	%>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=xTemp%>
			</label>
		  </td>
<%	if Request("hdnHSyokuti")="1" then
		xTemp="　"
	else
		select case Request("hdnKNSoubahin")
		case "1"
			xTemp="相場品(通常)"
		case "2"
			xTemp="相場品"
		case else
			xTemp="　"
		end select
	end if	%>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=xTemp%>
			</label>
		  </td>
<%	if Request("hdnHSyokuti")="1" then
		xTemp="　"
	else
		select case Request("hdnHSoubahin")
		case "1"
			xTemp="相場品(通常)"
		case "2"
			xTemp="相場品"
		case else
			xTemp="　"
		end select
	end if	%>
	      <td align="left" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<label><%=xTemp%>
			</label>
		  </td>
	    </tr>
	  </table>

	<p align="center">
	<table align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
	  <td align=center>
			<input type="button" value="<% = agstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 100px"
				   onclick= "frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;
						  frmKoushin.submit();" 
			       id=button1 name=button1>
	  </td>	  
	  <td align=center>
			<input type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" 
				   onclick= "frmKoushin.hidPhase.value=5;
							 frmKoushin.submit();" 
				   id="button2" name="button2">
	  </td>
	</table>
	</p>                

	  <INPUT type="hidden" name="hidPhase">

	  <INPUT type="hidden" name="hdnSyokuzaiCd"   value="<%=Request("hdnSyokuzaiCd")%>">
	  <INPUT type="hidden" name="hdnSyokuzaiNM"   value="<%=Request("txtSyokuzaiNM")%>">
	  <INPUT type="hidden" name="hdnSyokuzaiKana" value="<%=Request("txtSyokuzaiKanaNM")%>">
	  <INPUT type="hidden" name="hdnHanseihin"    value="1">
<!--	  <INPUT type="hidden" name="hdnHanseihin"    value="<%=Request("selHanseihin")%>">-->
	  <INPUT type="hidden" name="hdnDaibunrui"    value="<%=aglngDaibunruiCd%>">
	  <INPUT type="hidden" name="hdnTyuBunrui"    value="<%=aglngTyubunruiCd%>">
	  <INPUT type="hidden" name="hdnHaisoBumon"   value="<%=Request("selHaisoBumon")%>">
	  <INPUT type="hidden" name="hdnTani"         value="<%=Request("selTani")%>">
	  <INPUT type="hidden" name="hdnBairitu"      value="<%=Request("txtBairitu")%>">
	  <INPUT type="hidden" name="hdnHaiki"        value="<%=Request("txtHaiki")%>">
	  <INPUT type="hidden" name="hdnSiireKBN"     value="<%=Request("selSiireKBN")%>">
	  <INPUT type="hidden" name="hdnKeihiKBN"     value="<%=Request("selKeihiKBN")%>">
	  <INPUT type="hidden" name="hdnTanaban"      value="<%=Request("selTanaban")%>">
	
	  <INPUT type="hidden" name="hdnKyuSiire"     value="<%=aglngKyuSiire%>">
	  <INPUT type="hidden" name="hdnSinSiire"     value="<%=aglngSinSiire%>">
	  <INPUT type="hidden" name="hdnGGyosyaCD"    value="<%=Request("hdnGGyosyaCD")%>">
<%	if Request("hdnHGyosyaCD")="0" then
		xTemp=""
	else
		xTemp=Request("hdnHGyosyaCD")
	end if%>
	  <INPUT type="hidden" name="hdnHGyosyaCD"    value="<%=xTemp%>">
	  <INPUT type="hidden" name="hdnGGyosyaNM"    value="<%=Request("hdnGGyosyaNM")%>">
	  <INPUT type="hidden" name="hdnHGyosyaNM"    value="<%=Request("hdnHGyosyaNM")%>">

	  <INPUT type="hidden" name="hdnSinSiireYMD"  value="<%=Request("hdnSinSiireYMD")%>">

	  <!--	新単価開始日	-->
	  <INPUT type="hidden" name="hdnGKSinTanka"   value="<%=Request("hdnGKSinTanka")%>">
	  <INPUT type="hidden" name="hdnGSinTanka"    value="<%=Request("hdnGSinTanka")%>">
<%	if Request("hdnHGyosyaCD")="0" then
		xTemp="9999/99/99"
	else
		xTemp=Request("hdnHKSinTanka")
	end if%>
	  <INPUT type="hidden" name="hdnHKSinTanka"   value="<%=xTemp%>">
	  <INPUT type="hidden" name="hdnHSinTanka"    value="<%=Request("hdnHSinTanka")%>">

	  <!--	本部売価		-->
	  <INPUT type="hidden" name="hdnKGHBaika"     value="<%=Request("hdnKGHBaika")%>">
	  <INPUT type="hidden" name="hdnGGHBaika"     value="<%=Request("hdnGGHBaika")%>">
	  <INPUT type="hidden" name="hdnKHHBaika"     value="<%=Request("hdnKHHBaika")%>">
	  <INPUT type="hidden" name="hdnGHHBaika"     value="<%=Request("hdnGHHBaika")%>">
	  <!--	本部新売価		-->
	  <INPUT type="hidden" name="hdnKGHSinBaika"  value="<%=Request("hdnKGHSinBaika")%>">
	  <INPUT type="hidden" name="hdnGGHSinBaika"  value="<%=Request("hdnGGHSinBaika")%>">
	  <INPUT type="hidden" name="hdnKHHSinBaika"  value="<%=Request("hdnKHHSinBaika")%>">
	  <INPUT type="hidden" name="hdnGHHSinBaika"  value="<%=Request("hdnGHHSinBaika")%>">
	  <!--	店舗売価		-->
	  <INPUT type="hidden" name="hdnKGTBaika"     value="<%=Request("hdnKGTBaika")%>">
	  <INPUT type="hidden" name="hdnGGTBaika"     value="<%=Request("hdnGGTBaika")%>">
	  <INPUT type="hidden" name="hdnKHTBaika"     value="<%=Request("hdnKHTBaika")%>">
	  <INPUT type="hidden" name="hdnGHTBaika"     value="<%=Request("hdnGHTBaika")%>">
	  <!--	店舗新売価		-->
	  <INPUT type="hidden" name="hdnKGTSinBaika"  value="<%=Request("hdnKGTSinBaika")%>">
	  <INPUT type="hidden" name="hdnGGTSinBaika"  value="<%=Request("hdnGGTSinBaika")%>">
	  <INPUT type="hidden" name="hdnKHTSinBaika"  value="<%=Request("hdnKHTSinBaika")%>">
	  <INPUT type="hidden" name="hdnGHTSinBaika"  value="<%=Request("hdnGHTSinBaika")%>">

	  <INPUT type="hidden" name="hdnGSyokuti"    value="<%=Request("hdnGSyokuti")%>">
	  <INPUT type="hidden" name="hdnHSyokuti"    value="<%=Request("hdnHSyokuti")%>">
	  <INPUT type="hidden" name="hdnKOSoubahin"    value="<%=Request("hdnKOSoubahin")%>">
	  <INPUT type="hidden" name="hdnGSoubahin"    value="<%=Request("hdnGSoubahin")%>">
	  <INPUT type="hidden" name="hdnKNSoubahin"    value="<%=Request("hdnKNSoubahin")%>">
	  <INPUT type="hidden" name="hdnHSoubahin"    value="<%=Request("hdnHSoubahin")%>">

	  <INPUT type="hidden" name="selKGTanka"   value="<%=Request("selKGTanka")%>">
	  <INPUT type="hidden" name="selKGHattyu"    value="<%=Request("selKGHattyu")%>">
	  <INPUT type="hidden" name="selKGSyohizei"   value="<%=Request("selKGSyohizei")%>">
	  <INPUT type="hidden" name="txtKGIrisu"    value="<%=Formatnumber(cfSetZero(Request("txtKGIrisu")),3,-1,0,-1)%>">
	  <INPUT type="hidden" name="selKHTanka"   value="<%=Request("selKHTanka")%>">
	  <INPUT type="hidden" name="selKHHattyu"    value="<%=Request("selKHHattyu")%>">
	  <INPUT type="hidden" name="selKHSyohizei"   value="<%=Request("selKHSyohizei")%>">
	  <INPUT type="hidden" name="txtKHIrisu"    value="<%=Formatnumber(cfSetZero(Request("txtKHIrisu")),3,-1,0,-1)%>">

	  <INPUT type="hidden" name="selHyoujiList"	  value="<%=Request("selHyoujiList")%>">
	  <INPUT type="hidden" name="hidKousin"       value="<%=Request("hidKousin")%>">

	  <!--食材ID-->
	  <INPUT type="hidden" name="hdnID" value="<%=Request("hdnID")%>">

	  <INPUT type="hidden" name="hdnKyuID" value="<%=Request("hdnKyuID")%>">
	  <INPUT type="hidden" name="hdnSinID" value="<%=Request("hdnSinID")%>">

	  <!--在庫単位-->
	  <input type="hidden" name="hdnZaiko"      value="<%=Request("selZaiko")%>">
	  <!--発注単位-->
	  <input type="hidden" name="hdnHattyu"     value="<%=Request("selHattyu")%>">

	  <input type="hidden" name="hdnHonbuIrisu" value="<%=Request("txtIrisu")%>">
	  <input type="hidden" name="hdnHurikae"    value="<%=Request("txtHurikae")%>">
	  
	  <input type="hidden" name="hdnprogID" value=<%=Request("hdnprogID")%>>
	  <input type="hidden" name="hdnTankaFlg" value="<%=Request("hdnTankaFlg")%>">

	  <input type="hidden" name="hdnKigyoSyokuzaiNm" value="<%=Request("hdnKigyoSyokuzaiNm")%>">
	  <input type="hidden" name="hdnNewKigyoSyokuzaiNm" value="<%=Request("hdnNewKigyoSyokuzaiNm")%>">
	  <input type="hidden" name="hdnKigyoSyokuzaiKanaNm" value="<%=Request("hdnKigyoSyokuzaiKanaNm")%>">
	  <input type="hidden" name="hdnNewKigyoSyokuzaiKanaNm" value="<%=Request("hdnNewKigyoSyokuzaiKanaNm")%>">
	  <input type="hidden" name="hdnGDaibunruiCd" value="<%=cfSetZero(Request("hdnGDaibunruiCd"))%>">
	  <input type="hidden" name="hdnGChubunruiCd" value="<%=cfSetZero(Request("hdnGChubunruiCd"))%>">
	  <input type="hidden" name="hdnNewGDaibunruiCd" value="<%=cfSetZero(Request("hdnNewGDaibunruiCd"))%>">
	  <input type="hidden" name="hdnNewGChubunruiCd" value="<%=cfSetZero(Request("hdnNewGChubunruiCd"))%>">

	</form>
	</body>
	</html>
<%
End sub
%>

<%
function afKoushinChk(apintFlg)
'************************************************************************
'*  関数名　　: afKoushinChk
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: apintFlg(IN):登録・更新・削除モード
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 林田
'************************************************************************

	afKoushinChk = false
	
	call cfConnectDatabase
	
	'データ削除チェック
	agstrSql =" SELECT" & _
		      " 企業食材CD" & _
		      " FROM M_企業食材" & _
		      " WHERE ((企業CD=" & Session("wk_ComCD") & ") AND" & _
		      " (企業食材CD='" & Request("hdnSyokuzaiCd") & "'))" 

	objRS.Open agstrSql,objConn
	if (objRS.EOF) then
		if (apintFlg<>3) then
			%>
			<body onload="CommandRedrawNone2(<%=Request("selHyoujiList")%>,'<%=Request("hdnprogID")%>','<%=Request("hdnTankaFlg")%>');">
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<center><font color="red">
					<strong>企業食材CD「<% = Request("hdnSyokuzaiCd") %>」は、ユーザにより<br>
					すでにデータが削除されてます
					</strong>
					</font></center>
				</td>
			</tr>
			</table>
			</body>
			</html>
			<%
		end if		
	else
		if (apintFlg=3) then
			%>
			<body onload="CommandRedrawNone2(<%=Request("selHyoujiList")%>,'<%=Request("hdnprogID")%>','<%=Request("hdnTankaFlg")%>');">
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
				<tr align="center">
					<td NOWRAP align="center">
						<center><font color="red">
						<strong>企業食材CD「<% = Request("hdnSyokuzaiCd") %>」は、はすでに登録済みです
						</strong>
						</font></center>
					</td>
				</tr>
			</table>
			</body>
			</html>
			<%	
		end if
	end if
	objRS.close
	
	if Request("hdnKOSoubahin")="2" and Request("hdnGSyokuti")="0" then
		'データ削除チェック
		agstrSql =" SELECT" & _
			      " 相場品使用区分" & _
			      " FROM M_企業仕入先 " & _
			      " WHERE 企業CD=" & Session("wk_ComCD") & " AND 仕入先CD = " & Request("hdnKyuSiire") 
		
		objRS.Open agstrSql,objConn
		if (objRS.EOF) then
				%>
				<body onload="CommandRedrawNone2(<%=Request("selHyoujiList")%>,'<%=Request("hdnprogID")%>','<%=Request("hdnTankaFlg")%>');">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
				<tr align="center">
					<td NOWRAP align="center">
						<center><font color="red">
						<strong>企業仕入先マスタが、他のユーザにより削除されてます
						</strong>
						</font></center>
					</td>
				</tr>
				</table>
				</body>
				</html>
				<%
			exit function
			call cfCloseDatabase
		else
			if cint(objRS("相場品使用区分"))=0 then
				%>
				<body onload="CommandRedrawNone2(<%=Request("selHyoujiList")%>,'<%=Request("hdnprogID")%>','<%=Request("hdnTankaFlg")%>');">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
				<tr align="center">
					<td NOWRAP align="center">
						<center><font color="red">
						<strong>｢<%=Request("hdnGSiiresekiNM")%>」は相場品は使用できません
						</strong>
						</font></center>
					</td>
				</tr>
				</table>
				</body>
				</html>
				<%
				exit function
				call cfCloseDatabase
			end if
		end if
		objRS.close
	end if	

	if Request("hdnKNSoubahin")="2" and Request("hdnHSyokuti")="0" then
		'データ削除チェック
		agstrSql =" SELECT" & _
			      " 相場品使用区分" & _
			      " FROM M_企業仕入先 " & _
			      " WHERE 企業CD=" & Session("wk_ComCD") & " AND 仕入先CD = " & Request("hdnSinSiire") 
		objRS.Open agstrSql,objConn
		if (objRS.EOF) then
				%>
				<body onload="CommandRedrawNone2(<%=Request("selHyoujiList")%>,'<%=Request("hdnprogID")%>','<%=Request("hdnTankaFlg")%>');">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
				<tr align="center">
					<td NOWRAP align="center">
						<center><font color="red">
						<strong>企業仕入先マスタが、他のユーザにより削除されてます
						</strong>
						</font></center>
					</td>
				</tr>
				</table>
				</body>
				</html>
				<%
			exit function
			call cfCloseDatabase
		else
			if cint(objRS("相場品使用区分"))=0 then
				%>
				<body onload="CommandRedrawNone2(<%=Request("selHyoujiList")%>,'<%=Request("hdnprogID")%>','<%=Request("hdnTankaFlg")%>');">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
				<tr align="center">
					<td NOWRAP align="center">
						<center><font color="red">
						<strong>｢<%=Request("hdnHSiiresekiNM")%>」は相場品は使用できません
						</strong>
						</font></center>
					</td>
				</tr>
				</table>
				</body>
				</html>
				<%
				exit function
				call cfCloseDatabase
			end if
		end if
	end if	
	
	afKoushinChk = true

	call cfCloseDatabase
end function
%>

<%
Function cfSetSpaceDate(ByVal apstrString)
'************************************************************************
'*  関数名　　: function cfSetSpaceDate()
'*  版数　　　: 001
'*  機能概要　: <TD>にNULLを表示するとき、見た目が悪いので全角スペースに変換する。
'*  　　　　　: 日付が'9999/99/99'のときにも全角スペースに変換する。
'*  引数　　　: ByVal apstrString 比較文字列
'*  戻り値　　: 文字列
'*  備考　　　:
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 林田
'************************************************************************
	if isnull(apstrString) or apstrString="" or apstrString="9999/99/99" then
		cfSetSpaceDate = "　"
	else
		cfSetSpaceDate = apstrString
	end if
End function

%>

<%
Function cfSetSpaceBaika(ByVal apstrString)
'************************************************************************
'*  関数名　　: function cfSetSpaceBaika()
'*  版数　　　: 001
'*  機能概要　: 更新モードによってスペース表示に変える。
'*  引数　　　: ByVal apstrString 比較文字列
'*  　　　　　: apintMode 更新モード
'*  戻り値　　: 文字列
'*  備考　　　:
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 林田
'************************************************************************
	if Request("hidPhase")="4" then
		cfSetSpaceBaika = "　"
	else
		cfSetSpaceBaika = Formatnumber(cfSetZero(apstrString),2,-1,0,-1)
	end if
End function

%>
