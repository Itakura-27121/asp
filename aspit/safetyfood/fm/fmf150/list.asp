<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp" -->

<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : カロリー入力の検索画面を作成
'*  備考        :
'*  更新履歴    : 2009/12/04 Ver 001 版数を001とする  by Seike
'*              : 2010/11/16 Rev 10.11.16 表示幅変更  by doi
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">

<script Language="JavaScript">
<!--
history.forward(); //ブラウザの戻るボタンを無効化

//デフォルト表示件数の取得
function asSetKensu(){
	var jKensu = csGetCookie("DefaultKensu");
	if (jKensu==""){jKensu=15;}
	frmSearch.selHyoujiKensuList.value=jKensu;
	//検索対象
	var jSettei = csGetCookie("DefaultSettei");
	if (jSettei==""){jSettei=0;}
	if (jSettei==2){
		frmSearch.hidTaisho.value=2;
		frmSearch.radTaisho.value=2;
		document.getElementById("radTaisho_2").checked = true;
	}else if(jSettei==1){
		frmSearch.hidTaisho.value=1;
		frmSearch.radTaisho.value=1;
		document.getElementById("radTaisho_1").checked = true;
	}else{
		frmSearch.hidTaisho.value=0;
		frmSearch.radTaisho.value=0;
		document.getElementById("radTaisho_0").checked = true;
	}
}

//入力チェック
function asNyuryokuChk(){
<%call	csChkSQL("document.frmSearch.txtFrom")%>
<%call	csChkSQL("document.frmSearch.txtTo")%>
<%call	csChkSQL("document.frmSearch.txtName")%>
if (document.frmSearch.txtFrom.value.length>13){
	alert('企業食材コードは13桁以内で入力してください。')
	document.frmSearch.txtFrom.focus()
	return false;
}
if (document.frmSearch.txtTo.value.length>13){
	alert('企業食材コードは13桁以内で入力してください。')
	document.frmSearch.txtTo.focus()
	return false;
}
if (document.frmSearch.txtName.value.length>50){
	alert('企業食材名は50文字以内で入力してください。')
	document.frmSearch.txtName.focus()
	return false;
}
return true;
}

//表示件数セット
function asSetCookie(){
	csSetCookie("DefaultKensu",frmSearch.selHyoujiKensuList.value);
	//検索対象
	csSetCookie("DefaultSettei",frmSearch.hidTaisho.value);
}
//検索対象の値を取得
function asSetTaisho(int){
	frmSearch.hidTaisho.value=int;
}

function ajPopWindowChk(){
	if (parent.fraMeisai.frmAction != undefined){
		parent.fraMeisai.ajWindowChk()
	}
}
function onClickReset() {
    ajPopWindowChk();
    frmSearch.reset();
    asSetKensu();
    if (document.getElementById("apArrayTyubunruiCnt").value != "0") {
        csChgSecondListValue(frmSearch.selTyuBunrui,frmSearch.selDaiBunrui.selectedIndex,0,true,true,valCyuBunrui,txtCyuBunrui,cntCyuBunrui,0,false);
    }
}

//-->
</script>
</head>
<%
Dim aglngKigyoCd			'企業CD
Dim apstrGyotaiM()			'業態CD
Dim apstrTenpoM()			'店舗CD

Dim aglngTotalData			'検索データ総数
Dim agstrResultFlg			'検索結果フラグ
	
Dim apPhaseFlg

Dim apArrayDaibunruiData()		'大分類の配列
Dim apArrayDaibunruiCnt			'大分類のカウント

Dim apArrayTyubunruiData()		'中分類の配列
Dim apArrayTyubunruiCnt			'中分類のカウント

DIm apArrayKigyoShiireData()	'仕入先の配列
DIm apArrayKigyoShiireCnt		'仕入先のカウント

Dim agintError

	'メイン
	Call Main

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	Call csGetCookie'ｸｯｷｰの取得
	Call csSetCookie'ｸｯｷｰのｾｯﾄ

	'企業CD
	aglngKigyoCd = Session("WK_ComCD")
	
	'M_企業仕入先を検索し、データを配列に格納
	if afGetArray_KigyoShiire() = false then exit sub
	
	'M_大分類を検索し、データを配列に格納
	if afGetArray_DaiBunrui() = false then exit sub
	
	'M_中分類を検索し、データを配列に格納
	if afGetArray_TyuBunrui() = false then exit sub
	
	cgstrSecondValueNm	= "valCyuBunrui"								'中分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtCyuBunrui"								'中分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntCyuBunrui"								'中分類リスト店舗毎カウント JAVA格納配列名
	
	if apArrayDaibunruiCnt <> 0 then
		call csMoveArray(apArrayDaibunruiData,cgintFirst)						'配列セット(大分類)
	end if
	
	if apArrayTyubunruiCnt <> 0 then
		call csMoveArray(apArrayTyubunruiData,cgintSecond)						'配列セット(中分類)
		call csMakeSecondArray(0,apArrayDaibunruiCnt,0,0,1,2)	'Java配列セット
		call csChgSecondListValue()
	end if

	call asEditHTML
	
end sub

Sub asEditHTML	
%>
<BODY onload="asSetKensu();">
	<FORM action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<TABLE  ALIGN="center" WIDTH="520px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" style="margin-top: 15px;" bordercolor="black">
	<!--表示件数-->
	<TR>
		<TD NOWRAP WIDTH="105px" class="tdHead"><font color="white">表示件数</font></TD>
		<TD NOWRAP WIDTH="320px" class="tdData">
			<select size="1" id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
			</select>件</TD>
		<TD WIDTH="85px" NOWRAP colspan="1" align="center" class="tdData">
			<input type="button" value="入力リセット" style="HEIGHT: 22px; WIDTH: 80px" id="reset1" name="resClear" 
			onclick="onClickReset()">
		</TD>
	</TR>
	<TR>
		<TD NOWRAP WIDTH="105px"  class="tdHead"><font color="white">対象</font></TD>
		<TD NOWRAP WIDTH="405px" colspan="2" class="tdData">
		<%
		Dim xChk0
		Dim xChk1
		Dim xChk2
		'▼radioboxの値を設定する。▼
		select case Request("hidTaisho")
		case "0"
			xChk0 ="checked"
			xChk1 =""
			xChk2 =""
		case "1"
			xChk0 =""
			xChk1 ="checked"
			xChk2 =""		
		case "2"
			xChk0 =""
			xChk1 =""
			xChk2 ="checked"		
		end select
		%>
			<input type="radio" name="radTaisho" value="0" id="radTaisho_0" <%=xChk0%> onclick="asSetTaisho(0);"> 全て
			<input type="radio" name="radTaisho" value="1" id="radTaisho_1" <%=xChk1%> onclick="asSetTaisho(1);"> 設定済分
			<input type="radio" name="radTaisho" value="2" id="radTaisho_2" <%=xChk2%> onclick="asSetTaisho(2);"> 未設定分</TD></TR>
			<input type="hidden"	name="hidTaisho">
	<TR>
		<TD NOWRAP WIDTH="105px" class="tdHead"><font color="white">仕入先名</font></TD>
		<TD NOWRAP WIDTH="405px" class="tdData" colspan="2">
			<select size="1" name="selShiiresakiList" style="WIDTH:100%">
				<%	call csMakeList(apArrayKigyoShiireData,0,1,null,true,apArrayKigyoShiireCnt) %></select></TD></TR>
	<TR>
		<TD NOWRAP WIDTH="105px" class="tdHead"><font color="white">大分類名</font></TD>
		<TD NOWRAP WIDTH="405px" class="tdData" colspan="2">
			<select size="1" name="selDaiBunrui" style="WIDTH:100%" 
			<%if apArrayTyubunruiCnt <> 0 then%>
			onchange="csChgSecondListValue(frmSearch.selTyuBunrui,frmSearch.selDaiBunrui.selectedIndex,0,true,true,valCyuBunrui,txtCyuBunrui,cntCyuBunrui,0,false);">
			<%else%>
			>
			<%end if%>
			<%	call csMakeList(apArrayDaibunruiData,0,1,null,true,apArrayDaibunruiCnt) %></select></TD></TR>
	<TR>
		<TD NOWRAP WIDTH="105px" class="tdHead"><font color="white">中分類名</font></TD>
		<TD NOWRAP WIDTH="405px" class="tdData" colspan="2">
			<select size="1" name="selTyuBunrui" style="WIDTH:100%">
				<%'■初期は選択なしのみ(大分類onchange)■%>
				<option value="NOSELECT" selected>選択なし</option>
			</select>
			<input type="hidden" id="apArrayTyubunruiCnt" value="<%=apArrayTyubunruiCnt%>">
	    </TD>
	</TR>
	<TR>	
		<TD NOWRAP WIDTH="105px" class="tdHead"><font color="white">企業食材コード</font></TD>
		<TD NOWRAP WIDTH="405px" colspan="2" class="tdData">
			<input TYPE="TEXT" NAME="txtFrom" style="width:100px; text-align:right" maxlength="13">&nbsp;&nbsp;～&nbsp;&nbsp;
			<input TYPE="TEXT" NAME="txtTo" style="width:100px; text-align:right" maxlength="13"></TD></TR>
	<TR>
		<TD NOWRAP class="tdHead"><font color="white">企業食材名称</font></TD>
		<TD NOWRAP WIDTH="405px" colspan="2" class="tdData">
			＊<input TYPE="TEXT" NAME="txtName" style="width:360px; text-align:left" maxlength="50">＊</TD></TR>
	<TR>
		<TD NOWRAP class="tdHead"><font color="white">計算単位</font></TD>
		<TD NOWRAP WIDTH="405px" colspan="2" class="tdData">
			<input TYPE="checkbox" NAME="chkChange" value="1">不一致</TD></TR>	
	</TABLE>
	<input type="hidden" name="hidPhaseFlg" value="1">
	</FORM>
</BODY>
</HTML>
<%
end sub
%>

<%
function afGetArray_KigyoShiire()
'************************************************************************
'*  関数名　　    : function afGetArray_KigyoShiire() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の企業仕入先データ取得
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : 
'*  更新履歴　　　: 2009/12/04 Ver 001 版数を001とする  by Seike
'************************************************************************

	afGetArray_KigyoShiire = false	
	
	'M_企業仕入先検索
	'SQL文	
	xStr = "Select 仕入先CD,仕入先略称 from M_企業仕入先 where 企業CD = " & aglngKigyoCd
	xStr = xStr & " order by 仕入先CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,apArrayKigyoShiireCnt,apArrayKigyoShiireData,True)
		
	select case agstrResultFlg
		case SQL_NG
		'Dbエラー時処理
			agintError = 99
			call csOutputLogTxt(Err.Number,"afGetArray_KigyoShiire(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "fmf150")
			call asErrorHTML()
			exit function
		case SQL_DATA_NONE
			agintError = 8
			call csOutputLogTxt(Err.Number,"afGetArray_KigyoShiire(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "fmf150")
			call asErrorHTML()
			exit function
	end select	
	
	afGetArray_KigyoShiire = true

end function
%>	

<%
function afGetArray_DaiBunrui()
'************************************************************************
'*  関数名　　    : function afGetArray_DaiBunrui() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の大分類データ取得
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : 
'*  更新履歴　　　: 2009/12/04 Ver 001 版数を001とする  by Seike
'************************************************************************

	afGetArray_DaiBunrui = false	
	
	'M_大分類検索
	'SQL文	
	xStr = "Select 大分類CD,大分類名称 from M_大分類 where 企業CD = " & aglngKigyoCd
	xStr = xStr & " order by 大分類CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,apArrayDaibunruiCnt,apArrayDaibunruiData,True)
		
	select case agstrResultFlg
		case SQL_NG
		'Dbエラー時処理
			agintError = 99
			call csOutputLogTxt(Err.Number,"afGetArray_DaiBunrui(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfd60")
			call asErrorHTML()
			exit function
	end select
	
	afGetArray_DaiBunrui = true

end function
%>

<%
function afGetArray_TyuBunrui()
'************************************************************************
'*  関数名　　    : function afGetArray_TyuBunrui() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件の中分類データ取得
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : 
'*  更新履歴　　　: 2009/12/04 Ver 001 版数を001とする  by Seike
'************************************************************************

	afGetArray_TyuBunrui = false	
	
	'M_中分類検索
	'SQL文	
	xStr = "Select 大分類CD,中分類CD,中分類名称 from M_中分類 where 企業CD = " & aglngKigyoCd
	xStr = xStr & " order by 大分類CD,中分類CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,apArrayTyubunruiCnt,apArrayTyubunruiData,True)
		
	select case agstrResultFlg
		case SQL_NG
		'Dbエラー時処理
			agintError = 99
			call csOutputLogTxt(Err.Number,"afGetArray_DaiBunrui(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfd60")
			call asErrorHTML()
			exit function
	end select
	
	afGetArray_TyuBunrui = true

end function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　　　: 2009/12/04 Ver 001 版数を001とする  by Seike
'************************************************************************

	'HTML作成	
%>
	<script language="JavaScript">
	<!--
	function afDATA_NONE_HTML()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>&Phase=0";
	}
	-->
	</script>
	<body onload="afDATA_NONE_HTML();">
	</body>
	</html>
<%	
end sub
%>