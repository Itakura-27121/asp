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
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : 2006/02/15 Ver 001 版数を001とする  toho大森
'*              : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'*              : Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加・在庫ファイル更新判定追加 by minenaga
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<% 'Revision 13.11.01 jQuery追加 by minenaga %>
<!-- Revision 13.11.01 -->
<script src="../../common/javascript/jquery.js"></script>
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

<% 'Revision 13.11.01 配送ﾊﾟﾀｰﾝについてjavascript追加 by minenaga ---START %>
$(function(){

    //店舗区分により配送ﾊﾟﾀｰﾝの選択状態を変更する(初期表示)
    if ( Number($("#mTenpoKubunFirst").val()) != 2 ){
        $("#selHaisoPattern").attr("disabled",true);
        $("#selHaisoPattern").val(0);
    }
    //店舗区分により配送ﾊﾟﾀｰﾝの選択状態を変更する(元店舗変更時)
    $("#selMotoTenpo").change(function(){
        if ( Number($("[name='mTenpoKubun"+ $(this).val() +"']").val()) != 2 ){
            $("#selHaisoPattern").attr("disabled",true);
            $("#selHaisoPattern").val(0);
        }else{
            $("#selHaisoPattern").attr("disabled",false);
        }
    });
    
    //リセットボタン押下時の配送ﾊﾟﾀｰﾝCD
    $("input[name='btnReset']").click(function(){
        if ( Number($("#mTenpoKubunFirst").val()) != 2 ){
            $("#selHaisoPattern").attr("disabled",true);
            $("#selHaisoPattern").val(0);
        }
    });
    
    //振替日：妥当性チェック
    $("[name='btnSearchShokuzai']").click(function(){
	    //日付の妥当性チェック
		<% csChkDate "document.frmKensaku.Taisho_Year","document.frmKensaku.Taisho_Month","document.frmKensaku.Taisho_Day" %>

		//検索ウィンドウオープン
		asOpenSyokuzaiSubWin(frmKensaku.Taisho_Year.value+'/'+frmKensaku.Taisho_Month.value+'/'+frmKensaku.Taisho_Day.value,
		  frmKensaku.selMotoTenpo.value,frmKensaku.selMotoBumon.value,frmKensaku.selHaisoPattern.value,'parent.opener.afSyokuzaiNmSet(apstrSyoCd,apstrSyoNm,apstrShiireCd,apstrGyoshokuCd)',1);
		
	});
    
});
<% 'Revision 13.11.01 配送ﾊﾟﾀｰﾝについてjavascript追加 by minenaga ---END %>

//食材の未選択チェック
function afShokuzaiChk(){

    //振替先と振替元が同一店舗でないかチェック
	if (parent.fraKensaku.document.frmKensaku.selSakiTenpo.value == parent.fraKensaku.document.frmKensaku.selMotoTenpo.value
	    && parent.fraKensaku.document.frmKensaku.selSakiBumon.value == parent.fraKensaku.document.frmKensaku.selMotoBumon.value){
	    alert("振替先と振替元が同じです");
	    parent.fraKensaku.document.frmKensaku.selMotoTenpo.focus();
	    return false;
	}    

	if (parent.fraKensaku.document.frmKensaku.hidShokuzaiCd.value == "") {
		alert("食材を選択してください");
		return false;
	}else{
		//日付の妥当性チェック
		<% csChkDate "document.frmKensaku.Taisho_Year","document.frmKensaku.Taisho_Month","document.frmKensaku.Taisho_Day" %>

		parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
		parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
		parent.fraCommand.imgKensaku.disabled=true;
		parent.fraCommand.imgKoushin.disabled=true;
		frmKensaku.submit();
	}
}


//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.Taisho_Year","document.frmKensaku.Taisho_Month","document.frmKensaku.Taisho_Day","YoubiFrom" %>
	return true;
}

//サブウィンドウから食材名表示  
function afSyokuzaiNmSet(aplngCode,aplngNM,aplngShiireCd,aplngGyoshokuCd)
{
	parent.fraKensaku.document.frmKensaku.hidShokuzaiCd.value	= aplngCode;
	parent.fraKensaku.document.frmKensaku.hidShokuzaiNm.value	= aplngNM;
	parent.fraKensaku.document.frmKensaku.hidShiireCd.value		= aplngShiireCd;
	parent.fraKensaku.document.frmKensaku.hidGyoshokuCd.value	= aplngGyoshokuCd;
	parent.fraKensaku.fntShokuzai.innerText	= aplngNM;
	
	return true;
}

//-->

</script>
</head>

<%
	call csGetCookie
	call csSetCookie
	
'変数宣言
Dim aglngKigyoCd			'所属企業コード

Dim aglngTenpoCd			'所属店舗コード
Dim aglngComType			'所有者区分

Dim agintTenpoKbn			'店舗区分【0：店舗 1：本部】

Dim agstrShiireDataTbl()	'仕入名保存配列
Dim agintShiireDataCnt		'仕入名保存配列・件数
Dim agintError				'エラー処理コード
Dim agstrSysDate			'システム日付
Dim agstrSql				'SQL文
Dim agstrKirikaeJikan		'発注日切替時間

Dim apstrMTenpoData()		'元店舗名保存配列
Dim apintMTenpoCnt			'元店舗名保存配列・件数
Dim apstrMBumonData()		'元部門名保存配列
Dim apintMBumonCnt			'元部門名保存配列・件数

Dim apstrChikuData()		'先地区名保存配列
Dim apintChikuCnt			'先地区名保存配列・件数
Dim apstrGyotaiData()		'先業態名保存配列
Dim apintGyotaiCnt			'先業態名保存配列・件数
Dim apstrSTenpoData()		'先店舗名保存配列
Dim apintSTenpoCnt			'先店舗名保存配列・件数
Dim apstrSBumonData()		'先部門名保存配列
Dim apintSBumonCnt			'先部門名保存配列・件数

Dim apstrKamokuTbl()		'科目名保存配列
Dim apKamokuCnt				'科目名保存配列・件数

'# Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加
Dim xIdx                    'hidden追加用　カウント変数
Dim apstrHaisoPatternTbl()	'配送ﾊﾟﾀｰﾝ保存配列
Dim apHaisoPatternCnt		'配送ﾊﾟﾀｰﾝ保存配列・件数

	Call csSetCookie
	Call csGetCookie

	call asMain()
	
	call asOpenSyokuzaiSubWin()
	
	'DB接続解除
	call cfCloseDatabase

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*            : Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加・在庫ファイル更新判定追加 by minenaga
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	'DB接続
	if Not(cfConnectDatabase) then 
		agintError=99
		call asErrorHTML
		exit sub
	end if

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
	aglngComType = Session("wk_ComType")	'利用者区分(仕入先:2 本部:3 店舗:4)

'	'検索条件の仕入先(配送部門)データ取得
'	if Not(afGetShiire()) then
'		call asErrorHTML
'		exit sub
'	end if

'	'店舗区分を取得
'	if afGetMTenpoKbn() = false then
'		call asErrorHTML
'		exit sub
'	end if

	'地区マスタの情報取得
	if afGetChiku() = false then
		call asErrorHTML
		exit sub
	end if

	'業態マスタの情報取得
	if afGetGyotai() = false then
		call asErrorHTML
		exit sub
	end if

	'店舗マスタの情報取得：元店舗
	if afGetMTenpo() = false then
		call asErrorHTML
		exit sub
	end if

	'店舗マスタの情報取得：先店舗
	if afGetSTenpo() = false then
		call asErrorHTML
		exit sub
	end if
		
	'部門マスタの情報取得：元店舗
	if afGetMBumon() = false then
		call asErrorHTML
		exit sub
	end if
		
	'部門マスタの情報取得：先店舗
	if afGetSBumon() = false then
		call asErrorHTML
		exit sub
	end if

	'検索条件の科目データ取得
	if Not(afGetKamoku()) then
		call asErrorHTML
		exit sub
	end if
	
	'# Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加 by minenaga
	if afGetHaisoPattern() = false then
		call asErrorHTML
		exit sub
	end if
	
	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'************************************************************************
Dim aplngYear_First		'年始め
Dim aplngYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apintDate
Dim apintYear
Dim apintMonth


	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",+1,now))
	
	apintYear=DatePart("yyyy",now)			'当年
	apintMonth=DatePart("m",now)			'当月
	apintDate=DatePart("d",now)				'当日

%>
<!--HTML本文開始-->
<body onload="asSetKensu();asSetSort();frmKensaku.Taisho_Year.focus();afGetYoubi();
			  parent.fraKensaku.fntShokuzai.innerText='';
			  csChgSecondListValue(frmKensaku.selMotoBumon,frmKensaku.selMotoTenpo.selectedIndex,null,false,false,valBumon,txtBumon,cntBumon);"
	  onUnload="asWindowChk();parent.fraTitle.asWindowChk();">
	
	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr><td>
	<form action="shokuzaidata.asp" method="post" name="frmKensaku" target="fraShokuzai" onsubmit="return false">

		<!--検索条件-->
		<table WIDTH="585px" BORDER="1" CELLSPACING="1" CELLPADDING="0" align="center" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		<tr height="22px">
			<td width="70px" align="left" bgcolor="<% = GG_TABLE_TITLE %>">
				<font color="white">表示件数</font></td>
			<td align="left" bgcolor="<% = GG_TABLE_FIELD %>" WIDTH="230px" colspan=2>
				<select size="1" id="selKensu" name="selKensu" style="HEIGHT: 22px; WIDTH: 50x">
				 <!--onchange="asSetDispCnt(this.value)">-->
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
				<option value="50">50</option>
				</select><font color="black">件</font></td>
			<td bgcolor="<% = GG_TABLE_FIELD %>" align="center">
				<input type="button" style="WIDTH: 50%" name="btnReset" value="入力リセット" onclick="reset();asSetKensu();asSetSort();asWindowChk();parent.fraTitle.asWindowChk();afGetYoubi();parent.fraKensaku.fntShokuzai.innerText='';"></td></tr>
		<!--振替日-->
		<tr height="22px">
			<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
				<font color="white">振替日</font></td>
			<td noWrap HEIGHT="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
				
				<!--年From-->
				<select size="1" name="Taisho_Year" id="Taisho_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="asWindowChk();parent.fraTitle.asWindowChk();afGetYoubi();parent.fraKensaku.fntShokuzai.innerText='';frmKensaku.hidShokuzaiCd.value='';">
				<%
				for aplngIdx = aplngYear_First to  aplngYear_Last
					if aplngIdx = apintYear then	'システム年か？%>
						<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
					end if			
				next 
				%>
				</select>年
				
				<!--月From-->
				<select size="1" name="Taisho_Month" id="Taisho_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="asWindowChk();parent.fraTitle.asWindowChk();afGetYoubi();parent.fraKensaku.fntShokuzai.innerText='';frmKensaku.hidShokuzaiCd.value='';">
				<%
				for aplngIdx = 1 to  12
			
					if aplngIdx = apintMonth then	'システム月か？%>
						<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
					end if
				next 
				%>
				</select>月
				
				<!--日From-->
				<select size="1" name="Taisho_Day" id="Taisho_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="asWindowChk();parent.fraTitle.asWindowChk();afGetYoubi();parent.fraKensaku.fntShokuzai.innerText='';frmKensaku.hidShokuzaiCd.value='';">
				<%
				for aplngIdx = 1 to  31
					if aplngIdx = apintDate then	%>
						<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
					end if			
				next 
				%>
				</select>日
				<font id="YoubiFrom"></font></td></tr>

		<!--振替元店舗データ-->
		<tr height="22px">
			<td width="10%" nowrap bgcolor="<% = GG_TABLE_TITLE %>">
				<font color="white">振替元店舗</font></td> 
			<td width="38%" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selMotoTenpo" style="WIDTH:100%" size="1" id="selMotoTenpo"
				 onchange="csChgSecondListValue(frmKensaku.selMotoBumon,frmKensaku.selMotoTenpo.selectedIndex,null
				 ,false,false,valBumon,txtBumon,cntBumon);
				 parent.fraKensaku.fntShokuzai.innerText='';
				 frmKensaku.hidShokuzaiCd.value='';">
				<% call csMakeList(apstrMTenpoData,0,1,"",false,apintMTenpoCnt) %>
				</select>
			</td>
			
		<% 'Rev 13.11.01 店舗区分追加(hidden) %>
		<% For xIdx = 0 To UBound(apstrMTenpoData, 2) %>
		    <input type="hidden" <% If xIdx = 0 Then Response.Write("id='mTenpoKubunFirst'") %>  name='mTenpoKubun<% Response.Write(apstrMTenpoData(0, xIdx)) %>' value="<% Response.Write(apstrMTenpoData(2, xIdx)) %>" />
	    <% Next %>
	    
		<!--振替元部門名-->
			<td width="10%" nowrap bgcolor="<% = GG_TABLE_TITLE %>">
				<font color="white">振替元部門</font></td>
			<td width="38%" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selMotoBumon" style="WIDTH:100%" size="1"
				 onchange="parent.fraKensaku.fntShokuzai.innerText='';
				 frmKensaku.hidShokuzaiCd.value='';">
				</select></td></tr>
		<% 'Rev 13.11.01 配送ﾊﾟﾀｰﾝ 追加 %>
        <!--配送ﾊﾟﾀｰﾝ-->
		<tr height="22px">
			<td width="10%" bgcolor="<% = GG_TABLE_TITLE %>">
				<font color="white">配送ﾊﾟﾀｰﾝ</font></td>
			<td width="38%" bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selHaisoPattern" style="WIDTH: 100%" id="selHaisoPattern">
				<%call csMakeList(apstrHaisoPatternTbl,0,1,null,false,apHaisoPatternCnt)%>
				</select>
			</td>
			<td width="48%" bgcolor="<% = GG_TABLE_FIELD %>" colspan='2'>&nbsp;<font></font></td>
	    </tr>
		<!-- 振替先地区 -->
		<tr height="22px">
			<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
				<font color="white">振替先地区</font>
			</td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" nowrap="38%">
				<select name="selSakiChiku" size="2" style="width:100%" multiple>
		<%			call csMakeList(apstrChikuData,0,1,"NOSELECT",true,apintChikuCnt)%>
				</select>
			</td>
		<!-- 振替先業態 -->
			<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
				<font color="white">振替先業態</font>
			</td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="38%">
				<select name="selSakiGyotai" size="2" style="width:100%" multiple>
	<%				call csMakeList(apstrGyotaiData,0,1,"NOSELECT",true,apintGyotaiCnt)%>
				</select>
			</td>
		</tr>
		<!-- 振替先店舗 -->
		<tr height="22px">
			<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
				<font color="white">振替先店舗</font>
			</td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="38%">
				<select name="selSakiTenpo" size="2" style="width:100%" multiple>
	<%				call csMakeList(apstrSTenpoData,0,1,"NOSELECT",true,apintSTenpoCnt)%>
				</select>
			</td>
		<!-- 振替先部門 -->
			<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap width="10%">
				<font color="white">振替先部門</font>
			</td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="38%">
				<select name="selSakiBumon" size="2" style="width:100%" multiple>
	<%				call csMakeList(apstrSBumonData,0,1,"NOSELECT",true,apintSBumonCnt)%>
				</select>
			</td>
		</tr>

		<!--科目データ-->
		<tr height="22px">
			<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
				<font color="white">科目指定</font></td>
			<td bgcolor="<% = GG_TABLE_FIELD %>" align="left" colspan="2">
				<select name="selKamoku" style="WIDTH: 100%">
				<option value="0">大分類設定科目</option>
				<%call csMakeList(apstrKamokuTbl,0,1,null,false,apKamokuCnt)%>
				</select>
			<td bgcolor="<% = GG_TABLE_FIELD %>" align="left">&nbsp;<font></font></td>
		</tr>
		<!--食材名称-->
		<tr height="22px">
			<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
				<font color="white">食材名</font></td>
			<td bgcolor="<% = GG_TABLE_FIELD %>" colspan=2>
				&nbsp;<font id="fntShokuzai"></font></td>
			<td bgcolor="<% = GG_TABLE_FIELD %>" align="center">
				<input type="button" value="食材検索" name="btnSearchShokuzai" style="WIDTH: 50%"></td></tr>
		<tr height="22px">
			<td bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
				<font color="white">表示順</font></td>
			<td bgcolor="<% = GG_TABLE_FIELD %>" align="left" colspan="3">
				<input type="radio" value="0" name="radSort" onclick="frmKensaku.hidSort.value=0" checked>地区
				<input type="radio" value="1" name="radSort" onclick="frmKensaku.hidSort.value=1">業態
				<input type="radio" value="2" name="radSort" onclick="frmKensaku.hidSort.value=2">店舗</td></tr>
				<input type="hidden" name="hidSort" value=0>
		</table>	
		
		<input type="hidden" name="hidShokuzaiCd">
		<input type="hidden" name="hidShokuzaiNm">
		<input type="hidden" name="hidGyoshokuCd">
		<input type="hidden" name="hidKamokuNm">
		<input type="hidden" name="hidShiireCd">

		</form>
	</td></tr>
	</table>	
	
<script Language="JavaScript">
<!--
//表示件数セット
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}
//デフォルト表示順設定
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmKensaku.selKensu.value=jchkNo;	
}

//表示順セット
function asSetDispSort(chkNo)
{
	csSetCookie("DefaultSort",chkNo);
}
//デフォルト表示順設定
function asSetSort()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultSort");
	if (jchkNo==""){jchkNo=0}
	frmKensaku.radSort[jchkNo].checked=true;
}
//-->
</script>
</body>
</html>
<%
End Sub
%>

<%
function afGetShiire()
'************************************************************************
'*  関数名　　: function afGetShiire() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の仕入先データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
Dim xSql

	afGetShiire = false
	
	xSql = "SELECT 店舗CD,店舗名称 " 
	xSql = xSql & " FROM M_店舗 " 
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd 
	xSql = xSql & " AND	  店舗区分 = 2 " 
	xSql = xSql & " ORDER BY M_店舗.店舗CD"

	select case cfMkArraySearchData(xSql,agintShiireDataCnt,agstrShiireDataTbl,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetShiire(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
	
	afGetShiire = true
	
End function
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	apstrSQL = "SELECT M_店舗.店舗区分"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND	M_店舗.店舗CD = " & aglngTenpoCd
			 
	select case cfGetSearchData(apstrSQL,agintTenpoKbn,false)
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
		agintError = 99
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function
%>

<%
function afGetGyotai()
'************************************************************************
'*  関数名　　: function afGetGyotai() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の業態データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetGyotai = false
	
	'業態マスタからデータ取得
	apstrSQL = "SELECT 業態CD,業態名称 " 
	apstrSQL = apstrSQL & " FROM M_業態 "
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " ORDER BY 業態CD"

	select case cfMkArraySearchData(apstrSQL,apintGyotaiCnt,apstrGyotaiData,false)
	case SQL_DATA_NONE
	'検索データ無し
'		agintError = 2
'		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetGyotai(kensaku.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
		agintError = 99
		exit function
	case SQL_SUCCESS

	end select
	
	afGetGyotai = true
	
End function
%>

<%
function afGetChiku()
'************************************************************************
'*  関数名　　: function afGetChiku() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の地区データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetChiku = false
	
	'地区マスタからデータ取得
	apstrSQL = "SELECT 地区CD,地区名称 "
	apstrSQL = apstrSQL & " FROM M_地区 "
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " ORDER BY 地区CD"

	select case cfMkArraySearchData(apstrSQL,apintChikuCnt,apstrChikuData,false)
	case SQL_DATA_NONE
	'検索データ無し
'		agintError = 3
'		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetChiku(kensaku.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
		agintError = 99
		exit function
	case SQL_SUCCESS

	end select
	
	afGetChiku = true
	
End function
%>

<%
function afGetMTenpo()
'************************************************************************
'*  関数名　　: function afGetMTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'*            : Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加・在庫ファイル更新判定追加 by minenaga
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetMTenpo = false
	
	'店舗マスタからデータ取得
	'# Rev 13.11.01 店舗区分を追加 by minenaga
	apstrSQL = "SELECT 店舗CD,店舗名称,店舗区分 "
	'apstrSQL = "SELECT 店舗CD,店舗名称 "
	apstrSQL = apstrSQL & " FROM M_店舗 "
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	if aglngComType = 4 then	'利用者区分：4(店舗)の場合は当該店舗のみ
		apstrSQL = apstrSQL & " AND	店舗CD = " & aglngTenpoCd
	end if
	apstrSQL = apstrSQL & " ORDER BY 店舗CD"

	select case cfMkArraySearchData(apstrSQL,apintMTenpoCnt,apstrMTenpoData,false)
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetMTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
		agintError = 99
		exit function
	case SQL_SUCCESS

	end select
	
	afGetMTenpo = true
	
End function
%>

<%
function afGetSTenpo()
'************************************************************************
'*  関数名　　: function afGetSTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetSTenpo = false
	
	'店舗マスタからデータ取得
	apstrSQL = "SELECT 店舗CD,店舗名称 "
	apstrSQL = apstrSQL & " FROM M_店舗 "
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	if aglngComType = 4 then	'利用者区分：4(店舗)の場合は当該店舗を除外
		apstrSQL = apstrSQL & " AND	店舗CD <> " & aglngTenpoCd
	end if
	apstrSQL = apstrSQL & " ORDER BY 店舗CD"

	select case cfMkArraySearchData(apstrSQL,apintSTenpoCnt,apstrSTenpoData,false)
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetSTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
		agintError = 99
		exit function
	case SQL_SUCCESS

	end select
	
	afGetSTenpo = true
	
End function
%>

<%
function afGetMBumon()
'************************************************************************
'*  関数名　　: function afGetMBumon() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部門データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetMBumon = false
	
	'部門マスタからデータ取得
	apstrSQL = "SELECT 店舗CD,部門CD,部門名称"
	apstrSQL = apstrSQL & " FROM M_部門"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	if aglngComType = 4 then	'利用者区分：4(店舗)の場合は当該店舗のみ
		apstrSQL = apstrSQL & " AND	店舗CD = " & aglngTenpoCd
	end if
	apstrSQL = apstrSQL & " UNION SELECT 店舗CD,0 AS 部門CD,'未設定' AS 部門名称"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	if aglngComType = 4 then	'利用者区分：4(店舗)の場合は当該店舗のみ
		apstrSQL = apstrSQL & " AND	店舗CD = " & aglngTenpoCd
	end if
	apstrSQL = apstrSQL & " ORDER BY 店舗CD,部門CD"

	select case cfMkArraySearchData(apstrSQL,apintMBumonCnt,apstrMBumonData,false)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'検索データ無し
'		agintError = 4
'		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetMBumon(kensaku.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
		agintError = 99
		exit function
	end select

    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valBumon"								        '部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtBumon"									        '部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntBumon"								        '部門リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(apstrMTenpoData,cgintFirst)					        '配列セット(店舗)
	call csMoveArray(apstrMBumonData,cgintSecond)					        '配列セット(部門)
	call csMakeSecondArray(SQL_SUCCESS,apintMTenpoCnt,0,0,1,2)	        'Java配列セット
	call csChgSecondListValue
	
	afGetMBumon = true

End function
%>

<%
function afGetSBumon()
'************************************************************************
'*  関数名　　: function afGetSBumon() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部門データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetSBumon = false
	
	'部門マスタからデータ取得
	apstrSQL = "SELECT 部門CD,'(' + convert(varchar,部門CD) + ')' + 部門名称"
	apstrSQL = apstrSQL & " FROM M_部門"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	if aglngComType = 4 then	'利用者区分：4(店舗)の場合は当該店舗を除外
		apstrSQL = apstrSQL & " AND	店舗CD <> " & aglngTenpoCd
	end if
	apstrSQL = apstrSQL & " GROUP BY 部門CD,部門名称" 
	apstrSQL = apstrSQL & " UNION SELECT 0 AS 部門CD,'(0)未設定' AS 部門名称"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	if aglngComType = 4 then	'利用者区分：4(店舗)の場合は当該店舗のみ
		apstrSQL = apstrSQL & " AND	店舗CD <> " & aglngTenpoCd
	end if
	apstrSQL = apstrSQL & " ORDER BY 部門CD"

	select case cfMkArraySearchData(apstrSQL,apintSBumonCnt,apstrSBumonData,false)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'検索データ無し
'		agintError = 4
'		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetSBumon(kensaku.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
		agintError = 99
		exit function
	end select
	
	afGetSBumon = true

End function
%>

<%
function afGetKamoku()
'************************************************************************
'*  関数名　　: function afGetKamoku() 
'*  版数　　　: 001
'*  機能概要　: 科目データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
Dim xSql

	afGetKamoku = false
	
	'M_科目からデータ取得
	xSql =		  " SELECT 科目CD,科目名称 FROM M_科目"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd & " AND 集計区分=0"
	xSql = xSql & " ORDER BY 科目CD"
	
	select case cfMkArraySearchData(xSql,apKamokuCnt,apstrKamokuTbl,false)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetKamoku(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
		agintError = 99
		exit function
	end select
		
	afGetKamoku = true
	
End function
%>

<%
function afGetCtrData()
'************************************************************************
'*  関数名　　: function afGetCtrData() 
'*  版数　　　: 001
'*  機能概要　: コントロールマスタから発注日切替時間を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************

	afGetCtrData = false
	
	'企業仕入先マスタからデータ取得
	agstrSql = "SELECT M_ｺﾝﾄﾛｰﾙ.発注日切替時間 " _
			 & "FROM M_ｺﾝﾄﾛｰﾙ "

	select case cfGetSearchData(agstrSql,agstrKirikaeJikan,True)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetCtrData(kensaku.asp):" & err.Description & "【SQL】" & agstrSql, "Error", "tgf310")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		exit function
	case SQL_SUCCESS

	end select
	
	afGetCtrData = true
End function
%>

<%
function afGetHaisoPattern()
'************************************************************************
'*  関数名　　: function afGetHaisoPattern() 
'*  版数　　　: 001
'*  機能概要　: 配送ﾊﾟﾀｰﾝ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 13.11.01 版数：001 by minenaga
'************************************************************************
Dim xSql

	afGetHaisoPattern = false
	
	'M_科目からデータ取得
	xSql = " SELECT 0 配送ﾊﾟﾀｰﾝCD,'基本配送' 配送ﾊﾟﾀｰﾝ名称 "
	
	xSql = xSql & " UNION"
	
	xSql = xSql & " SELECT 配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称 FROM M_配送ﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE EXISTS ("
	xSql = xSql & " SELECT 配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称 FROM M_配送ﾊﾟﾀｰﾝ WHERE 企業CD = " & aglngKigyoCd
	xSql = xSql & " )"
	xSql = xSql & " AND 企業CD = " & aglngKigyoCd
	'xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & " ORDER BY 配送ﾊﾟﾀｰﾝCD"
	
	'xSql =		  " SELECT 配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称 FROM M_配送ﾊﾟﾀｰﾝ"
	'xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
	'xSql = xSql & " ORDER BY 配送ﾊﾟﾀｰﾝCD"
	
	select case cfMkArraySearchData(xSql,apHaisoPatternCnt,apstrHaisoPatternTbl,false)
	'cfMkSearchTbl_Param
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetHaisoPattern(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
		agintError = 99
		exit function
	end select
		
	afGetHaisoPattern = true
	
End function
%>



<%
Sub asOpenSyokuzaiSubWin()
'************************************************************************
'*  関数名      : function asOpenSyokuzaiSubWin()
'*  機能概要    : 企業食材検索用関数作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2006/02/27 Ver 001 版数を001とする  toho大森
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<script language="JavaScript">
<!--
var SubWin;
function asOpenSyokuzaiSubWin(apstrKaishibi, apstrTenpoCd, apstrBumonCd, apstrHaisoPatternCd, apstrProc) {

	var url	
	var option
	
	url = '../subwin/syokuzai/syokuzai_serch.asp?cgstrKaishibi=' + apstrKaishibi
	url = url + '&cgstrTenpoCd=' + apstrTenpoCd + '&cgstrBumonCd=' + apstrBumonCd
	url = url + '&cgstrHaisoPatternCd=' + apstrHaisoPatternCd
	url = url + '&cgstrProc=' + apstrProc;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	SubWin = window.open(url,'subWindow',option)
}

//ウインドウを閉じる
function asWindowChk()
{
	if (SubWin==null){
		return true;
	}
	if (SubWin.closed){
		return true;
	}else{
		SubWin.close();
	}
}	

//-->
</script>
<%
end sub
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
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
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