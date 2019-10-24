<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/01/07 Ver 001 版数を001とする  by 田代
'*  　　　　	  : 2008/07/23 Rev 8.7.23 棚卸単位機能対応/閉店店舗対応 by M.Iiduka
'*  　　　　	  : 2009/03/16 Rev 9.3.16 棚卸複数単位対応 by 鈴木
'*  　　　　	  : 2010/02/04 Rev 10.2.4 ラベル発行機能追加 by M.Iiduka
'*  　　　　	  : 2011/04/20 Rev 11.4.20 ﾊﾞｰｺｰﾄﾞ出力機能追加 by 高木
'*                : Rev 13.7.25 検索条件(経費科目食材)追加対応 by 森川 
'*                : Rev 13.11.29 部門「未設定」削除、発注分類「未設定」削除＆表示方法変更 by 酒匂  
'*                : Rev 14.10.20 記入表（３列）追加対応 by 末永
'*                : Rev 15.12.4  発注分類単一選択への変更対応 by 土井
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<% 
	Call csSetCookie
	Call csGetCookie	'クッキー取得関数の呼び出し
%>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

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
	
//クッキー保存
function asjSetCookie(){
		
	//出力設定
	csSetCookie("Output",frmSearch.selOutput.value);

	//ﾊﾞｰｺｰﾄﾞ出力
	var xBarcodeOutput;
	for (var xIndex = 0; xIndex < frmSearch.radBarcodeOutput.length; xIndex ++) {
		if (frmSearch.radBarcodeOutput[xIndex].checked) {
			xBarcodeOutput = frmSearch.radBarcodeOutput[xIndex].value
		}
	}
	csSetCookie("BarcodeOutput",xBarcodeOutput);
	
	//--- 検索条件
	var xKensakuJyouken;
	for (var xIndex = 0; xIndex < frmSearch.radKensakuJyouken.length; xIndex ++) {
		if (frmSearch.radKensakuJyouken[xIndex].checked) {
			xKensakuJyouken = frmSearch.radKensakuJyouken[xIndex].value
		}
	}
	csSetCookie("KensakuJyoken",xKensakuJyouken);		
}

//クッキー保存値取得
function asjGetCookie(){
	var jRadoVal;
	
	//出力設定
	var xOutput
	xOutput = csGetCookie("Output");
	if(xOutput==""){
		frmSearch.selOutput.value = 0;
	}else{
		frmSearch.selOutput.value = xOutput;
	}

	//--- 検索条件
	jRdoVal = csGetCookie("KensakuJyoken");
	if (jRdoVal == ''){jRdoVal=0}
	frmSearch.radKensakuJyouken[jRdoVal].checked = true;
	afChgKensakuJyouken();
	
	//--- ﾊﾞｰｺｰﾄﾞ出力
	jRdoVal = csGetCookie("BarcodeOutput");
	if (jRdoVal == ''){jRdoVal=0}
	frmSearch.radBarcodeOutput[jRdoVal].checked = true;	
}
-->
</script>

</head>

<%
    '変数宣言
    Dim aglngKigyoCd			    '所属企業コード
    Dim aglngTenpoCd			    '所属店舗コード
    Dim agstrTenpoNm			    '所属店舗名
    Dim agintTenpoKbn			    '店舗区分【0：店舗 1：本部】

    Dim agstrTenpoDataTbl()		    '店舗名保存配列
    Dim agintTenpoDataCnt		    '店舗名保存配列・件数
    Dim agstrBumonDataTbl()         '部門名保存配列
    Dim agintBumonDataCnt           '部門名保存配列・件数
    Dim agstrHattyuuBunruiDataTbl() '発注分類保存配列
    Dim agintHattyuuBunruiDataCnt   '発注分類保存配列・件数
    Dim agstrDaiBunruiDataTbl()     '大分類保存配列
    Dim agintDaiBunruiDataCnt       '大分類保存配列・件数
    Dim agstrTyuuBunruiDataTbl()    '中分類保存配列
    Dim agintTyuuBunruiDataCnt      '中分類保存配列・件数
    Dim agintKeihiFlg				'経費科目食材表示フラグ【0：True 1：False】
	Dim agstrDateF                  '決算日より求めた月度初日
	Dim agstrDateT                  '決算日より求めた月度最終日
    
	call asMain()
	
	'DB切断
	call cfCloseDatabase()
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
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 田代
'*            : Rev 13.7.25 検索条件(経費科目食材)追加対応 by 森川
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if
	
	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
    agstrTenpoNm = Session("wk_BrcName")    '店舗名
    

	'閉店店舗基準日取得
	select case cfGetKijunbi(aglngKigyoCd,agstrDateF,false)
	case SQL_NG
		call asErrorHTML(99)
		exit sub
	end select
	
	'店舗区分を取得
	if afGetTenpoKbn() = false then exit sub
	
	'本部の場合のみ店舗マスタの情報取得
	if (agintTenpoKbn = "1") then
	    select case cfGetTenpo(aglngKigyoCd,agstrDateF,"",agintTenpoDataCnt,agstrTenpoDataTbl,false)
		case SQL_DATA_NONE
			call asErrorHTML(0)
			exit sub
		case SQL_NG
			call asErrorHTML(99)
			exit sub
		end select
	else
	    Redim agstrTenpoDataTbl(1,0)		'店舗名保存配列
	    agstrTenpoDataTbl(0,0) = aglngTenpoCd
	    agstrTenpoDataTbl(1,0) = agstrTenpoNm
        agintTenpoDataCnt = 1		        '店舗名保存配列・件数
	end if
	
	'部門マスタの情報取得
	if afGetBumon() = false then exit sub
	
	'発注分類マスタの情報取得
    if afGetHattyuuBunrui() = false then exit sub

	'大分類マスタの情報取得
    if afGetDaiBunrui() = false then exit sub

	'中分類マスタの情報取得
    if afGetTyuuBunrui() = false then exit sub
    
    '在庫コントロールの存在チェック
	if afChkZaikoControl(agintKeihiFlg) = false then exit sub
		
	
	if cint(agintTenpoKbn)=1 then
		call csOpenTenpoSubWin_select()
	end if
	
    'HTML作成
	call asMakeHTML
	
End Sub

Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 田代
'*  　　　　  : 2008/07/23 Rev 8.7.23 閉店店舗対応 by M.Iiduka
'*  　　　　  : 2011/04/20 Rev 11.4.20 ﾊﾞｰｺｰﾄﾞ出力機能追加 by 高木 
'*            : Rev 13.7.25 検索条件(経費科目食材)追加対応 by 森川
'*            : Rev 14.8.26  検索条件(半製品)追加対応 by 末永
'*            : Rev 14.10.20 記入表（３列）追加対応 by 末永
'************************************************************************
Dim xColSpan
%>
	<!--HTML本文開始-->
	<body onload="frmSearch.radKensakuJyouken[0].focus();asjGetCookie();
	csChgSecondListValue(frmSearch.selBumon,'0',null,false,true,valBumon,txtBumon,cntBumon);
	afChgOutput();
<% if agintHattyuuBunruiDataCnt <> 0 then %>
	csChgSecondListValue(frmSearch.selHattyuuBunrui,'0',null
	,false,true,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui);
	frmSearch.selHattyuuBunrui[0].selected=true;
<% end if %>	
<% if agintDaiBunruiDataCnt <> 0 then %>
	csChgSecondListValue(frmSearch.selTyuuBunrui,'0'
    ,null,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui);
<% end if %>
    " onunload="asWindowChk();">
	<% 'FC統合版棚卸記入表をコール %>
    <form action="crw.asp" method="post" name="frmSearch" target="fraPreview" onsubmit="return false">
	
	<!--検索条件-->
	<table width="420px" border="1" cellspacing="1" cellpadding="2" align="center"
		bordercolor="<% = GG_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" 
		bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		<!--検索条件-->
		<% 
		if agintTenpoKbn = "1" then
			xColSpan = 2
		else
			xColSpan = 1
		end if 
		%>
		<tr>
		    <td nowrap width="85px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">検索条件</font></td>
			<td nowrap width="255px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="<%=xColSpan%>">
				<input type="radio" name="radKensakuJyouken" value="0" checked 
				    onclick="frmSearch.radKensakuJyouken.value=this.value;afChgKensakuJyouken();">コード順
				<input type="radio" name="radKensakuJyouken" value="1" 
				    onclick="frmSearch.radKensakuJyouken.value=this.value;afChgKensakuJyouken();">分類順</td>
		    <td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">出力設定</font></td>
			<td nowrap width="180px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selOutput" style="width:170px" onchange="afChgOutput();">
					<%
					'アイビー要望の帳票名称
					' 通常の記入表 ⇒ 記入表Ｂ
					' 記入欄３列の記入表 ⇒ 記入表Ａ
					%>
					<OPTION value="3" SELECTED>記入表Ａ</OPTION>
					<OPTION value="0">記入表Ｂ</OPTION>
					<OPTION value="1">ﾊﾞｰｺｰﾄﾞ（ＣＯＤＥ１２８）</OPTION>
					<OPTION value="2">ﾊﾞｰｺｰﾄﾞ（ＪＡＮ）</OPTION>
				</select></td>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="80px">
				<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px" id="reset1" 
					name="btnReset" onclick="reset();afSetDefault();asWindowChk();asjGetCookie();afChgOutput();"></td></tr>
	    <!--店舗データ-->
		<tr> 
			<td width="85px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>店舗名</font></td> 
			<td nowrap bgcolor=<% = GG_TABLE_FIELD %>>
<% if agintTenpoKbn = "1" then %>	    
				<select name="selTenpo" style="WIDTH:195px" size="1"
				 onchange="afChgTenpo();">
<% call csMakeList(agstrTenpoDataTbl,0,1,"NOSELECT",false,agintTenpoDataCnt) %>
				</select>
<% else %>
                <%=agstrTenpoNm%>
                <input type="hidden" name="selTenpo" value=<%=aglngTenpoCd%>>    
<% end if %>
            </td>
            <% if agintTenpoKbn = "1" then %>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="80px" align="right">
				<input type="button" name="btnTenpo" onclick="csOpenTenpoSubWin_select('frmSearch.selTenpo',<%=aglngKigyoCd%>,'<%=agstrDateF%>','',0,'','afChgTenpo()',4)" style="WIDTH:100%" value="店舗検索">
			</td>
			<% end if %>
        <!--部門名-->
			<td width="80px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>部門名</font></td>
			<td nowrap bgcolor=<% = GG_TABLE_FIELD %> colspan="2">
				<select name="selBumon" style="WIDTH:260px" size="1">
				</select></td></tr>
        <!--発注分類-->
		<% 
		if agintTenpoKbn = "1" then
			xColSpan = 5
		else
			xColSpan = 4
		end if 
		%>
		<tr> 
			<td width="85px" nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>発注分類</font></td> 
			<td nowrap bgcolor=<% = GG_TABLE_FIELD %> colspan="<%=xColSpan%>">
				<select name="selHattyuuBunrui" style="WIDTH:275px">
<% if agintHattyuuBunruiDataCnt = 0 then %>
                    <option value="NOSELECT" selected>選択なし</option>
<% end if %>
				</select></td></tr>
        <tr>
        <!--食材大分類-->
		<% 
		if agintTenpoKbn = "1" then
			xColSpan = 2
		else
			xColSpan = 1
		end if 
		%>
		    <td width='85px' nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>食材大分類</font></td>
		    <td nowrap valign='top' bgcolor=<% = GG_TABLE_FIELD %> colspan="<%=xColSpan%>">
		        <select name='selDaiBunrui' style='WIDTH:255px' size='1' disabled
                    onchange='csChgSecondListValue(frmSearch.selTyuuBunrui,frmSearch.selDaiBunrui.selectedIndex,null,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui);'>
<% call csMakeList(agstrDaibunruiDataTbl,0,1,"NOSELECT",true,agintDaibunruiDataCnt) %>
		        </select></td>
        <!--食材中分類-->
		    <td width='80px' nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>食材中分類</font></td>
		    <td nowrap valign='top' bgcolor=<% = GG_TABLE_FIELD %> colspan="2">
		        <select name='selTyuuBunrui' style='WIDTH:260px' size='1' disabled>
<% if agintDaiBunruiDataCnt = 0 then %>
                    <option value="NOSELECT">選択なし</option>
<% end if %>
		        </select></td></tr>
		<!--■ﾊﾞｰｺｰﾄﾞ出力-->
		<% 
		if agintTenpoKbn = "1" then
			xColSpan = 5
		else
			xColSpan = 4
		end if 
		%>
		<tr>
		    <td width='85px' nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>ﾊﾞｰｺｰﾄﾞ出力</font></td>
			<td nowrap width="335px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="<%=xColSpan%>">
				<input type="radio" name="radBarcodeOutput" value="0" checked 
				    onclick="frmSearch.radBarcodeOutput.value=this.value;">店舗CD
				<input type="radio" name="radBarcodeOutput" value="1" 
				    onclick="frmSearch.radBarcodeOutput.value=this.value;">発注分類CD
				<input type="radio" name="radBarcodeOutput" value="2" 
				    onclick="frmSearch.radBarcodeOutput.value=this.value;">店舗CD/発注分類CD
			</td>
		</tr>
		<!--経費科目食材-->
<% if agintKeihiFlg = 0 then %>
		<tr>
			<td width='85px' nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>経費科目食材</font></td>
			<td nowrap width="335px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="<%=xColSpan%>">
				<input type="radio" value="0" name="rdoChkKeihi" onclick="hidChkKeihi.value=0" checked >含まない
				<input type="radio" value="1" name="rdoChkKeihi" onclick="hidChkKeihi.value=1" >含む
				<input type="hidden" name="hidChkKeihi" value="0">
			</td>
		</tr>
<% else %>
		<input type="hidden" name="hidChkKeihi" value="1">
<% end if %>
        <!--半製品-->
        <tr>
			<td width='85px' nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>半製品</font></td>
			<td nowrap width="335px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="<%=xColSpan%>">
				<input type="radio" value="0" name="rdoChkHanseihin" onclick="hidChkHanseihin.value=0" checked >含まない
				<input type="radio" value="1" name="rdoChkHanseihin" onclick="hidChkHanseihin.value=1" >含む
				<input type="hidden" name="hidChkHanseihin" value="0">
			</td>            
        </tr>
        
	    <input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
        <input type="hidden" name="hidSysDate" value="<%= Format(now,"yyyy/mm/dd")%>">
	</table>	

	</form>
	</body>
	</html>
<%
End Sub

function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	apstrSQL = "SELECT M_店舗.店舗区分"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND	M_店舗.店舗CD = " & aglngTenpoCd
			 
	select case cfGetSearchData(apstrSQL,agintTenpoKbn,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetTenpoKbn(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr190")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 田代
'*  　　　　  : 2008/07/23 Rev 8.7.23 閉店店舗対応 by M.Iiduka
'************************************************************************
    Dim apstrSQL				'SQL文
    Dim xTemp
	Dim xTempData()
	Dim apstrTempDay
	Dim apstrMonth

	afGetTenpo = false
	
	'本日月度の最終日取得(決算日より求める)
	apstrSQL = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(apstrSQL,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr190")
		call asErrorHTML(99)
		exit function
	end select
	
	apstrTempDay=cfSetDatetime

	call csGetGetudo(apstrTempDay,xTempData(0,0),xTempData(1,0),apstrMonth)	'月度取得
	call csGetGetudoDate(apstrMonth,xTempData(0,0),xTempData(1,0),agstrDateF,agstrDateT) '月度開始日取得
	
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 "
	apstrSQL = apstrSQL & " FROM M_店舗 "
	apstrSQL = apstrSQL & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSQL = apstrSQL & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSQL = apstrSQL & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	apstrSQL = apstrSQL & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	apstrSQL = apstrSQL & " ELSE '9999/99/99' END)>='" & agstrDateF & "'"
	apstrSQL = apstrSQL & " ORDER BY M_店舗.店舗CD"

	select case cfMkArraySearchData(apstrSQL,agintTenpoDataCnt,agstrTenpoDataTbl,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetTenpo(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr190")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTenpo = true
End function

function afGetBumon()
'************************************************************************
'*  関数名　　: function afGetBumon() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部門データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 田代
'*            : Rev 13.11.29 部門「未設定」削除、発注分類「未設定」削除＆表示方法変更 by 酒匂  
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetBumon = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 店舗CD,部門CD,部門名称"
	apstrSQL = apstrSQL & " FROM M_部門"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	'apstrSQL = apstrSQL & " UNION SELECT 店舗CD,0 AS 部門CD,'未設定' AS 部門名称"
	'apstrSQL = apstrSQL & " FROM M_店舗"
	'apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " ORDER BY 店舗CD,部門CD"

	select case cfMkArraySearchData(apstrSQL,agintBumonDataCnt,agstrBumonDataTbl,false)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetBumon(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr190")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	end select

    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valBumon"								        '部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtBumon"									        '部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntBumon"								        '部門リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoDataTbl,cgintFirst)					        '配列セット(店舗)
	call csMoveArray(agstrBumonDataTbl,cgintSecond)					        '配列セット(部門)
	call csMakeSecondArray(SQL_SUCCESS,agintTenpoDataCnt,0,0,1,2)	        'Java配列セット
	call csChgSecondListValue
	
	afGetBumon = true

End function

function afGetHattyuuBunrui()
'************************************************************************
'*  関数名　　: function afGetHattyuuBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の発注分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 田代
'*            : Rev 13.11.29 部門「未設定」削除、発注分類「未設定」削除＆表示方法変更 by 酒匂  
'************************************************************************
    Dim apstrSQL				'SQL文
    Dim apstrTempTbl()          'データ取得用テンポラリ
    Dim aplngIdx                'ループカウンタ

	afGetHattyuuBunrui = false
	
	if cstr(agintTenpoKbn) = "1" then
	'本部
		apstrSQL = "SELECT 店舗CD,発注分類CD,発注分類名称,0 FROM M_発注分類"
		apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
		apstrSQL = apstrSQL & " UNION ALL"
		apstrSQL = apstrSQL & " SELECT M_店舗.店舗CD,M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称,1"
		apstrSQL = apstrSQL & " FROM M_業態発注分類 RIGHT JOIN M_店舗 ON M_業態発注分類.企業CD = M_店舗.企業CD"
		apstrSQL = apstrSQL & " AND M_業態発注分類.業態CD=M_店舗.業態CD"
		apstrSQL = apstrSQL & " WHERE M_業態発注分類.企業CD=" & aglngKigyoCd
		'apstrSQL = apstrSQL & " UNION ALL"
		'apstrSQL = apstrSQL & " SELECT 店舗CD,0 as 発注分類CD,'未設定' as 発注分類名称,-1"
		'apstrSQL = apstrSQL & " FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd
		apstrSQL = apstrSQL & " ORDER BY 1,4,2"
	else
	'店舗
		apstrSQL = "SELECT 店舗CD,発注分類CD,発注分類名称,0 FROM M_発注分類"
		apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd
		apstrSQL = apstrSQL & " UNION ALL"
		apstrSQL = apstrSQL & " SELECT M_店舗.店舗CD,M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称,1"
		apstrSQL = apstrSQL & " FROM M_業態発注分類 RIGHT JOIN M_店舗 ON M_業態発注分類.企業CD=M_店舗.企業CD"
		apstrSQL = apstrSQL & " AND M_業態発注分類.業態CD=M_店舗.業態CD"
		apstrSQL = apstrSQL & " WHERE M_業態発注分類.企業CD=" & aglngKigyoCd
		apstrSQL = apstrSQL & " AND M_店舗.店舗CD=" & aglngTenpoCd
		'apstrSQL = apstrSQL & " UNION ALL"
		'apstrSQL = apstrSQL & " SELECT 店舗CD,0 as 発注分類CD,'未設定' as 発注分類名称,-1"
		'apstrSQL = apstrSQL & " FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd
		'apstrSQL = apstrSQL & " AND 店舗CD=" & aglngTenpoCd
		apstrSQL = apstrSQL & " ORDER BY 1,4,2"
	end if
	
	select case cfMkArraySearchData(apstrSQL,agintHattyuuBunruiDataCnt,apstrTempTbl,false)
	case SQL_SUCCESS
		ReDim agstrHattyuuBunruiDataTbl(2,Ubound(apstrTempTbl,2))
		for aplngIdx=0 to ubound(apstrTempTbl,2)
			if cint(apstrTempTbl(3,aplngIdx)) = 1 then
			'業態発注分類
				agstrHattyuuBunruiDataTbl(0,aplngIdx) = apstrTempTbl(0,aplngIdx)
				agstrHattyuuBunruiDataTbl(1,aplngIdx) = "G" & apstrTempTbl(1,aplngIdx)
				agstrHattyuuBunruiDataTbl(2,aplngIdx) = "(業態)" & apstrTempTbl(2,aplngIdx)
			else
			'発注分類
				agstrHattyuuBunruiDataTbl(0,aplngIdx) = apstrTempTbl(0,aplngIdx)
				agstrHattyuuBunruiDataTbl(1,aplngIdx) = apstrTempTbl(1,aplngIdx)
				agstrHattyuuBunruiDataTbl(2,aplngIdx) = apstrTempTbl(2,aplngIdx)
			end if
		next
	case SQL_DATA_NONE
	    afGetHattyuuBunrui = true
	    exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetHattyuuBunrui(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr190")
		exit function
	end select
	
    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valHattyuuBunrui"								'発注分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtHattyuuBunrui"									'発注分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntHattyuuBunrui"								'発注分類リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoDataTbl,cgintFirst)					        '配列セット(店舗)
	call csMoveArray(agstrHattyuuBunruiDataTbl,cgintSecond)					'配列セット(発注分類)
	call csMakeSecondArray(SQL_SUCCESS,agintTenpoDataCnt,0,0,1,2)	        'Java配列セット
	call csChgSecondListValue

	afGetHattyuuBunrui = true
	
End function

function afGetDaiBunrui()
'************************************************************************
'*  関数名　　: function afGetDaiBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の大分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetDaiBunrui = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 大分類CD,大分類名称"
	apstrSQL = apstrSQL & " FROM M_大分類"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
'DEL 02/03/18 TASHIRO 食材分類から"未設定"を外す -S-
'	apstrSQL = apstrSQL & " UNION SELECT 0 AS 大分類CD,'未設定' AS 大分類名称"
'	apstrSQL = apstrSQL & " FROM M_企業"
'	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
'DEL 02/03/18 TASHIRO 食材分類から"未設定"を外す -E-
	apstrSQL = apstrSQL & " ORDER BY 大分類CD"

	select case cfMkArraySearchData(apstrSQL,agintDaiBunruiDataCnt,agstrDaiBunruiDataTbl,false)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetDaiBunrui(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr190")
		exit function
	end select
	
	afGetDaiBunrui = true
	
End function

function afGetTyuuBunrui()
'************************************************************************
'*  関数名　　: function afGetTyuuBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の中分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 田代
'*  更新履歴　: 2002/04/17 Ver 002 中分類がなくてもOK  by みやぎ
'************************************************************************
    Dim apstrSQL				'SQL文
	Dim apstrKekka
	
	afGetTyuuBunrui = false
	
	if agintDaiBunruiDataCnt <> 0 then
	    '企業仕入先マスタからデータ取得
	    apstrSQL = "SELECT 大分類CD,中分類CD,中分類名称"
	    apstrSQL = apstrSQL & " FROM M_中分類"
	    apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
'DEL 02/03/18 TASHIRO 食材分類から"未設定"を外す -S-
'	    apstrSQL = apstrSQL & " UNION SELECT 大分類CD,0 AS 中分類CD,'未設定' AS 中分類名称"
'	    apstrSQL = apstrSQL & " FROM M_大分類"
'	    apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
'	    apstrSQL = apstrSQL & " UNION SELECT 0 AS 大分類CD,0 AS 中分類CD,'未設定' AS 中分類名称"
'	    apstrSQL = apstrSQL & " FROM M_企業"
'	    apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
'DEL 02/03/18 TASHIRO 食材分類から"未設定"を外す -E-
	    apstrSQL = apstrSQL & " ORDER BY 大分類CD,中分類CD"

	    select case cfMkArraySearchData(apstrSQL,agintTyuuBunruiDataCnt,agstrTyuuBunruiDataTbl,false)
	    case SQL_SUCCESS
			apstrKekka = SQL_SUCCESS
	    case SQL_DATA_NONE
			'02/04/16 miyagi 
			apstrKekka = SQL_DATA_NONE
	    case SQL_NG
	    'エラー
	    	call asErrorHTML(99)
	    	call csOutputLogTxt(err.number, "afGetTyuuBunrui(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr190")
	    	exit function
	    end select
	
        '親子ドロップダウンリスト用配列作成
	    cgstrSecondValueNm	= "valTyuuBunrui"								        '中分類リストボックスVALUE JAVA格納配列名
	    cgstrSecondTextNm = "txtTyuuBunrui"									        '中分類リストボックスTEXT JAVA格納配列名
	    cgstrSecondCountNm	= "cntTyuuBunrui"								        '中分類リスト組織上位毎カウント JAVA格納配列名
	    call csMoveArray(agstrDaiBunruiDataTbl,cgintFirst)					        '配列セット(大分類)
	    call csMoveArray(agstrTyuuBunruiDataTbl,cgintSecond)					    '配列セット(中分類)
	    call csMakeSecondArray(apstrKekka,agintDaiBunruiDataCnt,0,0,1,2)	        'Java配列セット
	    call csChgSecondListValue
    end if
    
	afGetTyuuBunrui = true
	
End function

function afChkZaikoControl(ByRef apintKeihiFlg)
'************************************************************************
'*  関数名　　: function afChkZaikoControl() 
'*  版数　　　: 001
'*  機能概要　: 経費科目在庫計上区分の取得
'*  引数　　　: apintKeihiFlg:経費科目食材表示フラグ(0:True 1:False)
'*  戻り値　　:True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'*            : Rev 13.7.25 検索条件(経費科目食材)追加対応 by 森川
'************************************************************************
    Dim apstrSQL				'SQL文
    Dim apstrWork               'ワーク

    afChkZaikoControl = false
    
    apstrSQL = "SELECT 経費科目在庫計上区分 FROM M_在庫ｺﾝﾄﾛｰﾙ"
    apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
    
    select case cfGetSearchData(apstrSQL,apstrWork,false)
    case SQL_SUCCESS
		if cint(apstrWork) = 0 then 
			apintKeihiFlg = 0
		else 
			apintKeihiFlg = 1
		end if
		
	case SQL_DATA_NONE
		call asErrorHTML(2)
		exit function
	case SQL_NG
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afChkZaikoControl(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr190")
		exit function
    end select
    
    afChkZaikoControl = true
    
end function        

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 田代
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<script language="JavaScript">
<!--
//検索実行
function afSearch()
{
	parent.fraList.frmSearch.action='crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
	parent.fraList.frmSearch.submit();
}

//初期値設定
function afSetDefault()
{
    afChgKensakuJyouken();
	csChgSecondListValue(frmSearch.selBumon,'0',null,false,true,valBumon,txtBumon,cntBumon);
<% if agintHattyuuBunruiDataCnt <> 0 then %>
	csChgSecondListValue(frmSearch.selHattyuuBunrui,'0',null
	,false,true,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui);
<% end if %>	
<% if agintDaiBunruiDataCnt <> 0 then %>
	csChgSecondListValue(frmSearch.selTyuuBunrui,'0'
    ,null,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui);
<% end if %>
}

//検索条件変更時、大分類と中分類の表示・非表示を切り替える
function afChgKensakuJyouken()
{
    var apstrHtml="";

    if (frmSearch.radKensakuJyouken[0].checked == true) {
        frmSearch.selDaiBunrui.disabled = true;
        frmSearch.selTyuuBunrui.disabled = true;
        frmSearch.selDaiBunrui.value = "NOSELECT";
        csChgSecondListValue(frmSearch.selTyuuBunrui,frmSearch.selDaiBunrui.selectedIndex
            ,null,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui);
    }else{
        frmSearch.selDaiBunrui.disabled = false;
        frmSearch.selTyuuBunrui.disabled = false;
    }
}
//店舗変更時
function afChgTenpo()
{
<% if agintTenpoKbn = "1" then %>
	//親子コンボ
	csChgSecondListValue(frmSearch.selBumon,frmSearch.selTenpo.selectedIndex,null
	,false,true,valBumon,txtBumon,cntBumon);
	<% if agintHattyuuBunruiDataCnt <> 0 then %>
	//発注分類
	var selHattyuuBunrui = frmSearch.selHattyuuBunrui;
    for (idx = 0; idx < selHattyuuBunrui.options.length; idx++) {
	    if (selHattyuuBunrui.options[idx].selected) {
		    selHattyuuBunrui.options[idx].selected = false;
	    }
    }
	csChgSecondListValue(frmSearch.selHattyuuBunrui,frmSearch.selTenpo.selectedIndex,null,false,true,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui);
	<% end if %>
<% end if %>
}
//出力設定="記入表"の場合、ﾊﾞｰｺｰﾄﾞ出力の項目を選択不可とする
function afChgOutput()
{
	if (frmSearch.selOutput.value == 0 || frmSearch.selOutput.value == 3){
		frmSearch.radBarcodeOutput[0].disabled = true;
		frmSearch.radBarcodeOutput[1].disabled = true;
		frmSearch.radBarcodeOutput[2].disabled = true;
	}else{
		frmSearch.radBarcodeOutput[0].disabled = false;
		frmSearch.radBarcodeOutput[1].disabled = false;
		frmSearch.radBarcodeOutput[2].disabled = false;
	}
}
-->
</script>