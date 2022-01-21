<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 検索部を表示
'*  備考        :
'*  更新履歴    : 2002/02/28 Ver 001 版数を001とする  by 田代
'*              : 2005/04/17 Ver 002 科目追加対応  by toho大森
'*              : 2005/10/11 Rev 5.10.11 客注対応 by 安倍
'*              : 2006/08/28 Rev 6.8.28 店舗内の別部門への振替が出来ない不具合に対応 by 山村
'*              : Rev 21.12.27 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.1.21 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//デフォルト表示件数の取得
function asSetKensu()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu==""){
		apintKensu=15;
	}

	parent.fraList.frmSearch.selHyojiKensuList.value = apintKensu
//	parent.fraList.frmSearch.submit();
}
-->
</script>
</head>

<%
    '変数宣言
    Dim aglngKigyoCd			        '所属企業コード
    Dim aglngTenpoCd			        '所属店舗コード
    Dim agstrTenpoNm			        '所属店舗名
    Dim agintTenpoKbn			        '店舗区分【0：店舗 1：本部】

	Dim agstrSessionID                  'セッションID   
	Dim agstrSysDate                    'システム日付

    Dim agstrTenpoDataTbl()		        '店舗名保存配列
    Dim agintTenpoDataCnt		        '店舗名保存配列・件数
    Dim agstrBumonDataTbl()             '部門名保存配列
    Dim agintBumonDataCnt               '部門名保存配列・件数
    
    Dim agstrShimeNengetsu              '在庫締年月
    Dim agstrKessanbi                   '決算日
    Dim agintGetsudoFlg                 '月度フラグ
    Dim agstrTaisyoubiFrom              '対象日(From)
    Dim agstrTaisyoubiTo                '対象日(To)

    Dim aglngKamokuCd					'科目CD
    Dim agstrKamokuNm					'科目名称
    Dim agstrKamokuDataTbl()            '科目名保存配列
    Dim agintKamokuDataCnt              '科目名保存配列・件数

	Dim aglngHyojiKensu					'表示件数

	Call csSetCookie
	Call csGetCookie
	call asMain()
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
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*  更新履歴　: 2005/04/17 Ver 002 科目追加対応  by toho大森
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
    agstrTenpoNm = Session("wk_BrcName")    '店舗名
    
	agstrSessionID	= session.SessionID     'セッションID   
	agstrSysDate = left(cfSetDatetime(),10) 'システム日付

	aglngHyojiKensu = Request("selHyojiKensuList")

	'店舗区分を取得
	if afGetTenpoKbn() = false then exit sub

	'店舗マスタの情報取得
	if afGetTenpo() = false then exit sub
		
	'部門マスタの情報取得
	if afGetBumon() = false then exit sub

	'科目マスタの情報取得
	if afGetKamoku() = false then exit sub

	'決算日の取得
    if afGetKessanbi() = false then exit sub
	
	'在庫コントロールの存在チェック
	if afChkZaikoControl() = false then exit sub
	
	'対象範囲の取得
    Call afSetTaisyouHanni()
	
    'HTML作成
	call asMakeHTML
	
End Sub

Sub asMakeHTML()
'************************************************************************
'*  関数名      : Sub asMakeHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2002/02/28 Ver 001 版数を001とする  by 田代
'*              : 2005/04/17 Ver 002 科目追加対応  by toho大森
'*              : 2005/10/11 Rev 5.10.14 客注対応 by 安倍
'*              : Rev 21.12.27 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim Idx
%>
	<!--HTML本文開始-->
	<body onload="frmSearch.selHyojiKensuList.focus();asSetKensu();
	csChgSecondListValue(frmSearch.selSakiBumon,frmSearch.selSakiTenpo.selectedIndex,null,true,true,valBumon,txtBumon,cntBumon);
	csChgSecondListValue(frmSearch.selMotoBumon,frmSearch.selMotoTenpo.selectedIndex,null,true,true,valBumon,txtBumon,cntBumon);">
    <form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件-->
	<table width="580px" border="1" cellspacing="1" cellpadding="2" align="center"
		bordercolor="<% = GG_TABLE_BORDERCOLOR %>"
		bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>"
		bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		<!--検索結果表示件数-->
		<tr>
			<td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>">
				<font color="white">振替区分</font>
			</td>
			<td nowrap width="280px" height="20px" colspan="2" bgcolor="<% = GG_TABLE_FIELD %>">
				<input type="radio" name="radFurikaeKbn" value="0" 
					onclick="frmSearch.radFurikaeKbn.value=this.value;">本部振替
				<input type="radio" name="radFurikaeKbn" value="1" 
					onclick="frmSearch.radFurikaeKbn.value=this.value;">振替　　<!-- 文字数を合わせるために全角空白を2文字つけています -->
				<input type="radio" name="radFurikaeKbn" value="2" checked
					onclick="frmSearch.radFurikaeKbn.value=this.value;">全て　　<!-- 文字数を合わせるために全角空白を2文字つけています -->
			</td>
			<td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>">
				<font color="white">表示件数</font>
			</td>
			<td nowrap width="100px" bgcolor="<% = GG_TABLE_FIELD %>">
				<select id="selHyojiKensuList" name="selHyojiKensuList" style="WIDTH:45px">
		<%			For Idx = 5 To 25 Step 5 %>
		<%				If Idx = aglngHyojiKensu Then %>
							<option value=<%=Idx%> checked><%=Idx%></option>
		<%				Else %>
							<option value=<%=Idx%>><%=Idx%></option>
		<%				End If %>
		<%			Next %>
				</select>
				<font color="black">件</font>
			</td>
		</tr>
		<!--振替日-->
		<tr>
			<td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>">
				<font color="white">振替日</font>
			</td>
			<td nowrap width="460px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="4">
<% call afCrtHtml_InputDate("selYearFrom","selMonthFrom","selDayFrom","lblFromYoubi","afGetYoubi_From()")%>
                ～
<% call afCrtHtml_InputDate("selYearTo","selMonthTo","selDayTo","lblToYoubi","afGetYoubi_To()")%>
			</td>
		</tr>
		<!--振替元店舗データ-->
		<tr> 
			<td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">振替元店舗</font></td> 
			<td width="460px" colspan="4" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selMotoTenpo" style="WIDTH:80%" size="1" onchange="
				 csChgSecondListValue(frmSearch.selMotoBumon,frmSearch.selMotoTenpo.selectedIndex,null
				 ,true,true,valBumon,txtBumon,cntBumon);
				 ">
<% call csMakeList(agstrTenpoDataTbl,0,1,"NOSELECT",true,agintTenpoDataCnt) %>
				</select>
			</td>    
		</tr>
		<tr>
		<!--振替元部門名-->
			<td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">振替元部門</font></td>
			<td width="460px" colspan="4" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selMotoBumon" style="WIDTH:80%" size="1">
				</select></td></tr>
		<!--振替先店舗データ-->
		<tr> 
			<td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">振替先店舗</font></td> 
			<td width="460px" colspan="4" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selSakiTenpo" style="WIDTH:80%" size="1" onchange="
				 csChgSecondListValue(frmSearch.selSakiBumon,frmSearch.selSakiTenpo.selectedIndex,null
				 ,true,true,valBumon,txtBumon,cntBumon);
				 ">
<% call csMakeList(agstrTenpoDataTbl,0,1,"NOSELECT",true,agintTenpoDataCnt) %>
				</select>
			</td>    
		</tr>
		<tr>
		<!--振替先部門名-->
			<td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">振替先部門</font></td>
			<td width="460px" colspan="4" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selSakiBumon" style="WIDTH:80%" size="1">
				</select></td></tr>
		<!--振替区分-->
		<tr>
		<!--科目データ-->
			<td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>">
				<font color="white">科目</font></td>
			<td width="460px" colspan="4" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<select name="selKamoku" style="WIDTH:80%" size="1">
				<% call csMakeList(agstrKamokuDataTbl,0,1,"NOSELECT",true,agintKamokuDataCnt) %>
				</select>
			</td>
		</tr>
	</table>
	<table width="580px" border="1" cellspacing="1" cellpadding="2" align="center"
		bordercolor="<% = GG_TABLE_BORDERCOLOR %>"
		bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>"
		bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>" style="border-top: 0;">
		<!-- 管理番号 -->
		<tr>
			<td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>" style="border-top: 0;">
				<font color="white">管理番号</font>
			</td>
			<td nowrap width="100px" bgcolor="<% = GG_TABLE_FIELD %>" style="border-top: 0;">
				<input type="text" style="width:100%;text-align:right" name="txtKanriNumber" maxlength="10">
			</td>
			<td nowrap width="270px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2" style="border-top: 0;">
				<input type="radio" value="0" name="radKanriNumberSel" checked
					onclick="frmSearch.radKanriNumberSel.value=this.value;">全て
				<input type="radio" value="1" name="radKanriNumberSel"
					onclick="frmSearch.radKanriNumberSel.value=this.value;">管理番号有り
				<input type="radio" value="2" name="radKanriNumberSel"
					onclick="frmSearch.radKanriNumberSel.value=this.value;">管理番号無し
			</td>
			<td align="center" nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="90px" style="border-top: 0;">
				<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px" id="reset1" name="btnReset"
				onclick="reset();asSetKensu();afGetYoubi_From();afGetYoubi_To();
				 csChgSecondListValue(frmSearch.selSakiBumon,frmSearch.selSakiTenpo.selectedIndex,null
				 ,true,true,valBumon,txtBumon,cntBumon);
				 csChgSecondListValue(frmSearch.selMotoBumon,frmSearch.selMotoTenpo.selectedIndex,null
				 ,true,true,valBumon,txtBumon,cntBumon);
				 ">
			</td>
		</tr>

		<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
		<input type="hidden" name="hidSysDate" value="<%= Format(now,"yyyy/mm/dd")%>">
		<input type="hidden" name="hidRcdNumber" value="0">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidUpFlg" value="0">
		<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
		<input type="hidden" name="hidSysDate" value="<% = agstrSysDate %>">				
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
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	apstrSQL = "SELECT M_店舗.店舗区分"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND	M_店舗.店舗CD = " & aglngTenpoCd
			 
	select case cfGetSearchData(apstrSQL,agintTenpoKbn,True)
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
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
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpo = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 店舗CD,店舗名称 "
	apstrSQL = apstrSQL & " FROM M_店舗 "
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " ORDER BY 店舗CD"

	select case cfMkArraySearchData(apstrSQL,agintTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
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
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetBumon = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 店舗CD,部門CD,部門名称"
	apstrSQL = apstrSQL & " FROM M_部門"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " UNION SELECT 店舗CD,0 AS 部門CD,'未設定' AS 部門名称"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " ORDER BY 店舗CD,部門CD"

	select case cfMkArraySearchData(apstrSQL,agintBumonDataCnt,agstrBumonDataTbl,True)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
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

function afGetKamoku()
'************************************************************************
'*  関数名　　: function afGetKamoku() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の科目データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2005/04/17 Ver 001 版数を001とする  by toho大森
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetKamoku = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 科目CD,科目名称"
	apstrSQL = apstrSQL & " FROM M_科目"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND 集計区分 = 0"
	apstrSQL = apstrSQL & " ORDER BY 科目CD"

	select case cfMkArraySearchData(apstrSQL,agintKamokuDataCnt,agstrKamokuDataTbl,True)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select
	
	afGetKamoku = true

End function

function afGetKessanbi()
'************************************************************************
'*  関数名　　: function afGetKessanbi()
'*  版数　　　: 001
'*  機能概要　: 決算日の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL                'SQL文
    Dim apintTempDataCnt        'データ件数
    Dim apstrTempDataTbl()      'データ

    afGetKessanbi = false

    '店舗マスタからデータ取得
    apstrSQL = "SELECT 決算日,月度ﾌﾗｸﾞ"
    apstrSQL = apstrSQL & " FROM M_企業"
    apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd

    select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,True)
    case SQL_DATA_NONE
    '検索データ無し
        call asErrorHTML(2)
        exit function
    case SQL_NG
    'エラー
        call asErrorHTML(99)
        exit function
    end select

    agstrKessanbi = Right("00" & apstrTempDataTbl(0,0),2)       '決算日
    agintGetsudoFlg = apstrTempDataTbl(1,0)                     '月度ﾌﾗｸﾞ

    afGetKessanbi = true

end function

function afChkZaikoControl()
'************************************************************************
'*  関数名　　: function afChkZaikoControl() 
'*  版数　　　: 001
'*  機能概要　: 在庫締年月の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL				'SQL文

    afChkZaikoControl = false
    
    apstrSQL = "SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & aglngKigyoCd
    
    select case cfGetSearchData(apstrSQL,agstrShimeNengetsu,true)
    case SQL_SUCCESS
	case SQL_DATA_NONE
		call asErrorHTML(3)
		exit function
	case SQL_NG
		call asErrorHTML(99)
		exit function
    end select
    
    afChkZaikoControl = true
    
end function

sub afSetTaisyouHanni()
'************************************************************************
'*  関数名　　: sub afSetTaisyouHanni()
'*  版数　　　: 001
'*  機能概要　: 対象範囲の設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrShimebi        '締日
    Dim apstrGetsudo        '月度
    Dim apstrWork           'ワーク

    if agstrShimeNengetsu <> "" then
    '在庫締が行われている
        '対象範囲From(締年月の翌月度の開始日)
        Call csGetGetudoDate(LEFT(DATEADD("m",1,agstrShimeNengetsu & "/01"),7) _
            ,agstrKessanbi,agintGetsudoFlg,agstrTaisyoubiFrom,apstrWork)
        '対象範囲To(締年月の翌々月度の終了日)
        Call csGetGetudoDate(LEFT(DATEADD("m",2,agstrShimeNengetsu & "/01"),7) _
            ,agstrKessanbi,agintGetsudoFlg,apstrWork,agstrTaisyoubiTo)
    else
    '在庫締が行われてない
        'システム日付の月度を取得
        Call csGetGetudo(Format(now,"yyyy/mm/dd"),agstrKessanbi,agintGetsudoFlg,apstrGetsudo)
        '対象範囲From(システム日付の前月度の開始日)
        Call csGetGetudoDate(LEFT(DATEADD("m",-1,apstrGetsudo & "/01"),7) _
            ,agstrKessanbi,agintGetsudoFlg,agstrTaisyoubiFrom,apstrWork)
        '対象範囲To(システム日付の月度の終了日)
        Call csGetGetudoDate(apstrGetsudo,agstrKessanbi,agintGetsudoFlg,apstrWork,agstrTaisyoubiTo)
    end if

end sub

function afCrtHtml_InputDate(ByVal apstrYear,ByVal apstrMounth,ByVal apstrDate _
							,ByVal apstrYoubi,Byval apstrGetYoubi)
'************************************************************************
'*  関数名　　: function afCrtHtml_InputDate()
'*  版数　　　: 001
'*  機能概要　: 日付入力部のHtml作成
'*  引数　　　: ByVal apstrYear 年のオブジェクト名
'*  　　　　　: ByVal apstrMounth 月のオブジェクト名
'*  　　　　　: ByVal apstrDate 日のオブジェクト名
'*  　　　　　: ByVal apstrYoubi 曜日のオブジェクト名
'*  　　　　　: ByVal apstrGetYoubi 曜日取得関数名
'*  戻り値　　: 日付入力部のHtml
'*  備考　　　: デフォルトをシステム日付とする
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim aplngNow            'システム日付
    Dim aplngNow_Year       'システム日付(年)
    Dim aplngNow_Month      'システム日付(月)
    Dim aplngNow_Day        'システム日付(日)
    Dim aplngNow_Week       'システム日付(曜日)
    Dim aplngIdx            'ループカウンタ
    Dim apstrHtml           'HTML
    
    'システム日付の取得
    aplngNow = now
    aplngNow_Year = DatePart("yyyy",aplngNow) 
    aplngNow_Month = DatePart("m",aplngNow) 
    aplngNow_Day = DatePart("d",aplngNow) 
    aplngNow_Week = "(" & Format(now,"aaa") & ")"
    
	'年:システム日付-2～システム日付+2で表示
    Response.Write("<select name='" & apstrYear & "' size='1' style='HEIGHT: 20px; WIDTH: 55px' onchange='" & apstrGetYoubi & ";'>" & vbCrLf) 
    for aplngIdx = aplngNow_Year - ZAIKO_YEARRANGE to aplngNow_Year+1
        if aplngIdx = aplngNow_Year then
		    Response.Write("    <option value=" & aplngIdx & " selected>" & aplngIdx & "</option>" & vbCrLf)
        else
		    Response.Write("    <option value=" & aplngIdx & ">" & aplngIdx & "</option>" & vbCrLf)
        end if
    next
    Response.Write("</select>年" & vbCrLf)
    '月
    Response.Write("<select name='" & apstrMounth & "' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='" & apstrGetYoubi & ";'>" & vbCrLf)
    for aplngIdx = 1 to 12
        if aplngIdx = aplngNow_Month then
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & " selected>" & aplngIdx & "</option>" & vbCrLf)
        else
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & ">" & aplngIdx & "</option>" & vbCrLf)
        end if
    next
    Response.Write("</select>月" & vbCrLf)
    '日
    Response.Write("<select name='" & apstrDate & "' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='" & apstrGetYoubi & ";'>" & vbCrLf)
    for aplngIdx = 1 to 31
        if aplngIdx = aplngNow_Day then
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & " selected>" & aplngIdx & "</option>" & vbCrLf)
        else
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & ">" & aplngIdx & "</option>" & vbCrLf)
        end if
    next
    Response.Write("</select>日" & vbCrLf)
    '曜日
    Response.Write("<font id='" & apstrYoubi & "'>" & aplngNow_Week & "</font>" & vbCrLf)

	afCrtHtml_InputDate = apstrHtml

end function

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*  　　　　　: Rev 22.1.21 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
//表示件数セット
function asSetCookie(apintKensu)
{
	csSetCookie("DefaultKensu",apintKensu);
}

//検索実行
function afSearch()
{
    if (afErrorChk() == false){return;}
    asSetCookie(parent.fraList.frmSearch.selHyojiKensuList.value);
	parent.fraList.frmSearch.submit();
}

//対象年月日(From)の曜日取得
function afGetYoubi_From()
{
	<% csGetDayname "document.frmSearch.selYearFrom", _
					"document.frmSearch.selMonthFrom", _
					"document.frmSearch.selDayFrom","lblFromYoubi" %>
	return true;
}

//対象年月日(To)の曜日取得
function afGetYoubi_To()
{
	<% csGetDayname "document.frmSearch.selYearTo", _
					"document.frmSearch.selMonthTo", _
					"document.frmSearch.selDayTo","lblToYoubi" %>
	return true;
}

//検索実行
function afErrorChk()
{
	//対象日付(From)の妥当性チェック
	if (asChkDate(frmSearch.selYearFrom,frmSearch.selMonthFrom,frmSearch.selDayFrom)==false){return false;}

	//対象日付(To)の妥当性チェック
	if (asChkDate(frmSearch.selYearTo,frmSearch.selMonthTo,frmSearch.selDayTo)==false){return false;}

	//指定範囲のチェック
	if (afSysDateCompare()==false){return false;}
	
    //振替先と振替元が同一店舗でないかチェック
    if (frmSearch.selSakiTenpo.value != "NOSELECT"
        && frmSearch.selSakiTenpo.value == frmSearch.selMotoTenpo.value){
        alert("振替先と振替元が同じです");
        frmSearch.selMotoTenpo.focus();
        return false;
    }    
    <% if agintTenpoKbn <> "1" then %>    
    //振替先と振替元が同一店舗でないかチェック
    if ((frmSearch.selSakiTenpo.value != <%=aglngTenpoCd%>) && (frmSearch.selSakiTenpo.value != "NOSELECT")
        && (frmSearch.selMotoTenpo.value != <%=aglngTenpoCd%>) && (frmSearch.selMotoTenpo.value != "NOSELECT")){
        alert("自店舗以外の振替は入力できません");
        frmSearch.selMotoTenpo.focus();
        return false;
    }    
    <% end if %>

	parent.fraCommand.imgKensaku.setAttribute("disabled", true);
	parent.fraCommand.imgKensaku.src = "../images/kensakukaishi_disable.gif";
	parent.fraCommand.imgShinki.setAttribute("disabled", true);
	parent.fraCommand.imgShinki.src = "../images/shinki_disable.gif";
	return true;	
	
}

//検索実行
function afErrorChk_From()
{
	//対象日付(From)の妥当性チェック
	if (asChkDate(frmSearch.selYearFrom,frmSearch.selMonthFrom,frmSearch.selDayFrom)==false){return false;}

	var apstrDate;
	
    //未来日付は指定できない
    apstrDate = frmSearch.selYearFrom.value + "/" + frmSearch.selMonthFrom.value + "/" + frmSearch.selDayFrom.value;
  //  if (apstrDate > "<%=Format(now,"yyyy/mm/dd")%>"){
  //      alert("未来日付は指定できません");
  //      frmSearch.selYearFrom.focus();
  //      return false;
  //  }

    //振替先と振替元が同一店舗でないかチェック
    if (frmSearch.selSakiTenpo.value != "NOSELECT"
        && frmSearch.selSakiTenpo.value == frmSearch.selMotoTenpo.value
        && frmSearch.selSakiBumon.value == frmSearch.selMotoBumon.value){
        alert("振替先と振替元が同じです");
        frmSearch.selMotoTenpo.focus();
        return false;
    }    
    <% if agintTenpoKbn <> "1" then %>    
    //振替先と振替元が同一店舗でないかチェック
    if ((frmSearch.selSakiTenpo.value != <%=aglngTenpoCd%>) && (frmSearch.selSakiTenpo.value != "NOSELECT")
        && (frmSearch.selMotoTenpo.value != <%=aglngTenpoCd%>) && (frmSearch.selMotoTenpo.value != "NOSELECT")){
        alert("自店舗以外の振替は入力できません");
        frmSearch.selMotoTenpo.focus();
        return false;
    }    
    <% end if %>

	return true;	

}

//日付妥当性チェック
function asChkDate(apstrYear,apstrMonth,apstrDay)
{
	//日付チェック
	<% csChkDate "apstrYear","apstrMonth","apstrDay" %>
}

//対象年月日大小比較・範囲チェック
function afSysDateCompare()
{
	var xDateFr;
	var xDateTo;
	var apstrDate;
	
	xDateFr = frmSearch.selYearFrom.value + frmSearch.selMonthFrom.value + frmSearch.selDayFrom.value;
	xDateTo = frmSearch.selYearTo.value  + frmSearch.selMonthTo.value +  frmSearch.selDayTo.value;
	
	//大小比較
	if (eval(xDateFr) > eval(xDateTo)){
		alert("日付の範囲指定が誤っています");
		frmSearch.selYearFrom.focus();
		return false;
	}
	
    //未来日付は指定できない
    apstrDate = frmSearch.selYearFrom.value + "/" + frmSearch.selMonthFrom.value + "/" + frmSearch.selDayFrom.value;
  //  if (apstrDate > "<%=Format(now,"yyyy/mm/dd")%>"){
  //      alert("未来日付は指定できません");
  //      frmSearch.selYearFrom.focus();
  //      return false;
  //  }
    
    //在庫管理日付範囲以外は指定できない
    if (apstrDate > "<%=agstrTaisyoubiTo%>"){
        alert("在庫管理日付範囲以外の入力はできません");
        frmSearch.selYearFrom.focus();
        return false;
    }
    
    //未来日付は指定できない
    apstrDate = frmSearch.selYearTo.value + "/" + frmSearch.selMonthTo.value + "/" + frmSearch.selDayTo.value;
  //  if (apstrDate > "<%=Format(now,"yyyy/mm/dd")%>"){
  //      alert("未来日付は指定できません");
  //      frmSearch.selYearTo.focus();
  //      return false;
  //  }
    
    //在庫管理日付範囲以外は指定できない
    if (apstrDate > "<%=agstrTaisyoubiTo%>"){
        alert("在庫管理日付範囲以外の入力はできません");
        frmSearch.selYearTo.focus();
        return false;
    }

	return true;
}
-->
</script>
