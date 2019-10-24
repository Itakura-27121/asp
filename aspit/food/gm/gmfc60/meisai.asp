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
'*  ファイル名	: meisai.asp
'*  版数		: 001
'*  機能概要	: メイン画面を表示
'*  備考		:
'*  更新履歴	: 2006/02/22 Rev 6.2.23 新規作成 by 安倍
'*              : 2011/05/09 Rev 11.5.9 登録項目追加 by 木下
'*              : Rev 17.8.30 No.17_031 日次損益表・店舗別日次損益表への振替原価反映(s-565) by 吉村み
'************************************************************************

	Dim agDataTbl()
	Dim agTaniTbl()
	Dim aglngTaniCount

	Call cfFormatNumber()
	Call cfChgStrToNum()
	'メイン
	call asMain

sub asMain()
	Dim xCount

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'データベース接続
	if Not(cfConnectDatabase) then exit sub

	select case Request("hidPhase") 
		case "1"
			'更新
			call asDataTouroku()
			exit sub
		case "2"
			' 削除処理
			Call asDataDelete()
			exit sub
		case else
			'初期表示
            '他ユーザ削除チェック
            If Not afGetKamokuData Then
                Exit Sub
            End If
			select case afDataGet
				case SQL_DATA_NONE
					' 経費実績入力支援マスタにまだ未登録
					Redim agDataTbl(14,0)
					For xCount = 0 To 14
						' 念のために初期値を設定
						Select Case xCount
							Case 3,8
								agDataTbl(xCount, 0) = ""
							Case 12,13
								agDataTbl(xCount, 0) = "1"
							Case Else
								agDataTbl(xCount, 0) = "0"
						End Select
					Next
				case SQL_NG
					'エラー
					call asDisplayMsg(99)
					exit sub
			end select
			'HTML作成
			call asMakeHTML
	end select

End sub

%>

<%
function afDataGet()
'************************************************************************
'* 関数名	: afDataGet() 
'* 版数		: 6.2.16
'* 機能概要	: 経費実績入力支援マスタテーブルから該当データを取得
'* 引数		: 無し
'* 戻り値	: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'* 備考		:
'* 更新履歴	: 2006/02/22 Rev 6.2.23 新規作成 by 安倍
'*       	: 2011/05/09 Rev 11.5.9 項目追加 by 木下
'*          : Rev 17.8.30 No.17_031 日次損益表・店舗別日次損益表への振替原価反映(s-565) by 吉村み
'************************************************************************
Dim xTemp
Dim xSql
Dim xResult

	'SQL文作成
	xSql = "select 変更日, 旧基本額, 旧単価, isnull(旧単価単位, 0), 旧比率, 旧税区分 "
	xSql = xSql & " , 新基本額, 新単価, isnull(新単価単位, 0), 新比率, 新税区分 "
	xSql = xSql & " , 入力支援ﾊﾟﾀｰﾝ, 初期表示対象, 初期表示条件, 経費実績自動生成区分 "
	xSql = xSql & " from M_経費実績入力支援 WITH(NOLOCK) "
	xSql = xSql & " where 企業CD = " & Session("wk_ComCD")
	If CStr(Request("hidTenpoCd")) <> "0" Then
		' 店舗の場合は地区CDは0固定
		xSql = xSql & " and 地区CD = 0 "
	Else
		xSql = xSql & " and 地区CD = " & Request("hidTikuCd")
	End If
	xSql = xSql & " and 店舗CD = " & Request("hidTenpoCd")
	xSql = xSql & " and 科目CD = " & Request("hidKamokuCd")
	xSql = xSql & " and 補助科目CD = " & Request("hidHojyoKamokuCd")

	'データ取得
	xResult = cfMkArraySearchData(xSql,xTemp,agDataTbl,false)
	afDataGet = xResult
	If xResult <> SQL_SUCCESS And xResult <> SQL_DATA_NONE Then
		Exit Function
	End If

	' 単位一覧を取得
	 xResult = afDataGet_Tani()
	If xResult <> SQL_SUCCESS And xResult <> SQL_DATA_NONE Then
		' エラーの場合だけ戻り値を書き換える
		afDataGet=xResult
	End If
end function
%>

<%
function afDataGet_Tani()
'************************************************************************
'* 関数名	: Function afDataGet_Tani() 
'* 版数		: 6.2.22
'* 機能概要	: 単位マスタから一覧を取得
'* 引数		: 無し
'* 戻り値	: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'* 備考		:
'* 更新履歴	: 2006/02/22 Rev 6.2.23 新規作成 by 安倍
'************************************************************************
	Dim xSql

	'SQL文作成
	xSql = "select 単位CD, 単位名称 from M_単位 order by 単位CD asc"
	'データ取得
	afDataGet_Tani = cfMkArraySearchData(xSql,aglngTaniCount,agTaniTbl,false)
end function
%>

<%
Function afGetKamokuData()
'************************************************************************
'* 関数名	: afGetKamokuData()
'* 版数		: 6.2.16
'* 機能概要	: 科目マスタテーブルから予算区分を取得
'* 引数		: 無し
'* 戻り値	: True:正常時、False:異常時
'* 備考		:
'* 更新履歴 : Rev 17.8.30 No.17_031 日次損益表・店舗別日次損益表への振替原価反映(s-565) by 吉村み
'************************************************************************
Dim xTemp
Dim xSql
Dim xResult
Dim xDataTbl()

    afGetKamokuData = False

	'SQL文作成
    xSql = ""
    xSql = xSql & " SELECT 予算区分"
	xSql = xSql & " FROM M_科目 WITH(NOLOCK)"
    If Request("hidHojyoKamokuCd") <> 0 Then
	    xSql = xSql & " INNER JOIN M_補助科目 WITH(NOLOCK)"
	    xSql = xSql & "	ON M_科目.企業CD = M_補助科目.企業CD"
	    xSql = xSql & "	AND M_科目.科目CD = M_補助科目.科目CD"
        xSql = xSql & " AND M_補助科目.補助科目CD = " & Request("hidHojyoKamokuCd")
	End If
    xSql = xSql & " WHERE M_科目.企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND M_科目.科目CD = " & Request("hidKamokuCd")

	'データ取得
	xResult = cfMkArraySearchData(xSql,xTemp,xDataTbl,false)
	Select Case xResult
    Case SQL_SUCCESS
        afGetKamokuData = True
    Case SQL_DATA_NONE
        Call asDisplayMsg(98)
	Case SQL_NG
		'エラー
		Call asDisplayMsg(99)
	End Select

End Function
%>

<%
Sub asMakeHTML()
'************************************************************************
'* 関数名	: Sub asMakeHTML() 
'* 版数		: 1.0.0
'* 機能概要	: HTML文作成
'* 引数		: 無し
'* 戻り値	: 無し
'* 備考		:
'* 更新履歴	: 2006/02/22 Rev 6.2.23 新規作成 by 安倍
'*          : 2011/05/09 Rev 11.5.9 登録項目追加 by 木下
'*          : Rev 17.8.30 No.17_031 日次損益表・店舗別日次損益表への振替原価反映(s-565) by 吉村み
'************************************************************************
	Dim xChecked()

	Dim yChecked()
	Dim zChecked()
	'Dim sChecked()
	'Dim tChecked()

	Dim xDate
	'Dim xDateChgFlg
	Dim xCounter
	Dim xSelect

	' 変更日を取得
	xDate = agDataTbl(0,0)
	If IsNull(xDate) Or Len(Trim(xDate)) <> 10 Or xDate = "9999/99/99" Then
''		xDate = Format(now, "YYYY/MM/DD")
		xDate = "9999/99/99"
		xctlDisable_Date = "disabled"
	End If
	
	Dim xctlDisable_Defdisp
	Dim xctlDisable_DefJoken
	Dim xctlDisable_Date
	Dim xctlDisable_Kihon
	Dim xctlDisable_Kihon_New
	Dim xctlDisable_Tanka
	Dim xctlDisable_Tanka_New
	Dim xctlDisable_Tani
	Dim xctlDisable_Tani_New
	Dim xctlDisable_Rate
	Dim xctlDisable_Rate_New
	Dim xctlDisable_TaxKbn
	Dim xctlDisable_TaxKbn_New
    Dim xctlDisable_KeihiJisseki
    Dim xctlCheck_KeihiJisseki
	
    select case cstr(agDataTbl(11,0))
    case "0" '直接入力
		xctlDisable_Defdisp = "disabled"
		xctlDisable_DefJoken = "disabled"
		xctlDisable_Date = "disabled"
		xctlDisable_Kihon = "disabled"
		xctlDisable_Tanka = "disabled"
		xctlDisable_Tani = "disabled"
		xctlDisable_Rate = "disabled"
		xctlDisable_TaxKbn = "disabled"
		xctlDisable_Kihon_New = "disabled"
		xctlDisable_Tanka_New = "disabled"
		xctlDisable_Tani_New = "disabled"
		xctlDisable_Rate_New = "disabled" 
		xctlDisable_TaxKbn_New = "disabled"
        xctlDisable_KeihiJisseki = "disabled"
        xctlCheck_KeihiJisseki = ""
    case "1" '固定
		xctlDisable_Defdisp = "disabled"
		xctlDisable_DefJoken = "disabled"
		xctlDisable_Date = ""
		xctlDisable_Kihon = ""
		xctlDisable_Tanka = "disabled"
		xctlDisable_Tani = "disabled"
		xctlDisable_Rate = "disabled"
		xctlDisable_TaxKbn = ""
		if xDate="9999/99/99" then
			xctlDisable_Kihon_New = "disabled"
			xctlDisable_TaxKbn_New = "disabled"
		else
			xctlDisable_Kihon_New = ""
			xctlDisable_TaxKbn_New = ""
		end if
		xctlDisable_Tanka_New = "disabled"
		xctlDisable_Tani_New = "disabled"
		xctlDisable_Rate_New = "disabled"
        xctlDisable_KeihiJisseki = "disabled"
        xctlCheck_KeihiJisseki = ""
    case "2" '使用料
		xctlDisable_Defdisp = "disabled"
		xctlDisable_DefJoken = "disabled"
		xctlDisable_Date = ""
		xctlDisable_Kihon = ""
		xctlDisable_Tanka = ""
		xctlDisable_Tani = ""
		xctlDisable_Rate = "disabled"
		xctlDisable_TaxKbn = ""
		if xDate="9999/99/99" then
			xctlDisable_Kihon_New = "disabled"
			xctlDisable_TaxKbn_New = "disabled"
			xctlDisable_Tanka_New = "disabled"
			xctlDisable_Tani_New = "disabled"
		else
			xctlDisable_Kihon_New = ""
			xctlDisable_TaxKbn_New = ""
			xctlDisable_Tanka_New = ""
			xctlDisable_Tani_New = ""
		end if
		xctlDisable_Rate_New = "disabled"
        xctlDisable_KeihiJisseki = "disabled"
        xctlCheck_KeihiJisseki = ""
    case "3","4" '前年同月,過去12ヶ月
		xctlDisable_Defdisp = ""
		xctlDisable_DefJoken = ""
		xctlDisable_Date = "disabled"
		xctlDisable_Kihon = "disabled"
		xctlDisable_Tanka = "disabled"
		xctlDisable_Tani = "disabled"
		xctlDisable_Rate = "disabled"
		xctlDisable_TaxKbn = "disabled"
		xctlDisable_Kihon_New = "disabled"
		xctlDisable_Tanka_New = "disabled"
		xctlDisable_Tani_New = "disabled"
		xctlDisable_Rate_New = "disabled" 
		xctlDisable_TaxKbn_New = "disabled"
        xctlDisable_KeihiJisseki = "disabled"
        xctlCheck_KeihiJisseki = ""
    case "5" '売上比率
		xctlDisable_Defdisp = "disabled"
		xctlDisable_DefJoken = "disabled"
		xctlDisable_Date = ""
		xctlDisable_Kihon = "disabled"
		xctlDisable_Tanka = "disabled"
		xctlDisable_Tani = "disabled"
		xctlDisable_Rate = ""
		xctlDisable_TaxKbn = ""
		if xDate="9999/99/99" then
			xctlDisable_Rate_New = "disabled" 
			xctlDisable_TaxKbn_New = "disabled"
		else
			xctlDisable_Rate_New = "" 
			xctlDisable_TaxKbn_New = ""
		end if
		xctlDisable_Kihon_New = "disabled"
		xctlDisable_Tanka_New = "disabled"
		xctlDisable_Tani_New = "disabled"
        xctlDisable_KeihiJisseki = ""
        If agDataTbl(14,0) = "1" Then
            xctlCheck_KeihiJisseki = "checked"
        Else
            xctlCheck_KeihiJisseki = ""
        End If
    end select

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//曜日名取得
function csGetDayname(){
<% csGetDayname "frmMeisai.txtYear","frmMeisai.selMonth","frmMeisai.selDay","WeekName" %>
}

// 入力値チェック
function afChkData()
{
	var xTemp;
    var bkValue;

	// 基本額の入力チェック
    <%	csIsBlank "document.frmMeisai.txtOldKihonGaku", "旧基本額" %>

	// 基本額の全角・半角チェック(全角から半角へ変更)
    <% csToHankaku "document.frmMeisai.txtOldKihonGaku" %>

	// 基本額の桁数チェック
    bkValue = document.frmMeisai.txtOldKihonGaku.value;
    document.frmMeisai.txtOldKihonGaku.value = cfChgStrToNum(document.frmMeisai.txtOldKihonGaku.value);
    if (document.frmMeisai.txtOldKihonGaku.value == "null"){ 
        document.frmMeisai.txtOldKihonGaku.value = bkValue;
    }
    <%	csIsNumeric2 "document.frmMeisai.txtOldKihonGaku", "7", "0" %>

	// 単価の入力チェック
    <%	csIsBlank "document.frmMeisai.txtOldTanka", "旧単価" %>

	// 単価の全角・半角チェック(全角から半角へ変更)
    <% csToHankaku "document.frmMeisai.txtOldTanka" %>

	// 単価の桁数チェック
    bkValue = document.frmMeisai.txtOldTanka.value
	document.frmMeisai.txtOldTanka.value = cfChgStrToNum(document.frmMeisai.txtOldTanka.value);
    if (document.frmMeisai.txtOldTanka.value == "null"){ 
        document.frmMeisai.txtOldTanka.value = bkValue;
    }
    <%	csIsNumeric2 "document.frmMeisai.txtOldTanka", "7", "2" %>
	// 比率の入力チェック
    <%	csIsBlank "document.frmMeisai.txtOldHiritu", "旧比率" %>

	// 比率の全角・半角チェック(全角から半角へ変更)
    <% csToHankaku "document.frmMeisai.txtOldHiritu" %>

	// 比率の桁数チェック
    bkValue = document.frmMeisai.txtOldHiritu.value
	document.frmMeisai.txtOldHiritu.value = cfChgStrToNum(document.frmMeisai.txtOldHiritu.value);
    if (document.frmMeisai.txtOldHiritu.value == "null"){ 
        document.frmMeisai.txtOldHiritu.value = bkValue;
    }
    <%	csIsNumeric2 "document.frmMeisai.txtOldHiritu", "2", "2" %>


	if (document.frmMeisai.txtNewKihonGaku.disabled == false) {
		// 変更日(年)に数値が設定されているか調べる
        <%		csIsCode "document.frmMeisai.txtYear" %>
		// 変更日の日付妥当性を調べる
        <%		csChkDate "document.frmMeisai.txtYear", "document.frmMeisai.selMonth", "document.frmMeisai.selDay" %>
		// 変更日を数値型に変更
		xTemp = parseInt(document.frmMeisai.txtYear.value);
		// 変更日(年)の桁数を調べる
		if (xTemp != document.frmMeisai.txtYear.value) {
			alert('変更日の年は4桁で入力してください');
			document.frmMeisai.txtYear.focus();
			return false;
		}
		if(document.frmMeisai.txtYear.value.length != 4) {
			alert('変更日の年は4桁で入力してください');
			document.frmMeisai.txtYear.focus();
			return false;
		}

		// 基本額の入力チェック
        <%		csIsBlank "document.frmMeisai.txtNewKihonGaku", "新基本額" %>

	    // 基本額の全角・半角チェック(全角から半角へ変更)
        <%      csToHankaku "document.frmMeisai.txtNewKihonGaku" %>

		// 基本額の桁数チェック
        bkValue = document.frmMeisai.txtNewKihonGaku.value
		document.frmMeisai.txtNewKihonGaku.value = cfChgStrToNum(document.frmMeisai.txtNewKihonGaku.value);

        if (document.frmMeisai.txtNewKihonGaku.value == "null"){ 
            document.frmMeisai.txtNewKihonGaku.value = bkValue;
        }

        <%		csIsNumeric2 "document.frmMeisai.txtNewKihonGaku", "7", "0" %>

		// 単価の入力チェック
        <%		csIsBlank "document.frmMeisai.txtNewTanka", "新単価" %>

	    // 単価の全角・半角チェック(全角から半角へ変更)
        <%      csToHankaku "document.frmMeisai.txtNewTanka" %>

		// 単価の桁数チェック
        bkValue = document.frmMeisai.txtNewTanka.value
		document.frmMeisai.txtNewTanka.value = cfChgStrToNum(document.frmMeisai.txtNewTanka.value);
        if (document.frmMeisai.txtNewTanka.value == "null"){ 
            document.frmMeisai.txtNewTanka.value = bkValue;
        }
        <%		csIsNumeric2 "document.frmMeisai.txtNewTanka", "7", "2" %>


		// 比率の入力チェック
        <%		csIsBlank "document.frmMeisai.txtNewHiritu", "新比率" %>

	    // 比率の全角・半角チェック(全角から半角へ変更)
        <%      csToHankaku "document.frmMeisai.txtNewHiritu" %>

		// 比率の桁数チェック
        bkValue = document.frmMeisai.txtNewHiritu.value
		document.frmMeisai.txtNewHiritu.value = cfChgStrToNum(document.frmMeisai.txtNewHiritu.value);

        if (document.frmMeisai.txtNewHiritu.value == "null"){ 
            document.frmMeisai.txtNewHiritu.value = bkValue;
        }
        <%		csIsNumeric2 "document.frmMeisai.txtNewHiritu", "2", "2" %>
    }
	if (frmMeisai.radioInitObj[0].disabled == true){frmMeisai.hidradioInitObj.value='';}
	if (frmMeisai.radioInitCond[0].disabled == true){frmMeisai.hidradioInitCond.value='';}
	
	return true;
}



// 単価単位設定項目のDisable制御
function asSetDisableTankaTani(apType, apValue)
{
	var bMode = true;

	var ZenByte = "あ".length;
	var zenkaku = "０１２３４５６７８９．－：";
	var hankaku = "0123456789.-:";
    var chktarget;
	
	for(var cnt=0;cnt<=hankaku.length-1;cnt++){
	  chktarget = zenkaku.substring(cnt*ZenByte,cnt*ZenByte+ZenByte);
	  while(apValue.indexOf(chktarget) >= 0){
	    apValue = apValue.substring(0,apValue.indexOf(chktarget))
	             + hankaku.charAt(cnt)
	             + apValue.substring(apValue.indexOf(chktarget)
	             + ZenByte,apValue.length);
	  }
	}

	if(parseFloat(apValue) > 0) {
		// 単価に0円以上の値が設定されていれば単価単位を選択可能状態にする
		bMode = false;
	}

	if(apType == true) {
		// 旧単価単位
		document.frmMeisai.selOldTankaTani.disabled = bMode;
	}
	else {
		// 新単価単位
		document.frmMeisai.selNewTankaTani.disabled = bMode;
	}
}

// テキストボックスのフォーマット処理
function afFormat()
{
	// 旧基本額
	cfFormatNumber(document.frmMeisai.txtOldKihonGaku, 7);
	if (document.frmMeisai.txtOldKihonGaku.value == 'NaN') {
		document.frmMeisai.txtOldKihonGaku.value = "";
	}
	// 新基本額
	cfFormatNumber(document.frmMeisai.txtNewKihonGaku, 7);
	if (document.frmMeisai.txtNewKihonGaku.value == 'NaN') {
		document.frmMeisai.txtNewKihonGaku.value = "";
	}
	// 旧単価
	cfFormatNumber(document.frmMeisai.txtOldTanka, 7, 2);
	// 新単価
	cfFormatNumber(document.frmMeisai.txtNewTanka, 7, 2);
	// 旧比率
	cfFormatNumber(document.frmMeisai.txtOldHiritu, 2, 2);
	// 新比率
	cfFormatNumber(document.frmMeisai.txtNewHiritu, 2, 2);
}


// 入力支援ﾊﾟﾀｰﾝ選択時のDisable制御
function afChgInputSupPattern(){
	frmMeisai.selInputSupportPattern.value;

	// 入力支援ﾊﾟﾀｰﾝ「直接入力」選択時
	if (frmMeisai.selInputSupportPattern.value == 0){
        // 初期表示対象, 初期表示条件, 変更日, 基本額, 単価, 単価単位, 比率, 税区分 は入力不可
		frmMeisai.radioInitObj[0].disabled = true;
		frmMeisai.radioInitObj[1].disabled = true;
		frmMeisai.radioInitCond[0].disabled = true;
		frmMeisai.radioInitCond[1].disabled = true;

		frmMeisai.txtYear.disabled = true;
		frmMeisai.selMonth.disabled = true;
		frmMeisai.selDay.disabled = true;
		frmMeisai.txtOldKihonGaku.disabled = true;
		frmMeisai.txtNewKihonGaku.disabled = true;
		frmMeisai.txtOldTanka.disabled = true;
		frmMeisai.txtNewTanka.disabled = true;
		frmMeisai.selOldTankaTani.disabled = true;
		frmMeisai.selNewTankaTani.disabled = true;
		frmMeisai.txtOldHiritu.disabled = true;
		frmMeisai.txtNewHiritu.disabled = true;
		frmMeisai.selOldZeiKubun.disabled = true;
		frmMeisai.selNewZeiKubun.disabled = true;
	    //経費実績を自動生成するチェックボックスは入力不可
		frmMeisai.KeihiJisseki.disabled = true;
	    //経費実績を自動生成するチェックボックスの初期値OFF
		frmMeisai.KeihiJisseki.checked=false;
    // 入力支援ﾊﾟﾀｰﾝ「固定」選択時
	}else if (frmMeisai.selInputSupportPattern.value == 1){

        // 変更日, 基本額,税区分 は入力可
		frmMeisai.txtYear.disabled = false;
		frmMeisai.selMonth.disabled = false;
		frmMeisai.selDay.disabled = false;
		frmMeisai.txtOldKihonGaku.disabled = false;
		frmMeisai.txtNewKihonGaku.disabled = false;
		frmMeisai.selOldZeiKubun.disabled = false;
		frmMeisai.selNewZeiKubun.disabled = false;

        // 初期表示対象, 初期表示条件, 単価, 単価単位, 比率 は入力不可
		frmMeisai.radioInitObj[0].disabled = true;
		frmMeisai.radioInitObj[1].disabled = true;
		frmMeisai.radioInitCond[0].disabled = true;
		frmMeisai.radioInitCond[1].disabled = true;
		frmMeisai.txtOldTanka.disabled = true;
		frmMeisai.txtNewTanka.disabled = true;
		frmMeisai.selOldTankaTani.disabled = true;
		frmMeisai.selNewTankaTani.disabled = true;
		frmMeisai.txtOldHiritu.disabled = true;
		frmMeisai.txtNewHiritu.disabled = true;
	    //経費実績を自動生成するチェックボックスは入力不可
		frmMeisai.KeihiJisseki.disabled = true;
	    //経費実績を自動生成するチェックボックスの初期値OFF
		frmMeisai.KeihiJisseki.checked=false;

    // 入力支援ﾊﾟﾀｰﾝ「使用料」選択時
    }else if (frmMeisai.selInputSupportPattern.value == 2){
        // 変更日, 基本額, 単価, 単価単位, 税区分 は入力可
		frmMeisai.txtYear.disabled = false;
		frmMeisai.selMonth.disabled = false;
		frmMeisai.selDay.disabled = false;
		frmMeisai.txtOldKihonGaku.disabled = false;
		frmMeisai.txtNewKihonGaku.disabled = false;
		frmMeisai.txtOldTanka.disabled = false;
		frmMeisai.txtNewTanka.disabled = false;
		frmMeisai.selOldTankaTani.disabled = false;
		frmMeisai.selNewTankaTani.disabled = false;
		frmMeisai.selOldZeiKubun.disabled = false;
		frmMeisai.selNewZeiKubun.disabled = false;
	
        // 初期表示対象, 初期表示条件, 比率は入力不可
		frmMeisai.txtOldHiritu.disabled = true;
		frmMeisai.txtNewHiritu.disabled = true;
		frmMeisai.radioInitObj[0].disabled = true;
		frmMeisai.radioInitObj[1].disabled = true;
		frmMeisai.radioInitCond[0].disabled = true;
		frmMeisai.radioInitCond[1].disabled = true;
        //経費実績を自動生成するチェックボックスは入力不可
		frmMeisai.KeihiJisseki.disabled = true;
        //経費実績を自動生成するチェックボックスの初期値OFF
		frmMeisai.KeihiJisseki.checked=false;
    // 入力支援ﾊﾟﾀｰﾝ「前年同月実績」, 「過去12ヶ月」選択時
    }else if ((frmMeisai.selInputSupportPattern.value == 3) || (frmMeisai.selInputSupportPattern.value == 4)) {
        // 初期表示対象, 初期表示条件は入力可
		frmMeisai.radioInitObj[0].disabled = false;
		frmMeisai.radioInitObj[1].disabled = false;
		frmMeisai.radioInitCond[0].disabled = false;
		frmMeisai.radioInitCond[1].disabled = false;

        // 変更日, 基本額, 単価, 単価単位, 比率, 税区分 は入力不可
		frmMeisai.txtYear.disabled = true;
		frmMeisai.selMonth.disabled = true;
		frmMeisai.selDay.disabled = true;
		frmMeisai.txtOldKihonGaku.disabled = true;
		frmMeisai.txtNewKihonGaku.disabled = true;
		frmMeisai.txtOldTanka.disabled = true;
		frmMeisai.txtNewTanka.disabled = true;
		frmMeisai.selOldTankaTani.disabled = true;
		frmMeisai.selNewTankaTani.disabled = true;
		frmMeisai.txtOldHiritu.disabled = true;
		frmMeisai.txtNewHiritu.disabled = true;
		frmMeisai.selOldZeiKubun.disabled = true;
		frmMeisai.selNewZeiKubun.disabled = true;
        //経費実績を自動生成するチェックボックスは入力不可
		frmMeisai.KeihiJisseki.disabled = true;
        //経費実績を自動生成するチェックボックスの初期値OFF
		frmMeisai.KeihiJisseki.checked=false;
		
		if (document.frmMeisai.radioInitObj[1].checked==false){document.frmMeisai.radioInitObj[0].checked=true;}
		if (document.frmMeisai.radioInitCond[1].checked==false){document.frmMeisai.radioInitCond[0].checked=true;}
			 
	// 入力支援ﾊﾟﾀｰﾝ「比率」選択時
	}else if (frmMeisai.selInputSupportPattern.value == 5) {
        // 変更日・基本額・税区分、比率を入力可
        document.frmMeisai.txtYear.disabled = false;
	    document.frmMeisai.selMonth.disabled = false;
	    document.frmMeisai.selDay.disabled = false;
		document.frmMeisai.selOldZeiKubun.disabled = false;
		document.frmMeisai.selNewZeiKubun.disabled = false;
		document.frmMeisai.txtOldHiritu.disabled = false;
		document.frmMeisai.txtNewHiritu.disabled = false;
	    //経費実績を自動生成するチェックボックスを入力可
		document.frmMeisai.KeihiJisseki.disabled = false;

        // 初期表示対象, 初期表示条件, 単価, 単価単位, 基本額 は入力不可
		document.frmMeisai.radioInitObj[0].disabled = true;
		document.frmMeisai.radioInitObj[1].disabled = true;
		document.frmMeisai.radioInitCond[0].disabled = true;
		document.frmMeisai.radioInitCond[1].disabled = true;
		document.frmMeisai.txtOldTanka.disabled = true;
		document.frmMeisai.txtNewTanka.disabled = true;
		document.frmMeisai.selOldTankaTani.disabled = true;
		document.frmMeisai.selNewTankaTani.disabled = true;
	    document.frmMeisai.txtOldKihonGaku.disabled = true;    
	    document.frmMeisai.txtNewKihonGaku.disabled = true;
	    if(document.frmMeisai.hidKeihiJisseki.value == 1){
	        //経費実績を自動生成するチェックボックスの初期値ON
	        frmMeisai.KeihiJisseki.checked=true;
	    }else{
	        //経費実績を自動生成するチェックボックスの初期値OFF
	        frmMeisai.KeihiJisseki.checked=false;
	    }
    }
	if (document.frmMeisai.txtYear.value == "") {
		document.frmMeisai.selNewZeiKubun.disabled = true;
		document.frmMeisai.txtNewHiritu.disabled = true;
		document.frmMeisai.txtNewTanka.disabled = true;
		document.frmMeisai.selNewTankaTani.disabled = true;
        document.frmMeisai.txtNewKihonGaku.disabled = true;
	}

	asSetDisableTankaTani(true, document.frmMeisai.txtOldTanka.value);
	asSetDisableTankaTani(false, document.frmMeisai.txtNewTanka.value);
}
//calender位置設定
function asSetCalenderPosition(vImgId){

    var width  = $("#" + vImgId).position().left;
    var height = $("#" + vImgId).position().top;
    $("#divCalender").css("top", height-50);
    $("#divCalender").css("left", width-100);
}


//-->
</script>
</head>

<body onload="afFormat();
	asSetDisableTankaTani(true, document.frmMeisai.txtOldTanka.value);
	asSetDisableTankaTani(false, document.frmMeisai.txtNewTanka.value);
	csGetDayname();">
<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
</div>
<div id="divCalender"  align="center" style="z-index:3;position:absolute; width:350px;height:100% top:20%;left:40%; background-color:white; display:none;">
</div>

<div id="divMeisai" style="z-index:1;">
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<p>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<table WIDTH="400px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0"
			bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
			bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="26px">
				<td width="26%" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目ｺｰﾄﾞ</font></td>
				<td colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%=Request("hidKamokuCd")%></td></tr>
			<tr height="26px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目名称</font></td>
				<td colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%=Request("hidKamokuName")%></td></tr>
			<tr height="26px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">補助科目ｺｰﾄﾞ</font></td>
<%				If Request("hidHojyoKamokuCd") = 0 Then %>
				<td colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
<%				Else %>
				<td colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%=Request("hidHojyoKamokuCd")%></td></tr>
<%				End If %>
			<tr height="26px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">補助科目名称</font></td>
<%				If Request("hidHojyoKamokuName") = "" Then %>
				<td colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td></tr>
<%				Else %>
				<td colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<%=Request("hidHojyoKamokuName")%></td></tr>
<%				End If %>

			<tr height="26px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="2"><font color="white">入力支援ﾊﾟﾀｰﾝ</font></td>
				<td colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selInputSupportPattern" style="width:50%" onchange="afChgInputSupPattern();
					">
                    <!-- 格納配列名, VALUE値テーブル指定添え字, 表示項目テーブル添え字, True=「選択無し」False=表示無し, 取得レコード件数 -->
<%					'Call csMakeList(agTaniTbl, 0, 1, xSelect, false, aglngTaniCount) %>

<%				    Redim yChecked(5)
				    yChecked(agDataTbl(11,0)) = "selected" %>

					<option value="0" <%=yChecked(0)%>>直接入力</option>
					<option value="1" <%=yChecked(1)%>>固定</option>
					<option value="2" <%=yChecked(2)%>>使用料</option>
					<option value="5" <%=yChecked(5)%>>売上比率</option>
					<option value="3" <%=yChecked(3)%>>前年同月実績</option>
					<option value="4" <%=yChecked(4)%>>過去12ヶ月</option>

				</select>
				</td>
            </tr>
            <tr height="26px">
                <td colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
                    <input type="checkbox" id ="KeihiJissekiFlg" name="KeihiJisseki" <%=xctlDisable_KeihiJisseki%> value="1" <%=xctlCheck_KeihiJisseki%>>
                    <label for ="KeihiJissekiFlg">経費実績を自動生成する</label>
				</td>
            </tr>
			<tr height="26px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">初期表示対象</font></td>
				<td colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
<%				
                Redim zChecked(2)
				zChecked(agDataTbl(12,0)) = "checked"
%>
                    <input type="radio" <%=xctlDisable_Defdisp%>  name="radioInitObj" value="1" <%=zChecked(1)%>>予算のみ&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp
                    <input type="radio" <%=xctlDisable_Defdisp%>  name="radioInitObj" value="2" <%=zChecked(2)%>>実績を含む               
				</td>
            </tr>

			<tr height="26px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">初期表示条件</font></td>
				<td colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">

<%				Redim sChecked(2)
				sChecked(agDataTbl(13,0)) = "checked" 
				Dim xYear
				if xDate="9999/99/99" then 
					xYear=""
				else
					xYear=Left(xDate, 4)
				end if
				
%>
                    <input type="radio" <%=xctlDisable_DefJoken%> name="radioInitCond" value="1" <%=sChecked(1)%>>検索都度&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp
                    <input type="radio" <%=xctlDisable_DefJoken%> name="radioInitCond" value="2" <%=sChecked(2)%>>月末のみ
				</td>
            </tr>

			<tr height="26px">
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">&nbsp;</font></td>
				<td width="37%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">旧</font></td>
				<td width="37%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center"><font color="white">新</font></td>
			</tr>
			<tr height="26px">
				<!-- 変更日 -->
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">変更日</font></td>
				<td colspan="2" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="text" <%=xctlDisable_Date%> name="txtYear" maxlength="4" style="width:40px; text-align:right;" 
					    value="<%=xYear%>" onchange="afChgInputSupPattern();csGetDayname();" id="idSelNYear">年
  			        <select <%=xctlDisable_Date%>  name="selMonth" style="WIDTH: 40px" onchange="csGetDayname();" id="idSelJMonth">
  			            <option value="00"></option>

<%			For xCounter = 1 To 12 %>
<%				If (cint(xCounter) = cint(mid(xDate,6,2))) And xctlDisable_Date = "" Then %>
						<option selected value="<% = right("0" & xCounter,2) %>"><% = xCounter %></option>
<%				Else	%>
						<option value="<% = right("0" & xCounter,2) %>"><% = xCounter %></option>
<%				End If %>
<%			next %>
					</select>月
					<select <%=xctlDisable_Date%> name="selDay" style="WIDTH: 40px" onchange="csGetDayname();" id="idSelJDate">
						<option value="00"></option>
<%			For xCounter = 1 To 31 %>
<%				If cint(xCounter) = cint(right(xDate,2)) And xctlDisable_Date = "" Then %>
						<option selected value="<% = right("0" & xCounter,2) %>"><% = xCounter %></option>
<%				Else %>
						<option value="<% = right("0" & xCounter,2) %>"><% = xCounter %></option>
<%				End If %>
<%			next %>
					</select>日　<font id=WeekName></font>
				</td>
			</tr>
			<tr height="26px">
				<!-- 旧基本額 -->
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">基本額</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				    <input type="text" <%=xctlDisable_Kihon%> name="txtOldKihonGaku" style="width:70%;height: 20px;text-align:right"
					    maxlength="9" value="<%=agDataTbl(1,0)%>">円</td>
				<!-- 新基本額 -->
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				    <input type="text" <%=xctlDisable_Kihon_New%> name="txtNewKihonGaku" style="width:70%;height: 20px;text-align:right"
					    maxlength="9" value="<%=agDataTbl(6,0)%>">円</td>
			</tr>
			<tr height="26px">
				<!-- 旧単価 -->
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">単価</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
  				    <input type="text" <%=xctlDisable_Tanka%> name="txtOldTanka" style="width:70%;height: 20px;text-align:right"
					    maxlength="12" value="<%=agDataTbl(2,0)%>" onchange="asSetDisableTankaTani(true, document.frmMeisai.txtOldTanka.value);">円</td>
				<!-- 新単価 -->
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				    <input type="text" <%=xctlDisable_Tanka_New%> name="txtNewTanka" style="width:70%;height: 20px;text-align:right"
					    maxlength="12" value="<%=agDataTbl(7,0)%>" onchange="asSetDisableTankaTani(false, document.frmMeisai.txtNewTanka.value);">円</td>
			</tr>
			<tr height="26px">
				<!-- 旧単価単位 -->
<%				xSelect = agDataTbl(3,0) %>
<%				If CStr(Trim(xSelect)) = "" Then %>
<%					xSelect = "null" %>
<%				End If %>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">単価単位</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">

			    <select name="selOldTankaTani" <%=xctlDisable_Tani%> style="width:70%">
<%				    Call csMakeList(agTaniTbl, 0, 1, xSelect, false, aglngTaniCount) %>
			    </select>
				</td>

				<!-- 新単価単位 -->
<%				xSelect = agDataTbl(8,0) %>
<%				If CStr(Trim(xSelect)) = "" Then %>
<%					xSelect = "null" %>
<%				End If %>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">

			    <select name="selNewTankaTani" <%=xctlDisable_Tani_New%> style="width:70%">
<%				    Call csMakeList(agTaniTbl, 0, 1, xSelect, false, aglngTaniCount) %>
			    </select>
				</td>
			</tr>

			<tr height="26px">
				<!-- 旧比率 -->
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">比率</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				    <input type="text" <%=xctlDisable_Rate%> name="txtOldHiritu" style="width:60%;height: 20px;text-align:right"
					    maxlength="5" value="<%=agDataTbl(4,0)%>">％</td>
				<!-- 新比率 -->
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				    <input type="text" <%=xctlDisable_Rate_New%> name="txtNewHiritu" style="width:60%;height: 20px;text-align:right"
					    maxlength="5" value="<%=agDataTbl(9,0)%>">％</td>
			</tr>
			<tr height="26px">
				<!-- 旧税区分 -->
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">税区分</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
<%				Redim xChecked(3)
				xChecked(agDataTbl(5,0)) = "selected" 
%>
				    <select <%=xctlDisable_TaxKbn%> size="1" name="selOldZeiKubun">
					    <option value="0" <%=xChecked(0)%>>外税</option>
					    <option value="1" <%=xChecked(1)%>>内税</option>
					    <option value="2" <%=xChecked(2)%>>非課税</option>
				    </select></td>
				<!-- 新税区分 -->
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
<%				Redim xChecked(3)
				xChecked(agDataTbl(10,0)) = "selected" 
%>
				    <select <%=xctlDisable_TaxKbn_New%> size="1" name="selNewZeiKubun">
					    <option value="0" <%=xChecked(0)%>>外税</option>
					    <option value="1" <%=xChecked(1)%>>内税</option>
					    <option value="2" <%=xChecked(2)%>>非課税</option>
				    </select></td>
			</tr>
		</table>
	</table>
	<p>
	<table width="55%" align="center" border="0" cellspacing="0" cellpadding="0">
 	    <tr><td nowrap align="center">
		    <STRONG><FONT color="red">
		        ※科目マスタの予算区分が「入力」でない場合は、<br>
		</td></tr>
		<tr><td nowrap align="center">
			<STRONG><FONT color="red">
			    予算入力の入力支援パターンは反映されません。<br>
		</td></tr>
	</table>
	<p>
	<table width="80%" align="center" border="0" cellspacing="0" cellpadding="0">
		<tr height="26px">
			<td nowrap align="center">
				<input type="button" name="btnUpdate" value="更新" id="btnUpdate"			
					style="width:120px; height:27px" onclick="if(afChkData()){frmMeisai.hidPhase.value='1';frmMeisai.submit();};"></td>
			<td nowrap align="center">
				<input type="button" name="btnReset" value="入力リセット" id="btnReset"
					style="width:120px; height:27px" onclick="reset();afFormat();csGetDayname();afChgInputSupPattern();"></td>
			<td nowrap align="center">
				<input type="button" name="btnDelete" value="削除" id="btnDelete"
					style="width:120px; height:27px" onclick="frmMeisai.hidPhase.value='2';frmMeisai.submit();"></td>
		</tr>
	</table>
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidTikuCd" value="<%=Request("hidTikuCd")%>">
		<input type="hidden" name="hidTenpoCd" value="<%=Request("hidTenpoCd")%>">
		<input type="hidden" name="hidKamokuCd" value="<%=Request("hidKamokuCd")%>">
		<input type="hidden" name="hidKamokuName" value="<%=Request("hidKamokuName")%>">
		<input type="hidden" name="hidHojyoKamokuCd" value="<%=Request("hidHojyoKamokuCd")%>">
		<input type="hidden" name="hidHojyoKamokuName" value="<%=Request("hidHojyoKamokuName")%>">

        <input type="hidden" name="hidtxtOldTanka" value="<%=agDataTbl(2,0)%>">
        <input type="hidden" name="hidtxtOldHiritu" value="<%=agDataTbl(4,0)%>">
        <input type="hidden" name="hidselOldZeiKubun" value="<%=agDataTbl(5,0)%>">

        <input type="hidden" name="hidtxtNewTanka" value="<%=agDataTbl(7,0)%>">
        <input type="hidden" name="hidtxtNewHiritu" value="<%=agDataTbl(9,0)%>">
        <input type="hidden" name="hidselNewZeiKubun" value="<%=agDataTbl(10,0)%>">

        <input type="hidden" name="hidradioInitObj" value="<%=agDataTbl(12,0)%>">
        <input type="hidden" name="hidradioInitCond" value="<%=agDataTbl(13,0)%>">
        <input type="hidden" name="hidKeihiJisseki" value="<%=agDataTbl(14,0)%>">
	</form>
</div>

</body>
</html>

<%
End sub
%>

<%
sub asDataTouroku()
'************************************************************************
'*  関数名		: asDataTouroku() 
'*  版数		: 1.0.0
'*  機能概要	: 経費実績入力支援マスタ更新処理
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2006/02/23 Rev 6.2.23 新規作成 by 安倍
'*              : 2011/05/09 Rev 11.5.9 登録項目追加 by 木下
'*              : Rev 17.8.30 No.17_031 日次損益表・店舗別日次損益表への振替原価反映(s-565) by 吉村み
'************************************************************************
	Dim xStr
	Dim xCnt
	Dim xMsgCd
	Dim xSelectFlg

	If Request("hidTikuCd") = 0 And Request("hidTenpoCd") = 0 Then
		' 企業の場合
		xSelectFlg = 1
	Else
		If Request("hidTenpoCd") = 0 Then
			' 地区の場合
			xSelectFlg = 2
		Else
			' 店舗の場合
			xSelectFlg = 3
		End If
	End If

on error resume next

	'処理対象が既に経費実績入力支援マスタに登録されているか調べる
	xStr = "select 企業CD from M_経費実績入力支援 "
	xStr = xStr & " where 企業CD = " & Session("wk_ComCD")
	If xSelectFlg = 3 Then
		' 店舗設定の場合は地区CDは0で設定
		xStr = xStr & " and 地区CD = 0 "
	Else
		xStr = xStr & " and 地区CD = " & Request("hidTikuCd")
	End If
	xStr = xStr & " and 店舗CD = " & Request("hidTenpoCd")
	xStr = xStr & " and 科目CD = " & Request("hidKamokuCd")
	xStr = xStr & " and 補助科目CD = " & Request("hidHojyoKamokuCd")

	objRS.Open xStr,objConn
	
	if objRS.EOF then
		'新規登録
		xStr = "insert into M_経費実績入力支援 ( "
		xStr = xStr & " 企業CD, 科目CD, 補助科目CD, 地区CD, 店舗CD "
		xStr = xStr & ", 入力支援ﾊﾟﾀｰﾝ, 初期表示対象, 初期表示条件 "
		xStr = xStr & ", 旧基本額, 旧単価, 旧単価単位, 旧比率, 旧税区分, 変更日 "
		If Request("txtYear") <> "" And Request("selMonth") <> "00" And Request("selDay") <> "00" Then
			xStr = xStr & ", 新基本額, 新単価, 新単価単位, 新比率, 新税区分"
		End If
		xStr = xStr & ", 経費実績自動生成区分, ﾕｰｻﾞID, 更新日付 ) values ( "
		xStr = xStr & Session("wk_ComCD")
		xStr = xStr & ", " & Request("hidKamokuCd")
		xStr = xStr & ", " & Request("hidHojyoKamokuCd")
		If xSelectFlg = 3 Then
			' 店舗設定の場合は地区CDは0で設定
			xStr = xStr & ", 0 "
		Else
			xStr = xStr & ", " & Request("hidTikuCd")
		End If
		xStr = xStr & ", " & Request("hidTenpoCd")

		xStr = xStr & ", " & Request("selInputSupportPattern")


        If Request("hidradioInitObj") = "" Then
		    xStr = xStr & ", 0 "
        Else
            If Request("radioInitObj") <> "" Then
                xStr = xStr & ", " & Request("radioInitObj")
            Else
                xStr = xStr & ", " & Request("hidradioInitObj")            
            End If
        End If 

        If Request("hidradioInitCond") = "" Then
            xStr = xStr & ", 0 "
        Else
            If Request("radioInitCond") <> "" Then
                xStr = xStr & ", " & Request("radioInitCond")
            Else
                xStr = xStr & ", " & Request("hidradioInitCond") 
           End If
        End If 

        If Request("txtOldKihonGaku") = "" Then
            xStr = xStr & ", 0 "
        Else
		    xStr = xStr & ", " & Request("txtOldKihonGaku")
        End If 

        If Request("txtOldTanka") = "" Then
            xStr = xStr & ", 0 "
        Else
		    xStr = xStr & ", " & Request("txtOldTanka")
        End If 

		If CDbl(Request("txtOldTanka")) > 0 Then
			' 旧単価に0円以上の値が設定されている場合
			xStr = xStr & ", " & Request("selOldTankaTani")
		Else
			xStr = xStr & ", null "
		End If

        If Request("txtOldHiritu") = "" Then
            xStr = xStr & ", 0 "
        Else
		    xStr = xStr & ", " & Request("txtOldHiritu")
        End If 

        If Request("selOldZeiKubun") = "" Then
            xStr = xStr & ", 0 "
        Else
		    xStr = xStr & ", " & Request("selOldZeiKubun")
        End If 

		If Request("txtYear") <> "" And Request("selMonth") <> "00" And Request("selDay") <> "00" Then
			xStr = xStr & ", '" & Request("txtYear") & "/" & Request("selMonth") & "/" & Request("selDay") & "' "
			xStr = xStr & ", " & Request("txtNewKihonGaku")


            If Request("txtNewTanka") = "" Then
                xStr = xStr & ", 0 "
            Else
			    xStr = xStr & ", " & Request("txtNewTanka")
            End If

            ' 新単価に0円以上の値が設定されている場合
			If CDbl(Request("txtNewTanka")) > 0 Then
			    xStr = xStr & ", " & Request("selNewTankaTani")
			Else
				xStr = xStr & ", null "
			End If

            If Request("txtNewHiritu") = "" Then
                xStr = xStr & ", 0 "
            Else
			    xStr = xStr & ", " & Request("txtNewHiritu")
            End If

            If Request("selNewZeiKubun") = "" Then
                xStr = xStr & ", 0 "
            Else
			    xStr = xStr & ", " & Request("selNewZeiKubun")
            End If
		Else
			xStr = xStr & ", '9999/99/99' "
		End If

        '入力支援ﾊﾟﾀｰﾝが売上比率(5)かつ経費実績を自動生成するチェックボックスがONの場合は、1をセットする
        If Request("selInputSupportPattern") = 5 And Request("KeihiJisseki") = "1" Then
            xStr = xStr & ",1"
        Else
            xStr = xStr & ",0"
        End If
		xStr = xStr & ", '" & Session("LogonID") & "' "
		xStr = xStr & ", '" & cfSetDateTime() & "') "

		xMsgCd = 1
	else
		'更新
		xStr = "update M_経費実績入力支援 set "

		xStr = xStr & " 入力支援ﾊﾟﾀｰﾝ = " & Request("selInputSupportPattern")

        If Request("hidradioInitObj") = "" Then
            xStr = xStr & ", 初期表示対象 = 0"
        Else
            If Request("radioInitObj") <> "" Then
                xStr = xStr & ", 初期表示対象 = " & Request("radioInitObj")
            Else
                xStr = xStr & ", 初期表示対象 = " & Request("hidradioInitObj")            
            End If
        End If		

        If Request("hidradioInitCond") = "" Then
            xStr = xStr & ", 初期表示条件 = 0"
        Else
            If Request("radioInitCond") <> "" Then
                xStr = xStr & ", 初期表示条件 = " & Request("radioInitCond")
            Else
                xStr = xStr & ", 初期表示条件 = " & Request("hidradioInitCond")            
            End If
        End If

        If Request("txtOldKihonGaku") = "" Then
            xStr = xStr & ", 旧基本額 = 0"
        Else
            xStr = xStr & ", 旧基本額 = " & Request("txtOldKihonGaku")
        End If

        If Request("txtOldTanka") = "" Then
            xStr = xStr & ", 旧単価 = 0"
        Else
		    xStr = xStr & ", 旧単価 = " & Request("txtOldTanka")
        End If

		If CDbl(Request("txtOldTanka")) > 0 Then
			' 旧単価に0円以上の値が設定されている場合
			xStr = xStr & ", 旧単価単位 = " & Request("selOldTankaTani")
		Else
			xStr = xStr & ", 旧単価単位 = null "
		End If

        If Request("txtOldHiritu") = "" Then
            xStr = xStr & ", 旧比率 = 0"
        Else
    		xStr = xStr & ", 旧比率 = " & Request("txtOldHiritu")
        End If

        If Request("selOldZeiKubun") = "" Then
            xStr = xStr & ", 旧税区分 = 0"
        Else
		    xStr = xStr & ", 旧税区分 = " & Request("selOldZeiKubun")        
        End If

		If Request("txtYear") <> "" And Request("selMonth") <> "00" And Request("selDay") <> "00" Then
			xStr = xStr & ", 変更日 = '" & Request("txtYear") & "/" & Request("selMonth") & "/" & Request("selDay") & "' "

            If Request("txtNewKihonGaku") = "" Then
                xStr = xStr & ", 新基本額 = 0"
            Else
		        xStr = xStr & ", 新基本額 = " & Request("txtNewKihonGaku")
            End If

            If Request("txtNewTanka") = "" Then
                xStr = xStr & ", 新単価 = 0"
            Else
		        xStr = xStr & ", 新単価 = " & Request("txtNewTanka")
            End If
			    
			If CDbl(Request("txtNewTanka")) > 0 Then
				' 新単価に0円以上の値が設定されている場合
				xStr = xStr & ", 新単価単位 = " & Request("selNewTankaTani")
			Else
				xStr = xStr & ", 新単価単位 = null "
			End If

            If Request("txtNewHiritu") = "" Then
                xStr = xStr & ", 新比率 = 0"
            Else
		        xStr = xStr & ", 新比率 = " & Request("txtNewHiritu")
            End If

            If Request("selNewZeiKubun") = "" Then
                xStr = xStr & ", 新税区分 = 0"
            Else
		        xStr = xStr & ", 新税区分 = " & Request("selNewZeiKubun")
            End If
						
		Else
			xStr = xStr & ", 変更日 = '9999/99/99' "
			xStr = xStr & ", 新基本額 = 0"
			xStr = xStr & ", 新単価 = 0"
			xStr = xStr & ", 新単価単位 = null"
			xStr = xStr & ", 新比率 = 0"
			xStr = xStr & ", 新税区分 = 0"
		End If

        '入力支援ﾊﾟﾀｰﾝが売上比率(5)かつ経費実績を自動生成するチェックボックスがONの場合は、1をセットする
        If Request("selInputSupportPattern") = 5 And Request("KeihiJisseki") = "1" Then
            xStr = xStr & ",経費実績自動生成区分 = 1 "
        Else
            xStr = xStr & ",経費実績自動生成区分 = 0 "
        End If
		xStr = xStr & ",ﾕｰｻﾞID = '" & Session("LogonID") & "' "
		xStr = xStr & ",更新日付 = '" & cfSetDateTime() & "' "
		xStr = xStr & " where 企業CD = " & Session("wk_ComCD")
		xStr = xStr & " and 科目CD = " & Request("hidKamokuCd")
		xStr = xStr & " and 補助科目CD = " & Request("hidHojyoKamokuCd")
		If xSelectFlg = 3 Then
			' 店舗設定の場合は地区CDは0で設定
			xStr = xStr & " and 地区CD = 0 "
		Else
			xStr = xStr & " and 地区CD = " & Request("hidTikuCd")
		End If
		xStr = xStr & " and 店舗CD = " & Request("hidTenpoCd")

		xMsgCd = 2
	end if
	
	objConn.execute xStr, xCnt

	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,xCnt,err.number,err.description,false)
        CALL csOutputLogtxt(err.number, Err.Description & "：" & xStr, "Error", "gmfc60")
		xMsgCd=99
	else
		CALL csInsLog(1,xStr,xCnt,0,"",false)
	end if

	'データベース接続解除
	call cfCloseDatabase
	
	call asDisplayMsg(xMsgCd)
end sub
%>

<%
Sub asDataDelete()
'************************************************************************
'*  関数名		: Sub asDataDelete()
'*  版数		: 1.0.0
'*  機能概要	: 経費実績入力支援マスタ削除
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2006/02/23 Rev 6.2.23 新規作成 by 安倍
'************************************************************************
	Dim xStr
	Dim xCnt
	Dim xMsgCd

	xStr = "delete from M_経費実績入力支援 "
	xStr = xStr & " where 企業CD = " & Session("wk_ComCD")
	if Request("hidTenpoCd")="0" then
		xStr = xStr & " and 地区CD = " & Request("hidTikuCd")
	end if
	xStr = xStr & " and 店舗CD = " & Request("hidTenpoCd")
	xStr = xStr & " and 科目CD = " & Request("hidKamokuCd")
	xStr = xStr & " and 補助科目CD = " & Request("hidHojyoKamokuCd")

	xMsgCd = 3
	
on error resume next

	objConn.execute xStr, xCnt

	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,xCnt,err.number,err.description,false)
		xMsgCd=99
	else
		CALL csInsLog(1,xStr,xCnt,0,"",false)
	end if

	'データベース接続解除
	call cfCloseDatabase
	
	call asDisplayMsg(xMsgCd)
End Sub
%>

<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名		: asDisplayMsg() 
'*  版数		: 1.0.0
'*  機能概要	: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数		: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2006/02/22 Rev 6.2.23 新規作成 by 安倍
'*              : Rev 17.8.30 No.17_031 日次損益表・店舗別日次損益表への振替原価反映(s-565) by 吉村み
'************************************************************************
Dim apstrMsg

	select case pMsgCd
	case 1
		apstrMsg = "登録が終了しました"
	case 2
		apstrMsg = "更新が終了しました"
	case 3
		apstrMsg = "削除が終了しました"
	case 98
		apstrMsg = "他ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 99
		apstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	end select	
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
	history.forward();
//-->
</script>
</head>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<font color="red"><b><%=apstrMsg%></b></font></td></tr>
	</table>
</body>
	
</html>
<% 

End sub
%>
