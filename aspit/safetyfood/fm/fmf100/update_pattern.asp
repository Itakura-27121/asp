<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名    : title.asp
'*  機能概要      : タイトル画面を表示
'*  備考          :
'*  更新履歴      : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'*                : 2010/07/12 Rev 10.7.12 項目名出力・食材情報を追加 by 神田
'*                : 2014/07/02 Rev 14.7.02 食の安心２次対応 by 樋野
'*                : Rev 20.11.13 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<base target="_top">
<title>パターン内容設定</title>
</head>
<%'↓文字化け対策のためheadタグ以下でinclude%>
<!--#INCLUDE FILE="vbscriptConst.asp" -->
<!--#INCLUDE FILE="javascript.asp" -->
<script Language="JavaScript">
<!--
    //ブラウザの戻るボタンを無効化
    history.forward();
    //確認してポップアップウィンドウを閉じる
    function winClose() {
        if (frmPatternTouroku.hidChangeDataflg.value == 1) {
            if (window.confirm('変更を破棄して閉じてもよろしいですか？')) {
                top.window.close();
            }
        } else {
            top.window.close();
        }
    }
    //閉じる
    function afClose() {
        top.window.close();
    }
    //ハンドラを失った明細画面を閉じる
    var apNullSubWin;
    function asNullWindowOpen() {
        var url
        var xPrm
        ajNullWindowChk();
        url = '../null.asp'
        apNullSubWin = window.open(url, 'NullWin', '')
    }
    //画面ｳｲﾝﾄﾞｳを閉じる
    function ajNullWindowChk() {
        if (apNullSubWin == null) {
            return true;
        }
        if (apNullSubWin.closed) {
            return true;
        } else {
            apNullSubWin.close();
        }
    }

    //時間セレクトを使えなくする。
    function afTimedisabled() {
        document.frmPatternTouroku.selHour.selectedIndex = 0
        document.frmPatternTouroku.selMin.selectedIndex = 0
        document.frmPatternTouroku.selHour.disabled = true;
        document.frmPatternTouroku.selMin.disabled = true;
    }
    //時間セレクトを使えるようにする。
    function afTimeabled() {
        document.frmPatternTouroku.selHour.disabled = false;
        document.frmPatternTouroku.selMin.disabled = false;
    }
    //データ変更フラグ
    function ajChangeDataflg() {
        frmPatternTouroku.hidChangeDataflg.value = 1
    }

    //業者の制御
    function afGyosyaSel(xKeisiki, pCnt) {
        var apIdx = 0;
        if (xKeisiki == 0) {
            while (apIdx <= pCnt - 1) {
                document.frmPatternTouroku.elements["chkSentaku" + apIdx].disabled = false;
                apIdx++;
            }
            document.frmPatternTouroku.elements["btnAll"].disabled = false;
            document.frmPatternTouroku.elements["btnKaijo"].disabled = false;            
        } else {
            while (apIdx <= pCnt - 1) {
                document.frmPatternTouroku.elements["chkSentaku" + apIdx].disabled = true;
                apIdx++;
            }
            document.frmPatternTouroku.elements["btnAll"].disabled = true;
            document.frmPatternTouroku.elements["btnKaijo"].disabled = true;            
        }        
    }

    //ChekBox変更フラグ
    function ajChekBox() {
        if (frmPatternTouroku.chkKoumokuflg.checked == true) {
            frmPatternTouroku.hidChkKoumoku.value = 1;
        } else {
            frmPatternTouroku.hidChkKoumoku.value = 0;
        }
    }

    //全行チェック
    function afChecked(apFlg, pCnt) {
        var apIdx = 0;
        if (apFlg == true) {
            while (apIdx <= pCnt - 1) {
                if (apIdx == 0) {
                    document.frmPatternTouroku.elements["chkSentaku" + apIdx].checked = true;
                    document.frmPatternTouroku.elements["chkSentaku" + apIdx].disabled = false;
                } else {
                    document.frmPatternTouroku.elements["chkSentaku" + apIdx].checked = false;
                    document.frmPatternTouroku.elements["chkSentaku" + apIdx].disabled = true;
                }
                document.frmPatternTouroku.elements["chkSentaku" + apIdx].onclick();
                apIdx++;
            }
        } else {
            while (apIdx <= pCnt - 1) {
                document.frmPatternTouroku.elements["chkSentaku" + apIdx].checked = false;
                document.frmPatternTouroku.elements["chkSentaku" + apIdx].disabled = false;
                document.frmPatternTouroku.elements["chkSentaku" + apIdx].onclick();
                apIdx++;
            }
        }

        return true;
    }

    //全業者チェック時
    function afAllCheck(idx, pCnt) {
        var apIdx = 1;
        var apCheck = "true";
        var apDisable = "true";
        if (idx == 0) {
            if (document.frmPatternTouroku.elements["chkSentaku" + idx].checked == true) {
                while (apIdx <= pCnt - 1) {
                    document.frmPatternTouroku.elements["chkSentaku" + apIdx].checked = false;
                    document.frmPatternTouroku.elements["chkSentaku" + apIdx].disabled = true;
                    apIdx++;
                }
            } else {
                while (apIdx <= pCnt - 1) {
                    document.frmPatternTouroku.elements["chkSentaku" + apIdx].checked = false;
                    document.frmPatternTouroku.elements["chkSentaku" + apIdx].disabled = false;
                    apIdx++;
                }
            }
        }
        return true;
    }

    //項目セット
    function afHidSet(idx, xGyosya) {
        
        if (document.frmPatternTouroku.elements["chkSentaku" + idx].checked == true) {
            document.frmPatternTouroku.elements["hidGSentaku" + idx].value = xGyosya;
        } else {
            document.frmPatternTouroku.elements["hidGSentaku" + idx].value = "";            
        }
        
        return true;
    }
    
    //アレルギー情報出力パターン区分変更時処理
    function afChgAllerPattern(xValue) {
        document.frmPatternTouroku.txtAllerPatterWord_Include.disabled     = (xValue === 1);
        document.frmPatternTouroku.txtAllerPatterWord_NotInclude.disabled  = (xValue === 1);
        document.frmPatternTouroku.txtAllerPatterWord_NotEntered.disabled  = (xValue === 1);
        document.frmPatternTouroku.txtAllerPatterWord_RegistLater.disabled = (xValue === 1);
    }


-->
</script>
<%
Dim xSql
Dim agstrItemNumber
Dim agstrItemInfo()
Dim apstrResult
Dim xIdx
Dim xSelectItemCnt
Dim xSelectItemTbl()
Dim xMakerGyosya()
Dim xMakerGyosyaCnt
Dim xCnt
Dim xChecked
Dim xDisabled
Dim xGyoushaFlg
Dim xDeleteFlg

call Main

sub Main()

'セッションチェック
if not cfSessionChk then exit sub

	if cfConnectDatabase = false then	'DB接続
		Call csOutputLogTxt(err.number, "Main(update_pattern.asp):" & err.Description & "接続ｴﾗｰ", "Error","fmf100")
		call asDisplayMsg(99)
		exit Sub
	end if

'■フェーズ情報があれば登録■
if Request("hidPhase") = "1" then
	if Insertmaster =false then
		call cfCloseDatabase
	end if
else
'■入力フォームの作成■
	if makeHTML() = false then
		call asDisplayMsg(100)
		call cfCloseDatabase
	end if
end if

end sub

function makeHTML()
'************************************************************************
'*  関数名    : function makeHTML() 
'*  機能概要  : 入力用HTML文作成
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成  by Seike
'*            : 2010/07/12 Rev 10.7.12 項目名出力・食材情報を追加　by 神田
'*            : 2014/07/02 Rev 14.7.02 食の安心２次対応　by 樋野
'*            : Rev 20.11.13 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
	makeHTML = false
	
	on error resume next
	
	'■修正時■
	if Request("hidPatternID") <>"" then
		'M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理から商品情報のカテゴリー取得
		xSql = " SELECT パターン名,"
		xSql = xSql & " ファイル形式,"
		xSql = xSql & " 出力時刻,"
		xSql = xSql & " 出力形式,"
		xSql = xSql & " 商品情報ファイル名,"
		xSql = xSql & " ITF情報ファイル名,"
		xSql = xSql & " 内訳情報ファイル名,"
		xSql = xSql & " 画像添付ファイル情報ファイル名,"
		xSql = xSql & " 画像ファイル名出力パターン,"
		xSql = xSql & " 項目名出力フラグ,"
		xSql = xSql & " 食材情報ファイル名,"
		xSql = xSql & " ｱﾚﾙｷﾞｰ情報出力ﾊﾟﾀｰﾝ区分,"
		xSql = xSql & " ｱﾚﾙｷﾞｰ情報出力文言_含む,"
		xSql = xSql & " ｱﾚﾙｷﾞｰ情報出力文言_含まない,"
		xSql = xSql & " ｱﾚﾙｷﾞｰ情報出力文言_未入力,"
		xSql = xSql & " ｱﾚﾙｷﾞｰ情報出力文言_後日登録"
		xSql = xSql & " FROM M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ "
		xSql = xSql	& " WHERE パターンID = '" & Request("hidPatternID") & "'"
		apstrResult = cfMkArraySearchData(xSQL,agstrItemNumber,agstrItemInfo,false)
		if apstrResult = SQL_DATA_NONE then
			Call csOutputLogTxt(err.number, "makeHTML(update_pattern.asp):" & err.Description & "選択されたパターンIDのデータが消去されています。", "Error","fmf100")
			exit function
		end if
		
		Dim xPatternName
		Dim xfiletype
		Dim xOutputHour
		Dim xOutputMin
		Dim xOutputtype
		Dim xItemfilename
		Dim xITFfilename
		Dim xNaiyakufilename
		Dim xImgfilename
		Dim xImgfilePattern
		Dim xKoumokumeiflg
		Dim xShokuzaifilename
		Dim xAllerPatternKbn
		Dim xAllerPatternWord_Include
		Dim xAllerPatternWord_NotInclude
		Dim xAllerPatternWord_NotEntered
		Dim xAllerPatternWord_RegistLater
		
		Dim xChk0
		Dim xChk1
		Dim xChk2
		Dim xTxt
		Dim xOutName
		Dim xdisabled
		'■データ有の時(必ずひとつしかありえない)■
		if agstrItemNumber = 1 then
			xPatternName = agstrItemInfo(0,0)
			xfiletype	 = agstrItemInfo(1,0)
			xOutputtype  = agstrItemInfo(3,0)
			if xOutputtype  = "0" then
				xOutputHour ="00"
				xOutputMin  ="00"
			else
				xOutputHour = left(agstrItemInfo(2,0),2)
				xOutputMin  = right(agstrItemInfo(2,0),2)
			end if
			xItemfilename	  = left(agstrItemInfo(4,0),len(agstrItemInfo(4,0))-4)
			xITFfilename	  = left(agstrItemInfo(5,0),len(agstrItemInfo(5,0))-4)
			xNaiyakufilename  = left(agstrItemInfo(6,0),len(agstrItemInfo(6,0))-4)
			xImgfilename	  = left(agstrItemInfo(7,0),len(agstrItemInfo(7,0))-4)
			xImgfilePattern   = agstrItemInfo(8,0)
			xKoumokumeiflg	  = agstrItemInfo(9,0)
			xShokuzaifilename = left(agstrItemInfo(10,0),len(agstrItemInfo(10,0))-4)
			xAllerPatternKbn              = Trim(CStr(agstrItemInfo(11,0)))
			xAllerPatternWord_Include     = Trim(CStr(agstrItemInfo(12,0)))
			xAllerPatternWord_NotInclude  = Trim(CStr(agstrItemInfo(13,0)))
			xAllerPatternWord_NotEntered  = Trim(CStr(agstrItemInfo(14,0)))
			xAllerPatternWord_RegistLater = Trim(CStr(agstrItemInfo(15,0)))
		end if
	else
	'■新規作成時■
		xfiletype		= "0"
		xOutputtype		= "0"
		xImgfilePattern = "0"
		xOutputHour		= "00"
		xOutputMin		= "00"
		xKoumokumeiflg  = "1"
		xAllerPatternKbn              = "1"
		xAllerPatternWord_Include     = ""
		xAllerPatternWord_NotInclude  = ""
		xAllerPatternWord_NotEntered  = ""
		xAllerPatternWord_RegistLater = ""
	end if

    '企業ログイン時のみ
	If CStr(Session("wk_ComType")) = "3" Then
	    xSql = ""
		xSql = xSql & " SELECT "
		xSql = xSql & "        M_仕入先.仕入先CD   AS 仕入先CD  "
		xSql = xSql & "       ,M_仕入先.仕入先略称 AS 仕入先略称 "
		If Request("hidPatternID") <>"" Then
		    xSql = xSql	&	" ,CASE WHEN M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ公開設定.ﾊﾟﾀｰﾝID IS NULL THEN '' ELSE CASE WHEN M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ公開設定.業者CD = 0 THEN '' ELSE 'checked' END END AS チェック "
		    xSql = xSql	&	" ,CASE WHEN M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ公開設定.業者CD  =  0    THEN 'disabled' ELSE '' END AS 制御 "
        End If
		xSql = xSql & " FROM M_企業仕入先 "
		xSql = xSql & " LEFT JOIN M_仕入先 "
		xSql = xSql & "      ON   M_企業仕入先.仕入先CD = M_仕入先.仕入先CD "
		'■修正時■
		If Request("hidPatternID") <>"" Then
		    xSql = xSql & " LEFT JOIN ( "
		    xSql = xSql & "            SELECT "
		    xSql = xSql & "                  ﾊﾟﾀｰﾝID , "
		    xSql = xSql & "                  業者CD    "
		    xSql = xSql & "            FROM  M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ公開設定 "
		    xSql = xSql & "            WHERE ﾊﾟﾀｰﾝID = '" & Request("hidPatternID") & "'" 
		    xSql = xSql & "           ) M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ公開設定 "
		    xSql = xSql & "      ON  M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ公開設定.業者CD = M_企業仕入先.仕入先CD OR "
		    xSql = xSql & "          M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ公開設定.業者CD = 0 "
		End If
		xSql = xSql	& " WHERE M_企業仕入先.企業CD  = " & Session("wk_ComCD") & " AND "
		xSql = xSql	& "       M_仕入先.FDB使用区分 = 1 "
		xSql = xSql & " UNION "
		xSql = xSql & " SELECT "
		xSql = xSql & "       0        AS 仕入先CD    "
		xSql = xSql & "       ,'全業者' AS 仕入先略称  "
        If Request("hidPatternID") <>"" Then
		    xSql = xSql	&	" ,CASE WHEN M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ公開設定.ﾊﾟﾀｰﾝID IS NULL THEN '' ELSE CASE WHEN M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ公開設定.業者CD = 0 THEN 'checked' ELSE '' END END AS チェック "
		    xSql = xSql	&	" ,    ''       AS 制御 "
		End If    
		xSql = xSql & " FROM M_企業仕入先 "
		xSql = xSql & " LEFT JOIN M_仕入先 "
		xSql = xSql & "      ON   M_企業仕入先.仕入先CD = M_仕入先.仕入先CD "
		'■修正時■
		If Request("hidPatternID") <>"" Then
		    xSql = xSql & " LEFT JOIN ( "
		    xSql = xSql & "            SELECT "
		    xSql = xSql & "                  ﾊﾟﾀｰﾝID , "
		    xSql = xSql & "                  業者CD    "
		    xSql = xSql & "            FROM  M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ公開設定 "
		    xSql = xSql & "            WHERE ﾊﾟﾀｰﾝID = '" & Request("hidPatternID") & "'" 
		    xSql = xSql & "           ) M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ公開設定 "
		    xSql = xSql & "      ON  M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ公開設定.業者CD = 0 "
		End If
		xSql = xSql	& " WHERE M_企業仕入先.企業CD  = " & Session("wk_ComCD") & " AND "
		xSql = xSql	& "       M_仕入先.FDB使用区分 = 1 "				
		xSql = xSql	& " ORDER BY 仕入先CD "
		apstrResult =  cfMkArraySearchData(xSql,xMakerGyosyaCnt,xMakerGyosya,false)
		Select Case apstrResult
		CASE SQL_NG 
			Call csOutputLogTxt(err.number, "makeHTML(update_pattern.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf100")
			exit function
		CASE SQL_DATA_NONE 	
		    xMakerGyosyaCnt = 0
		End Select	    
	End If
	
	makeHTML =true

	call cfCloseDatabase
%>
<body>
<form action="update_pattern.asp" name="frmPatternTouroku" target="_self">
<input type="hidden" name="hidPhase" value="1"/>
<input type="hidden" name="hidCreateData" value="<%=Request("hidCreateData")%>"/>
<input type="hidden" name="hidShoriTblflg" value="<%=Request("hidShoriTblflg")%>"/>
<input type="hidden" name="hidPatternID" value="<%=Request("hidPatternID")%>"/>
<input type="hidden" name="hidFoodCnt" value="<%=Request("hidFoodCnt")%>"/>
<input type="hidden" name="hidChangeDataflg" value=""/>
<input type="hidden" name="hidChkKoumoku" value="<%=xKoumokumeiflg%>"/>
<table border="1" width="570px" bordercolor="black">
	<tr height="22px">
		<td class="tdHead font01" align="left" width="200px">
			パターン名
		</td>
		<%xTxt=xPatternName%>
		<td class="tdData" width="*">
			<input type="text" name="txtPatternName" value="<%=xTxt%>" maxlength="50" size="70" onchange="ajChangeDataflg()"/>
		</td>		
	</tr>
	<tr height="22px">
		<td class="tdHead font01" align="left" width="200px">
			ファイル形式
		</td>
		<%
		select case xfiletype
		case "0"
		xChk0="Checked"
		xChk1=""
		xOutName=".CSV"
		case "1"
		xChk0=""
		xChk1="Checked"
		xOutName=".DAT"
		end select
		%>
		<td class="tdData" width="*">
		<input type="radio" value="0" <%=xChk0%> name="rdofileKeisiki" id="rdofileKeisiki_0" onclick="ajChangeDataflg(),idOutput1.innerText='.CSV',idOutput2.innerText='.CSV',idOutput3.innerText='.CSV',idOutput4.innerText='.CSV',idOutput5.innerText='.CSV'"/><label for="rdofileKeisiki_0">可変長(CSV)</label>
		<input type="radio" value="1" <%=xChk1%> name="rdofileKeisiki" id="rdofileKeisiki_1" onclick="ajChangeDataflg(),idOutput1.innerText='.DAT',idOutput2.innerText='.DAT',idOutput3.innerText='.DAT',idOutput4.innerText='.DAT',idOutput5.innerText='.DAT'"/><label for="rdofileKeisiki_1">固定長(DAT)</label>
		</td>		
	</tr>
	<tr height="22px">
		<td class="tdHead font01" align="left" width="200px">
			出力形式
		</td>
		<%
		select case xOutputtype
		case "0"
		xChk0="Checked"
		xChk1=""
		xChk2=""
		xdisabled="disabled"
		case "1"
		xChk0=""
		xChk1="Checked"
		xChk2=""
		xdisabled=""
		case "2"
		xChk0=""
		xChk1=""
		xChk2="Checked"
		xdisabled=""
		end select
		%>
		<td class="tdData" width="*">
		
		<% if CStr(Session("wk_ComType")) = 3 then  %>
		    <input type="radio" value="0" <%=xChk0%> name="rdoOutputKeisiki" id="rdoOutputKeisiki_0" onclick="ajChangeDataflg(),afTimedisabled(),afGyosyaSel(0,<%=xMakerGyosyaCnt%>)"/><label for="rdoOutputKeisiki_0">手動</label>
		    <input type="radio" value="1" <%=xChk1%> name="rdoOutputKeisiki" id="rdoOutputKeisiki_1" onclick="ajChangeDataflg(),afTimeabled()   ,afGyosyaSel(1,<%=xMakerGyosyaCnt%>)"/><label for="rdoOutputKeisiki_1">自動(パッチ)</label>
		    <input type="radio" value="2" <%=xChk2%> name="rdoOutputKeisiki" id="rdoOutputKeisiki_2" onclick="ajChangeDataflg(),afTimeabled()   ,afGyosyaSel(2,<%=xMakerGyosyaCnt%>)"/><label for="rdoOutputKeisiki_2">定期(パッチ)</label>
        <%else%>
		    <input type="radio" value="0" <%=xChk0%> name="rdoOutputKeisiki" id="rdoOutputKeisiki_0" onclick="ajChangeDataflg(),afTimedisabled()"/><label for="rdoOutputKeisiki_0">手動</label>
		    <input type="radio" value="1" <%=xChk1%> name="rdoOutputKeisiki" id="rdoOutputKeisiki_1" onclick="ajChangeDataflg(),afTimeabled()"   /><label for="rdoOutputKeisiki_1">自動(パッチ)</label>
		    <input type="radio" value="2" <%=xChk2%> name="rdoOutputKeisiki" id="rdoOutputKeisiki_2" onclick="ajChangeDataflg(),afTimeabled()"   /><label for="rdoOutputKeisiki_2">定期(パッチ)</label>
        <%end if%>
		</td>
	</tr>
	<tr height="22px">
		<td class="tdHead font01" align="left" width="200px">
			出力時刻
		</td>
		<td class="tdData" width="*">
			<select name="selHour" size="1" style="HEIGHT: 90%;WIDTH: 40px;" <%=xdisabled%> onchange="ajChangeDataflg()">
			<%for xidx=0 to 23%>
				<%if cint(xidx) = cint(xOutputHour) then%>
					<option value="<%=cstr(xOutputHour)%>" selected><%=cstr(xOutputHour)%></option>
				<%else%>
					<%if len(xidx)=1 then%>
					<option value="<%= "0" & xidx%>"><%="0" & xidx%></option>
					<%else%>
					<option value="<%=xidx%>"><%=xidx%></option>
					<%end if%>
				<%end if%>
			<%next%>
			</select> ：
			<select name="selMin" size="1" style="HEIGHT: 90%;WIDTH: 40px;" <%=xdisabled%> onchange="ajChangeDataflg()">
			<%if cstr(xOutputMin) ="00" then%>
				<option value="00" selected>00</option>
				<option value="30">30</option>
			<%else%>
				<option value="00">00</option>
				<option value="30" selected>30</option>
			<%end if%>
			</select>
		</td>
	</tr>
	
	<tr height="22px">
		<td class="tdHead font01" align="left" width="200px">
			項目名出力
		</td>
		<%
		select case xKoumokumeiflg
		case "0"
		xChk0=""
		case "1"
		xChk0="Checked"
		end select
		%>
		<td class="tdData" width="*">
		<input type="checkbox"  <%=xChk0%> name="chkKoumokuflg" onclick = "ajChangeDataflg(),ajChekBox()"/>項目名を出力する
		</td>
	</tr>
	
	<tr height="22px">
		<td class="tdHead font01" align="left" width="200px">
			商品情報ファイル名
		</td>
		<td class="tdData" width="*" style="font-size:13">
		<%xTxt=xItemfilename%>
		<input type="text" name="txtItemfileName" value="<%=xTxt%>" maxlength="46" size="63" onchange="ajChangeDataflg()"><font id ="idOutput1"/><%=xOutName%></font>
		</td>		
	</tr>
	<tr height="22px">
		<td class="tdHead font01" align="left" width="200px">
			ITF情報ファイル名
		</td>
		<%xTxt=xITFfilename%>
		<td class="tdData" width="*" style="font-size:13">
		<input type="text" name="txtITFfileName" value="<%=xTxt%>" maxlength="46" size="63" onchange="ajChangeDataflg()"><font id ="idOutput2"/><%=xOutName%></font>
		</td>		
	</tr>
	<tr height="22px">
		<td class="tdHead font01" align="left" width="200px">
			内訳情報ファイル名
		</td>
		<%xTxt=xNaiyakufilename%>
		<td class="tdData" width="*" style="font-size:13">
		<input type="text" name="txtNaiyakufileName" value="<%=xTxt%>" maxlength="46" size="63" onchange="ajChangeDataflg()"><font id ="idOutput3"/><%=xOutName%></font>
		</td>		
	</tr>
	<tr height="22px">
		<td class="tdHead font01" align="left" width="200px">
			画像添付ファイル情報ファイル名
		</td>
		<%xTxt=xImgfilename%>
		<td class="tdData" width="*" style="font-size:13">
		<input type="text" name="txtImgTempfileName" value="<%=xTxt%>" maxlength="46" size="63" onchange="ajChangeDataflg()"><font id ="idOutput4"/><%=xOutName%></font>
		</td>		
	</tr>
	<tr height="22px">
		<td class="tdHead font01" align="left" width="200px">
			画像添付ファイル名出力パターン
		</td>
		<%
		select case xImgfilePattern
		case "0"
		xChk0="Checked"
		xChk1=""
		xChk2=""
		case "1"
		xChk0=""
		xChk1="Checked"
		xChk2=""
		case "9"
		xChk0=""
		xChk1=""
		xChk2="Checked"
		end select
		%>
		<td class="tdData" width="*">
			<input type="radio" value="0" <%=xChk0%> name="rdoTemppattern" id="rdoTemppattern_0" onclick="ajChangeDataflg()"/><label for="rdoTemppattern_0">コード</label>
			<input type="radio" value="1" <%=xChk1%> name="rdoTemppattern" id="rdoTemppattern_1" onclick="ajChangeDataflg()"/><label for="rdoTemppattern_1">コード+商品名</label>
			<input type="radio" value="9" <%=xChk2%> name="rdoTemppattern" id="rdoTemppattern_9" onclick="ajChangeDataflg()"/><label for="rdoTemppattern_9">出力しない</label>
		</td>			
	</tr>
	
	<tr height="22px">
		<td class="tdHead font01" align="left" width="200px">
			食材情報ファイル名
		</td>
		<%xTxt=xShokuzaifilename%>
		<td class="tdData" width="*" style="font-size:13">
		<input type="text" name="txtShokuzaifilename" value="<%=xTxt%>" maxlength="46" size="63" onchange="ajChangeDataflg()"/><font id ="idOutput5"><%=xOutName%></font>
		</td>
	</tr>
	
	<tr>
		<td class="tdHead font01" align="left">
			アレルギー情報出力パターン
		</td>
		
		<td class="tdData" width="*" style="font-size:13">
			<%
			Select Case xAllerPatternKbn
				Case "1"
					xChk1="Checked"
					xChk2=""
					xdisabled="disabled"
					'区分がコードで文言が空欄（設定無し）の場合、初期値をセット（区分が文言の場合はあえて空白に設定が可能）
					If xAllerPatternWord_Include = "" Then
						xAllerPatternWord_Include = "含む"
					End If
					If xAllerPatternWord_NotInclude = "" Then
						xAllerPatternWord_NotInclude = "含まない"
					End If
					If xAllerPatternWord_NotEntered = "" Then
						xAllerPatternWord_NotEntered = "未入力"
					End If
					If xAllerPatternWord_RegistLater = "" Then
						xAllerPatternWord_RegistLater = "後日登録"
					End If
				Case "2"
					xChk1=""
					xChk2="Checked"
					xdisabled=""
			End Select
			%>
			<input type="radio" value="1" <%=xChk1%> name="rdoAllerPattern" id="rdoAllerPattern_1" onclick="ajChangeDataflg();afChgAllerPattern(1)"/><label for="rdoAllerPattern_1">コード</label>
			<input type="radio" value="2" <%=xChk2%> name="rdoAllerPattern" id="rdoAllerPattern_2" onclick="ajChangeDataflg();afChgAllerPattern(2)"/><label for="rdoAllerPattern_2">指定文言</label>
			<br>
			<table border="1" bordercolor="black" align="center">
			<tr>
				<td width="50px"  align="center" style="BACKGROUND-COLOR:#CCEEAA">コード</td>
				<td width="110px" align="center" style="BACKGROUND-COLOR:#CCEEAA">文言</td>
				<td width="110px" align="center" style="BACKGROUND-COLOR:#CCEEAA">備考</td>
			</tr>
			<tr>
				<td width="50px"  align="center">1</td>
				<td width="110px" align="center"><input type="text" name="txtAllerPatterWord_Include"     value="<%= xAllerPatternWord_Include%>"     maxlength="10" style="width:110px" onchange="ajChangeDataflg()" <%= xdisabled%>></td>
				<td width="110px" align="left"  >含む</td>
			</tr>
			<tr>
				<td width="50px"  align="center">2</td>
				<td width="110px" align="center"><input type="text" name="txtAllerPatterWord_NotInclude"  value="<%= xAllerPatternWord_NotInclude%>"  maxlength="10" style="width:110px" onchange="ajChangeDataflg()" <%= xdisabled%>></td>
				<td width="110px" align="left"  >含まない</td>
			</tr>
			<tr>
				<td width="50px"  align="center">0</td>
				<td width="110px" align="center"><input type="text" name="txtAllerPatterWord_NotEntered"  value="<%= xAllerPatternWord_NotEntered%>"  maxlength="10" style="width:110px" onchange="ajChangeDataflg()" <%= xdisabled%>></td>
				<td width="110px" align="left"  >未入力</td>
			</tr>
			<tr>
				<td width="50px"  align="center">*</td>
				<td width="110px" align="center"><input type="text" name="txtAllerPatterWord_RegistLater" value="<%= xAllerPatternWord_RegistLater%>" maxlength="10" style="width:110px" onchange="ajChangeDataflg()" <%= xdisabled%>></td>
				<td width="110px" align="left"  >後日登録</td>
			</tr>
			</table>
		</td>
	</tr>
	
</table>

<table width="500px"border="0">
<tr>
<td style="font-size:13">
<font color="red">※１　定期(パッチ)の出力は前回出力時より更新のあったデータが対象となります。</font>
</td>
</tr>
<tr>
<td style="font-size:13">
<font color="red">※２　同一ファイル名を設定すると同じファイル内に出力可能なITF情報、内訳情報<BR>
&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;画像情報が複数登録されている商品はn*m行表示されます。</font>
</td>
</tr>
<% '企業ログイン時のみ公開設定表示%>
<% If CStr(Session("wk_ComType")) = "3" AND  xMakerGyosyaCnt > 0 Then %>
    <tr>
        <td style="font-size:13">
            <font color="red">※３　公開設定で、チェックをつけた卸企業様にはDLﾊﾟﾀｰﾝを公開できます。</font>
        </td>
    </tr>
<% End If%>
<tr>
<td align="center">
	<input type="button" style="width:50px;" value=" 登録 " onclick="if(afNyoryokuchk(<%=Request("hidFoodCnt")%>)==true){if(confirm('登録してもよろしいですか？')==true){frmPatternTouroku.submit()}}" style="width:65px;background-color:tomato;color:white;"/>&nbsp;&nbsp;&nbsp;&nbsp;
	<input type="button" style="width:50px;" value="閉じる" onclick="winClose()"/>
</td>
</tr>
</table>

<% '企業ログイン時のみ公開設定表示%>
<% If CStr(Session("wk_ComType")) = "3" AND  xMakerGyosyaCnt > 0  Then %>
<%    xdisabled = "" %>
<%    xChecked  = "" %>
    <table width="500px" style="top:70px"  border="1" cellspacing="1" cellpadding="1" bordercolor="black">
	    <tr>
		    <td class="tdHead" width="360px"><font class="font01">&nbsp;公開設定</font></td>
		    <% if xOutputtype = "0" then %> 
		        <td class="tdHead" width="70px"><input type="button" name="btnAll"   value=" 全選択 "  onclick="afChecked(true, <%=xMakerGyosyaCnt%>);"/></td>
		        <td class="tdHead" width="70px"><input type="button" name="btnKaijo" value="選択解除"  onclick="afChecked(false,<%=xMakerGyosyaCnt%>);"/></td>
            <% else %> 
		        <td class="tdHead" width="70px"><input type="button" name="btnAll"   value=" 全選択 " disabled onclick="afChecked(true, <%=xMakerGyosyaCnt%>);"/></td>
		        <td class="tdHead" width="70px"><input type="button" name="btnKaijo" value="選択解除" disabled onclick="afChecked(false,<%=xMakerGyosyaCnt%>);"/></td>
		    <% end if %>
	    </tr>
        <tr>
	        <td class="tdSub"  colspan="3">
                <font class="font01">&nbsp;業者選択</font>
            </td>
        </tr>
    </table>
    <table width="500px" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
        <input type="hidden" name="hidGyosyaCnt" value="<%=xMakerGyosyaCnt%>">
        <%    
	    for xIdx = 0 to xMakerGyosyaCnt - 1	    	    
	    %>
	        <% if xMakerGyosya(2,xIdx) = "checked" then %>
	            <input type="hidden" name="hidGSentaku<%=xIdx%>" value="<%=xMakerGyosya(0,xIdx)%>"/>
	        <% else %>
	            <input type="hidden" name="hidGSentaku<%=xIdx%>" value=""/>
	        <% end if %>
            <tr>               
                <td class="tdData" width="20px">
                <% if xOutputtype = "0" then %>
                    <input type="checkbox" name="chkSentaku<%=xIdx%>"  value="<%=xMakerGyosya(0,xIdx)%>" <%=xMakerGyosya(2,xIdx)%>  <%=xMakerGyosya(3,xIdx)%> 
	                       onclick="afAllCheck(<%=xIdx%>,<%=xMakerGyosyaCnt%>);
	                                afHidSet(<%=xIdx%>,<%=xMakerGyosya(0,xIdx)%>);"					            					                
				           onchange="ajChangeDataflg();"
		           />
		        <% else %>     
                    <input type="checkbox" name="chkSentaku<%=xIdx%>"  value="<%=xMakerGyosya(0,xIdx)%>" <%=xMakerGyosya(2,xIdx)%>  disabled 
	                       onclick="afAllCheck(<%=xIdx%>,<%=xMakerGyosyaCnt%>);
	                                afHidSet(<%=xIdx%>,<%=xMakerGyosya(0,xIdx)%>);"			
	                />
		        <% end if %>     	
                </td>
                <td class="tdData" colspan="2">
                    &nbsp;<%=xMakerGyosya(1,xIdx)%>
                </td>

            </tr>	
        <% next %>
    </table>
    <table width="500px" >
        <tr>
            <td align="center">
	            <input type="button" style="width:50px;" value=" 登録 " onclick="if(afNyoryokuchk(<%=Request("hidFoodCnt")%> )==true){if(confirm('登録してもよろしいですか？')==true){frmPatternTouroku.submit()}}" style="width:65px;background-color:tomato;color:white;"/>&nbsp;&nbsp;&nbsp;&nbsp;
	            <input type="button" style="width:50px;" value="閉じる" onclick="winClose()"/>
            </td>
        </tr>
    </table>
    
<% End If %>
</form>
</body>
</html>

<%
end function
%>

<%function InsertMaster
'************************************************************************
'*  関数名    : function InsertMaster() 
'*  機能概要  : データ登録・修正
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成  by Seike
'*            : 2010/07/12 Rev 10.7.12 項目名出力・食材情報を追加　by 神田
'*            : 2014/07/02 Rev 14.7.02 食の安心２次対応　by 樋野
'*            : Rev 20.11.13 No.165 食の安心情報サービスへのアレルゲン一覧表の機能追加（s-1037） by 鈴木
'************************************************************************
Dim xDate
Dim xfileType
Dim xShokuzaiFileName
Dim xData
Dim xGyosyaCd
Dim xGyosyaCnt
Dim xPatternId
Dim xIdx		'ｶｳﾝﾀ
Dim xAllerPatternWord_Include
Dim xAllerPatternWord_NotInclude
Dim xAllerPatternWord_NotEntered
Dim xAllerPatternWord_RegistLater

On Error Resume Next

	InsertMaster = false

	'日付は時と分を結合しておく。
	if Request("rdoOutputKeisiki") = 0 then
		xDate = ""
	else
		xDate = Request("selHour") & ":" & Request("selMin")
	end if
	
	'アレルゲン情報出力パターン区分が指定文言の場合のみ入力文言を登録
	xAllerPatternWord_Include     = ""
	xAllerPatternWord_NotInclude  = ""
	xAllerPatternWord_NotEntered  = ""
	xAllerPatternWord_RegistLater = ""
	If Trim(CStr(Request("rdoAllerPattern"))) = "2" Then
		xAllerPatternWord_Include     = Trim(CStr(Request("txtAllerPatterWord_Include")))
		xAllerPatternWord_NotInclude  = Trim(CStr(Request("txtAllerPatterWord_NotInclude")))
		xAllerPatternWord_NotEntered  = Trim(CStr(Request("txtAllerPatterWord_NotEntered")))
		xAllerPatternWord_RegistLater = Trim(CStr(Request("txtAllerPatterWord_RegistLater")))
	End If
	
	'▼トランザクション開始▼
	objConn.BeginTrans
	'□■　パターンID有(更新)　■□
	if Request("hidPatternID") <> ""  then
		if Request("rdoOutputKeisiki") = "2" then
			'■更新対象以外の定期パッチの件数をカウント■
			xSql = " SELECT COUNT(*) "
			xSql = xSql	& " FROM M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ "
			xSql = xSql	& " WHERE 企業CD = " & Session("wk_ComCD")
			xSql = xSql	& " AND 出力形式 = 2 "
			if Session("wk_ComType") = 4 then
				xSql = xSql	& " AND 企業区分 = 3"
			else
				xSql = xSql	& " AND 企業区分 = " & Session("wk_ComType")
			end if
			xSql = xSql	& " AND パターンID <> " & Request("hidPatternID")
			apstrResult = cfMkArraySearchData(xSQL,agstrItemNumber,agstrItemInfo,false)
			'■最大件数以上の場合はエラー(現在は2件)■
			if agstrItemInfo(0,0) >= CON_MAXPATCH_CNT then
			'■エラーログ■
				Call csOutputLogTxt(err.number, "InsertMaster(update_pattern.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
				call asDisplayMsg(999)
				objConn.RollbackTrans
				call cfCloseDatabase
				exit function
			end if
		end if
	
		if Request("rdofileKeisiki")=1 then
			xfileType = ".DAT"
		else
			xfileType = ".CSV"
		end if
		
		'食材情報ﾌｧｲﾙ名が入力されていない場合は""に
		if Request("txtShokuzaifilename") = "" Then
			xShokuzaiFileName = ""
		else
			xShokuzaiFileName = Request("txtShokuzaifilename") & xfileType
		end if
		
		xSql = xSql	&	" UPDATE	M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ "
		xSql = xSql	&	" SET		企業CD							=	"	& Session("wk_ComCD")
		if Session("wk_ComType") = 4 then
			xSql = xSql	&	" ,			企業区分						=	3"
		else
			xSql = xSql	&	" ,			企業区分						=	"	& Session("wk_ComType")
		end if
		xSql = xSql	&	" ,			パターン名						=	'"	& Request("txtPatternName") & "'"
		xSql = xSql	&	" ,			ファイル形式					=	"	& Request("rdofileKeisiki")
		xSql = xSql	&	" ,			出力形式						=	"	& Request("rdoOutputKeisiki")
		xSql = xSql	&	" ,			出力時刻						=	'"	& xDate & "'"
		xSql = xSql	&	" ,			商品情報ファイル名				=	'"	& Request("txtItemfileName") & xfileType & "'"
		xSql = xSql	&	" ,			ITF情報ファイル名				=	'"	& Request("txtITFfileName") & xfileType & "'"
		xSql = xSql	&	" ,			内訳情報ファイル名				=	'"	& Request("txtNaiyakufileName") & xfileType & "'"
		xSql = xSql	&	" ,			画像添付ファイル情報ファイル名	=	'"	& Request("txtImgTempfileName") & xfileType & "'"
		xSql = xSql	&	" ,			画像ファイル名出力パターン		=	"	& Request("rdoTemppattern")
		xSql = xSql &   " ,			項目名出力フラグ				=	"	& Request("hidChkKoumoku")
		xSql = xSql	&	" ,			食材情報ファイル名				=	'"	& xShokuzaiFileName & "'"
		xSql = xSql	&	" ,			ｱﾚﾙｷﾞｰ情報出力ﾊﾟﾀｰﾝ区分				=	"	& Trim(CStr(Request("rdoAllerPattern")))
		xSql = xSql	&	" ,			ｱﾚﾙｷﾞｰ情報出力文言_含む				=	'"	& xAllerPatternWord_Include & "'"
		xSql = xSql	&	" ,			ｱﾚﾙｷﾞｰ情報出力文言_含まない			=	'"	& xAllerPatternWord_NotInclude & "'"
		xSql = xSql	&	" ,			ｱﾚﾙｷﾞｰ情報出力文言_未入力			=	'"	& xAllerPatternWord_NotEntered & "'"
		xSql = xSql	&	" ,			ｱﾚﾙｷﾞｰ情報出力文言_後日登録			=	'"	& xAllerPatternWord_RegistLater & "'"
		xSql = xSql	&	" ,			ユーザID						=	'"	& Session("LogonID") & "'"
		xSql = xSql	&	" ,			更新日時						=	'"	& cfSetDatetime() & "'"
		xSql = xSql &	" WHERE		パターンID						=	" & Request("hidPatternID")
		objConn.execute xSQL
		If ERR.NUMBER = 0 Then
			'■マスターログの挿入■
			Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
		'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(err.number, "InsertMaster(update_pattern.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit function
		End If
		'□■　明細　■□
		xSql = "	DELETE	M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ明細 "
		xSql = xSql	& " WHERE パターンID = " & Request("hidPatternID")
		objConn.execute xSQL
	
		'■マスターログの挿入■
		If ERR.NUMBER = 0 Then
			Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		else
			'■エラーログ■
			Call csOutputLogTxt(err.number, "InsertMaster(update_pattern.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
			call asDisplayMsg(99)
			objConn.RollbackTrans
		end if

		xSql =			" INSERT INTO M_FDB商品情報条件設定_パターン明細 "
		xSql = xSql	&	" (パターンID,マスタ識別CD,項目連番,表示順,ユーザID,更新日時,常時DLﾌﾗｸﾞ)"
		xSql = xSql	&	" SELECT " & Request("hidPatternID") & "as パターンID "
		xSql = xSql	&	" ,	マスタ識別CD "
		xSql = xSql	&	" ,	項目連番 "
		xSql = xSql	&	" , DL表示順 AS 表示順 "
		xSql = xSql	&	" ,'"	&	Session("LogonID") & "' AS ユーザID"
		xSql = xSql	&	" , 作成日時 AS 更新日時 "
		xSql = xSql	&	" , CASE WHEN 常時表示ﾌﾗｸﾞ = 1 THEN 1 ELSE 0 END AS 常時DLﾌﾗｸﾞ"
		xSql = xSql	&	" FROM WM_FDB商品情報条件設定_パターン明細 "
		xSql = xSql	&	" WHERE SESSIONID ='" & Session.SessionID & "'"
		xSql = xSql &	" AND   作成日時 = '" & Request("hidCreateData") & "'"
		xSql = xSql &	" AND   選択フラグ = 1 "

		objConn.execute xSQL	
		If ERR.NUMBER = 0 Then
			'■マスターログ■
			Call csInsLog(0,xSQL,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
		'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(err.number, "InsertMaster(update_pattern.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit function
		End If
		xPatternId = Request("hidPatternID")
	else
		'□■　パターンID無(新規)　■□
		
	if Request("rdoOutputKeisiki") = "2" then
		'■定期パッチの件数をカウント■
		xSql = " SELECT COUNT(*) "
		xSql = xSql	& " FROM M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ "
		xSql = xSql	& " WHERE 企業CD = " & Session("wk_ComCD")
		xSql = xSql	& " AND 出力形式 = 2 "
		if Session("wk_ComType") = 4 then
			xSql = xSql	& " AND 企業区分 = 3"
		else
			xSql = xSql	& " AND 企業区分 = " & Session("wk_ComType")
		end if
		apstrResult = cfMkArraySearchData(xSQL,agstrItemNumber,agstrItemInfo,false)
		'■最大件数以上の場合はエラー(現在は2件)■
		if agstrItemInfo(0,0) >= CON_MAXPATCH_CNT then
		'■エラーログ■
			Call csOutputLogTxt(err.number, "InsertMaster(update_pattern.asp):" & err.Description & "【SQL】" & xSQL, "Error","fmf100")
			call asDisplayMsg(999)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit function
		end if
	end if
		
		if Request("rdofileKeisiki")=1 then
			xfileType = ".DAT"
		else
			xfileType = ".CSV"
		end if
		
		'食材情報ﾌｧｲﾙ名が入力されていない場合は""に
		if Request("txtShokuzaifilename") = "" Then
			xShokuzaiFileName = ""
		else
			xShokuzaiFileName = Request("txtShokuzaifilename") & xfileType
		end if
		
		xSql =			" INSERT INTO M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ "
		xSql = xSql &	" (企業区分,企業CD,パターン名,ファイル形式,出力形式,出力時刻,商品情報ファイル名,ITF情報ファイル名,内訳情報ファイル名,画像添付ファイル情報ファイル名,画像ファイル名出力パターン,項目名出力フラグ,食材情報ファイル名"
		xSql = xSql &	",ｱﾚﾙｷﾞｰ情報出力ﾊﾟﾀｰﾝ区分"
		xSql = xSql &	",ｱﾚﾙｷﾞｰ情報出力文言_含む"
		xSql = xSql &	",ｱﾚﾙｷﾞｰ情報出力文言_含まない"
		xSql = xSql &	",ｱﾚﾙｷﾞｰ情報出力文言_未入力"
		xSql = xSql &	",ｱﾚﾙｷﾞｰ情報出力文言_後日登録"
		xSql = xSql &	",ユーザID,更新日時)"
		xSql = xSql	&	" SELECT "
		if Session("wk_ComType") = 4 then
			xSql = xSql	& " 3 AS 企業区分"
		else
			xSql = xSql	& Session("wk_ComType") & " AS 企業区分 "
		end if
		xSql = xSql	&	" , "	& Session("wk_ComCD") & " AS 企業CD "
		xSql = xSql	&	" ,'"	& Request("txtPatternName") & "' AS パターン名 "
		xSql = xSql	&	" , "	& Request("rdofileKeisiki") & " AS ファイル形式 "
		xSql = xSql	&	" , "	& Request("rdoOutputKeisiki") & " AS 出力形式 "
		xSql = xSql	&	" ,'"	& xDate & "' AS 出力時刻 "
		xSql = xSql	&	" ,'"	& Request("txtItemfileName") & xfileType &"' AS 商品情報ファイル名 "
		xSql = xSql	&	" ,'"	& Request("txtITFfileName") & xfileType &"' AS ITF情報ファイル名 "
		xSql = xSql	&	" ,'"	& Request("txtNaiyakufileName") & xfileType &"' AS 内訳情報ファイル名 "
		xSql = xSql	&	" ,'"	& Request("txtImgTempfileName") & xfileType &"' AS 画像添付ファイル情報ファイル名 "
		xSql = xSql	&	" , "	& Request("rdoTemppattern") & " AS 画像ファイル名出力パターン "
		xSql = xSql &   " , "	& Request("hidChkKoumoku") & " AS 項目名出力フラグ "
		xSql = xSql &   " ,'"	& xShokuzaiFileName & "' AS 食材情報ファイル名 "
		xSql = xSql &	" , "	& Trim(CStr(Request("rdoAllerPattern"))) & " AS ｱﾚﾙｷﾞｰ情報出力ﾊﾟﾀｰﾝ区分"
		xSql = xSql &	" ,'"	& xAllerPatternWord_Include & "' AS ｱﾚﾙｷﾞｰ情報出力文言_含む"
		xSql = xSql &	" ,'"	& xAllerPatternWord_NotInclude & "' AS ｱﾚﾙｷﾞｰ情報出力文言_含まない"
		xSql = xSql &	" ,'"	& xAllerPatternWord_NotEntered & "' AS ｱﾚﾙｷﾞｰ情報出力文言_未入力"
		xSql = xSql &	" ,'"	& xAllerPatternWord_RegistLater & "' AS ｱﾚﾙｷﾞｰ情報出力文言_後日登録"
		xSql = xSql	&	" ,'"	& Session("LogonID") & "' AS ユーザID"
		xSql = xSql	&	" ,'"	& cfSetDatetime() & "' AS 更新日時 "
		objConn.execute xSql
		If ERR.NUMBER = 0 Then
			'■マスターログの挿入■
			Call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
		'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(err.number, "InsertMaster(update_pattern.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf100")
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit function
		End If

		'M_FDB商品情報条件設定_ﾊﾟﾀｰﾝの最大パターンID取得(先ほど登録したもの)
		xSql = " SELECT max(ﾊﾟﾀｰﾝID) "
		xSql = xSql & " FROM M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ "
		apstrResult = cfMkArraySearchData(xSQL,agstrItemNumber,agstrItemInfo,false)
		'Insert
		xSql =			" INSERT INTO M_FDB商品情報条件設定_パターン明細 "
		xSql = xSql	&	" (パターンID,マスタ識別CD,項目連番,表示順,ユーザID,更新日時,常時DLﾌﾗｸﾞ)"
		xSql = xSql	&	" SELECT " & agstrItemInfo(0,0) & "AS パターンID "
		xSql = xSql	&	" ,	マスタ識別CD "
		xSql = xSql	&	" ,	項目連番 "
		xSql = xSql	&	" , DL表示順 AS 表示順 "
		xSql = xSql	&	" ,'"	&	Session("LogonID") & "' AS ユーザID"
		xSql = xSql	&	" , 作成日時 AS 更新日時 "
		xSql = xSql	&	" , CASE WHEN 常時表示ﾌﾗｸﾞ = 1 THEN 1 ELSE 0 END AS 常時DLﾌﾗｸﾞ"
		xSql = xSql	&	" FROM WM_FDB商品情報条件設定_パターン明細 "
		xSql = xSql	&	" WHERE SESSIONID ='" & Session.SessionID & "'"
		xSql = xSql &	" AND   作成日時 = '" & Request("hidCreateData") & "'"
		xSql = xSql &	" AND (選択フラグ = 1) "
		objConn.execute xSql	
		If ERR.NUMBER = 0 Then
			'■マスターログ■
			Call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		Else
		'ｴﾗｰﾛｸﾞ
			Call csOutputLogTxt(err.number, "InsertMaster(update_pattern.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf100")
			call asDisplayMsg(99)
			objConn.RollbackTrans
			call cfCloseDatabase
			exit function
		End If
	    
	    xPatternId = agstrItemInfo(0,0)
	end if
	
'企業ログイン時のみ
    If CStr(Session("wk_ComType")) = "3" Then 
        xDeleteFlg = 0
        If Request("hidPatternID") <> "" then    '更新   
            xDeleteFlg = 1
        End If
        If Request("rdoOutputKeisiki") > "0" then   'バッチ選択のとき
            xDeleteFlg = 2
        End If        
        '■修正時データ消去■
        If xDeleteFlg > 0 and Request("hidPatternID") <> "" then
            xSql = ""
            xSql = xSql & " DELETE  " 
            xSql = xSql & " M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ公開設定 "      
		    xSql = xSql	& " WHERE ﾊﾟﾀｰﾝID =  " & Request("hidPatternID") 
		    objConn.execute xSql
		    '■マスターログの挿入■
		    If ERR.NUMBER = 0 Then
			    Call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		    Else
			    '■エラーログ■
			    Call csOutputLogTxt(err.number, "InsertMaster(update_pattern.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf100")
			    call asDisplayMsg(99)
			    objConn.RollbackTrans
		    End If        
        End If
	
        xGyosyaCnt = Request("hidGyosyaCnt") 

        If xDeleteFlg = 0 or xDeleteFlg = 1   Then
        For xIdx = 0 to xGyosyaCnt - 1
	        xGyosyaCd = Request("chkSentaku" & xIdx)
    	    If Trim(xGyosyaCd) = "" or Isnull(Trim(xGyosyaCd)) Then
    	    Else
               	'全業者選択時
               	If xidx = 0	Then               	
			        xGyosyaCd = 0
            		xIdx = xGyosyaCnt
	            End If
                xSql = ""
                xSql = xSql & " INSERT INTO "
                xSql = xSql & " M_FDB商品情報条件設定_ﾊﾟﾀｰﾝ公開設定  "
                xSql = xSql & " ( "
                xSql = xSql & "  ﾊﾟﾀｰﾝID ,"
                xSql = xSql & "  業者CD  ,"
                xSql = xSql & "  ﾕｰｻﾞID  ,"
                xSql = xSql & "  更新日付 "
                xSql = xSql & " ) "
                xSql = xSql & " VALUES  "
                xSql = xSql & " ( "
                xSql = xSql	& "    " & xPatternId         
                xSql = xSql	& " ,  " & xGyosyaCd             
		        xSql = xSql	& " , '" & Session("LogonID") & "' "
		        xSql = xSql	& " , '" & cfSetDatetime()    & "' "
                xSql = xSql & " ) " 
		        objConn.execute xSql
		        If ERR.NUMBER = 0 Then
			        '■マスターログ■
			        Call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)			        
		        Else
		           'ｴﾗｰﾛｸﾞ
			        Call csOutputLogTxt(err.number, "InsertMaster(update_pattern.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf100")
			        call asDisplayMsg(99)
			        objConn.RollbackTrans
			        call cfCloseDatabase
			        Exit Function
		        End If
	        End If
        next         
        End If         
     End If    

     objConn.CommitTrans
    
	InsertMaster = true
	
	call cfCloseDatabase
	'▲トランザクション終了▲
%>
	<body onload="frmnull.submit(),frmClose.submit(),afClose()">
		<form name="frmClose" action="meisai.asp" target="fraMeisai">
			<input type="hidden" name="radioKensaku" value="2"/>
		</form>
		<form name="frmnull" target="PatternWin" action="close.asp">
		</form>
	</body>
	</html>
<%end function%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 0
		apstrMsg = "表示できるメニューがありません<br>(管理者に問い合わせてください)"
	case 99
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	case 100
		apstrMsg = "選択されたパターンIDのデータが<br>消去されています。"
	case 999
		apstrMsg = "項目「出力形式」で設定できる<br>定期(パッチ)の件数は最大" & CON_MAXPATCH_CNT & "件までです。"
	end select	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<body>
<br><br>
<form target="fraMeisai" id=form1 name=form1>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="80%" width="200px">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font></center></td></tr>
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<input type="button" value="閉じる" onclick="top.window.close();"></center></td></tr>
	</table>
</form>
</body>
</html>
<% 
End sub
%>