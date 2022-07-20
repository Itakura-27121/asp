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
'*  ファイル名  : select_item.asp
'*  機能概要    : リストを表示
'*  備考        : FDB専用画面
'*  更新履歴    : 2009/11/4  新規作成  by Seike
'*              : 2010/07/12 Rev 10.7.12 検索条件をhidden項目として追加　by 神田
'*              : 2014/07/02 Rev 14.7.02 食の安心２次対応　by 樋野
'*              : Rev 22.1.12  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.6.8   V2A9-278 食の安心情報サービス　アレルゲン項目追加対応（s-1128）by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<%'↓文字化け対策のためheadタグ以下でinclude%>
<!--#INCLUDE FILE="vbscriptConst.asp" -->
<!--#INCLUDE FILE="javascript.asp" -->
<script language="JavaScript">
<!--
    //ブラウザの戻るボタンを無効化
    history.forward();
    //-->

    //■全選択押下時前ボタンを押下不可にする■
    function ajAllDisabled() {
        var xZensentakuButton0 = document.getElementById("ZensentakuButton0");
        var xZensentakuButton1 = document.getElementById("ZensentakuButton1");
        var xTxt
        var xloop
        var xloopNumber
        xTxt = document.frmSelectReload.TuikaButton
        //■追加ボタンがひとつでも定義されている時だけ■
        if (xTxt != undefined) {
            if (xTxt.length != undefined) {
                xloopNumber = xTxt.length
                for (xloop = 0; xloop < xloopNumber; xloop++) {
                    xTxt[xloop].disabled = true;
                }
            } else {
                xTxt.disabled = true;
            }
        }
        //■全選択ボタンは必ず2つ■
        xZensentakuButton0.disabled = true
        xZensentakuButton1.disabled = true

        return true;
    }

    //■全選択押下時前ボタンを押下可にする■
    function ajAllabled() {
        var xZensentakuButton0 = document.getElementById("ZensentakuButton0");
        var xZensentakuButton1 = document.getElementById("ZensentakuButton1");
        var xTxt
        var xloop
        var xloopNumber
        xTxt = document.frmSelectReload.TuikaButton
        //■追加ボタンがひとつでも定義されている時だけ■
        if (xTxt != undefined) {
            if (xTxt.length != undefined) {
                xloopNumber = xTxt.length
                for (xloop = 0; xloop < xloopNumber; xloop++) {
                    xTxt[xloop].disabled = false;
                }
            } else {
                xTxt.disabled = false;
            }
        }
        //■全選択ボタンは必ず2つ■
        xZensentakuButton0.disabled = false;
        xZensentakuButton1.disabled = false;

        return true;
    }

    function ajAllSelect() {
        //■全選択押下時ボタン制御■
        ajAllDisabled();
        //■UpdateItemのボタン制御■
        parent.fraupdate_item.ajAllDisabled();
        //■テーブルが変わった判断をする■
        ajSetDataChangeflg();
        //■フェイズを全選択用にセット■
        parent.fraupdate_item.frmUpdateReload.hidPhase.value = 2;
        //■全選択実行■
        parent.fraupdate_item.frmUpdateReload.submit();
    }

</script>
<%
	Dim agstrItemInfo()		'商品情報テーブル
	Dim agstrItemNumber		'商品情報アイテム数
	Dim agstrITFInfo()		'ITF情報テーブル
	Dim agstrITFNumber		'ITF情報アイテム数
	Dim agstrNaiyakuInfo()	'内訳情報テーブル
	Dim agstrImgfileInfo()	'画像添付ファイル情報テーブル
	Dim xIdx				'Index用変数
	Dim xSql				'SQL文
	Dim xSelectItemCnt		'アイテム数
	Dim xSelectItemTbl()	'アイテムテーブル
	Dim apstrResult			'結果格納用変数
	
	Dim xbgcolor			'bgcolor
	Dim xbgcolorOn			'bgcolorOn用
	Dim xfontcolor			'フォントカラー
	
	Dim xHyouzijun			'表示順
	
	Dim xShoriTbl			'処理テーブル
	Dim xShohinSort 		'商品情報フラグ並び
	
	call Main()

sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	if cfConnectDatabase = false then	'DB接続
		Call csOutputLogTxt(err.number, "Main(select_item.asp):" & err.Description & "接続ｴﾗｰ", "Error","fmf100")
		call asDisplayMsg(99)
		exit Sub
	end if
	if Request("hidPhase") = "3" then
	'■リロード■
	elseif Request("hidPhase") = "2" then
	'■全項目に選択フラグをたてる(SelectItemの全選択押下時)■
		call asAllKaijo
		'call asAllSentaku
	elseif Request("hidPhase")="1" then		
	'■選択項目に表示フラグをたてる(SearchItemから偏移時)■
		call asUpdateHyouziflg()
	else
	'■選択項目に選択フラグを解除する(UpdateItemから偏移時)■
		call afMakeWMSentaku(Request("hidMastercd"),Request("hidRenban"),Request("hidUpdateflg"))
	end if
	'■表示項目を選択する■
	call asSelectHyouziKoumoku
	
	call cfCloseDatabase
	
	call asMakeHTML
	
end Sub
%>

<%
Sub asMakeHTML
'************************************************************************
'*  関数名      : Sub asMakeHTML() 
'*  機能概要    : HTML作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2009/11/4 Rev 9.11.4 新規作成  by Seike
'*              : 2010/07/12 Rev 10.7.12 検索条件をhidden項目として追加　by 神田
'*              : Rev 22.1.12  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<%if Request("hidPhase") = "2" then%>
<body onload="parent.fraupdate_item.frmUpdateReload.submit()" onunload="ajKoumokuInfoWindowChk();">
<%else%>
<body onunload="ajKoumokuInfoWindowChk();">
<%end if%>
<table border="0" align="center" width="305px" bordercolor="black" height="58px">
		<tr>
			<td>&nbsp;</td>
			<td>&nbsp;</td>
		</tr>
		<tr>
			<td align="left" style="font-size:25">
				<strong>||項目選択</strong>
			</td>
			<td align="right">
				<input type="button" name="ZensentakuButton0" id="ZensentakuButton0" value="全選択" onclick="ajAllSelect();">
			</td>		
		</tr>
		
		<%'項目制御の場合は説明文を記載する%>
		<%Select Case Trim(CStr(Request("hidKoumokuSentaku")))%>
		
		<%Case "0" %>
			<%'非公開制御の場合%>
			<tr>
				<td colspan="2" align="left" style="font-size:15; color:#ff0000">
					<strong>指定した対象店舗に対して「非公開」とする<br>項目を選択してください。</strong>
				</td>
			</tr>		
		<%Case "1" %>
			<%'公開制御の場合%>
			<tr>
				<td colspan="2" align="left" style="font-size:15; color:#ff0000">
					<strong>指定した対象店舗に対して「公開」とする<br>項目を選択してください。</strong>
				</td>
			</tr>
		<%End Select%>
		
</table>
<table border="1" align="center" width="305px" bordercolor="black">
	<tr class="tdHead font01">
		<td width="*" align="center" style="font-size:13">
			項目
		</td>
		<td width="40px" align="center" style="font-size:13">
			選択
		</td>
	</tr>
	<form action="select_item.asp" method="POST" name="frmSelectReload" target="fraselect_item">
<%call asHyoziKoumoku()%>
			<%'■選択フラグを立てるカテゴリー情報■%>
			<input type="hidden" name="hidMastercd"			value="0">
			<Input type="hidden" name="hidRenban"			value="0">
			<Input type="hidden" name="hidUpdateflg"		value="0">
			<%'絞込みチェック情報%>
			<input type="hidden" name="hidSentaku"			value="<%=Request("hidSentaku")%>">
			<%'■SearchItem押下ボタン情報■%>
			<input type="hidden" name="hidItem"				value="<%=Request("hidItem")%>" >
			<input type="hidden" name="hidITF"				value="<%=Request("hidITF")%>" >
			<input type="hidden" name="hidNaiyaku"			value="<%=Request("hidNaiyaku")%>">
			<input type="hidden" name="hidImgfile"			value="<%=Request("hidImgfile")%>">
			<%'食材ﾏｽﾀ情報%>
			<input type="hidden" name="hidFoodMst"			value="<%=Request("hidFoodMst")%>">
			
			<%'■その他必要保持情報■%>
			<input type="hidden" name="hidCreateData"		value="<%=Request("hidCreateData")%>">
			<input type="hidden" name="hidShoriTblflg"		value="<%=Request("hidShoriTblflg")%>">
			<input type="hidden" name="hidHikoukaiShoriflg" value="<%=Request("hidHikoukaiShoriflg")%>">
			<input type="hidden" name="hidShokaiflg"		value="<%=Request("hidShokaiflg")%>">
			<input type="hidden" name="hidPatternID"		value="<%=Request("hidPatternID")%>">
			<input type="hidden" name="hidTishoTenpo"		value="<%=Request("hidTishoTenpo")%>">
			<input type="hidden" name="txtHyouzijun"		value="<%=Request("txtHyouzijun")%>">
			<input type="hidden" name="hidKoumokuSentaku"	value="<%=Request("hidKoumokuSentaku")%>">	<%'非公開/公開ﾎﾞﾀﾝ%>
			<input type="hidden" name="hidTaishoShohin"		value="<%=Request("hidTaishoShohin")%>">	<%'PB/NB分類ｺｰﾄﾞ%>
			<input type="hidden" name="radioKensaku"        value="<%=Request("radioKensaku")%>">
			
			<%'■検索条件情報■%>
			<input type="hidden" name="hidKensakuJouken" value="<%=Request("hidKensakuJouken")%>">
			
			<%'■Phase情報■%>
			<input type="hidden" name="hidPhase"			value="1">
			<%'■表示順用■%>
			<input type="hidden" name="hidHyozijunMaster">
			<input type="hidden" name="hidHyozijunRenban">
			<%'■照会画面一時設定用■%>
			<input type="hidden" name="hidTorihikiCD" value="<%=Request("hidTorihikiCD")%>">
			<input type="hidden" name="hidTorihikikbn" value="<%=Request("hidTorihikikbn")%>">
		</form>
</table>
<table border="0" align="center" width="305px" bordercolor="black">
		<td align="right">
			<input type="button" name="ZensentakuButton1" id="ZensentakuButton1" value="全選択" onclick="ajAllSelect();">
		</td>
</table>
</body>
</html>
<%end sub%>

<%
Sub asSelectHyouziKoumoku
'************************************************************************
'*  関数名　　: Sub asSelectHyouziKoumoku
'*  版数　　　: 001
'*  機能概要　: HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/4 Rev 9.11.4 新規作成  by Seike
'*			  : 2014/07/02 Rev 14.7.02 食の安心２次対応　by 樋野
'************************************************************************
	'HTML表示
	select case Request("hidShoriTblflg")
	case "2"
		xShoriTbl = " WM_FDB商品情報条件設定_パターン明細 "
	case else
		xShoriTbl = " WM_FDB商品情報条件設定_項目設定 "
	end select
	'表示フラグが1のものを取り出す
	xSql =			" SELECT	DISTINCT 項目名 ,項目連番,選択フラグ,マスタ識別CD,常時表示フラグ,注釈ポップアップフラグ"
    select case Request("hidShoriTblflg")
	case "2"
	    xSql = xSql	&	" , 表示順 + 1 AS 表示順 "
		xSql = xSql	&	" ,商品情報ﾌﾗｸﾞ	"
	case else	
	    xSql = xSql	&	" ,表示順 "
	end select	
	xSql = xSql	&	" FROM		" & xShoriTbl
	xSql = xSql	&	" WHERE   ((表示フラグ		=   1) "
	xSql = xSql	&	" OR       (常時表示フラグ	=   1  "
	xSql = xSql	&	" AND		マスタ識別CD	=   0)) "
	xSql = xSql	&	" AND		SESSIONID		='"	& Session.SessionID & "'"
	xSql = xSql	&	" AND		作成日時		='"	& Request("hidCreateData") & "'"
	if Request("hidShoriTblflg") ="0" then
		xSql = xSql	&   " AND       照会フラグ  = 0 "
	end if

	'■追加■
	IF Request("hidShoriTblflg") = "2"  and  Request("hidPatternID")="" and (CStr(Session("wk_ComType")) = 2 or CStr(Session("wk_ComType")) = 3) Then
	    xSql = xSql &	" UNION ALL "
	    xSql = xSql &	" SELECT "
        xSql = xSql &	" DISTINCT 項目名 "
        xSql = xSql &	" , 項目連番 "
        xSql = xSql &	" , 選択フラグ "
        xSql = xSql &	" , マスタ識別CD "
        xSql = xSql &	" ,1 AS 常時表示フラグ "
        xSql = xSql &	" ,0 AS 注釈ポップアップフラグ "
	    If CStr(Session("wk_ComType")) = "2" Then
	        xSql = xSql &	" , CASE WHEN 項目連番 = 7  THEN 1 ELSE 2 END "
	    End If  
	    If CStr(Session("wk_ComType")) = "3" Then
	        xSql = xSql &	" , CASE WHEN 項目連番 = 1  THEN 1 ELSE 2 END "
	    End If       
        xSql = xSql &	" AS 表示順 "
	    xSql = xSql	&	" , 0 AS 商品情報ﾌﾗｸﾞ	"
  	    xSql = xSql &	" FROM WM_FDB商品情報条件設定_パターン明細 "
	    If CStr(Session("wk_ComType")) = "2" Then
	        xSql = xSql &	" WHERE 項目連番 IN (7,8) "
	    End If  
	    If CStr(Session("wk_ComType")) = "3" Then
	        xSql = xSql &	" WHERE 項目連番 IN (1,2) "
	    End If   
	    xSql = xSql &	" AND  マスタ識別CD = 9"  
	    xSql = xSql	&	" AND  常時表示フラグ = 1 "
	    xSql = xSql	&	" AND  SESSIONID    ='" & Session.SessionID & "'"
	    xSql = xSql	&	" AND  作成日時     ='" & Request("hidCreateData") & "'"	    
	End If	    
    	
    select case Request("hidShoriTblflg")
    case "2"	
	    xSql = xSql	&	" ORDER BY 常時表示フラグ DESC,商品情報ﾌﾗｸﾞ,マスタ識別CD,表示順,項目連番 "
    case else
        xSql = xSql	&	" ORDER BY 常時表示フラグ DESC,マスタ識別CD,表示順,項目連番 "
    end select
			
	apstrResult = cfMkArraySearchData(xSql,xSelectItemCnt,xSelectItemTbl,false)

	end sub%>
<%
Sub asAllSentaku()
'************************************************************************
'*  関数名　　: asAllSentaku() 
'*  版数　　　: 001
'*  機能概要　: 表示されているカテゴリー全てに表示フラグをたてる
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
	Dim xHyouziItemCnt		'◆表示カテゴリー数◆
	Dim xHyouziItemTbl()	'◆表示カテゴリーテーブル◆
	
	Dim xNumber

	'処理するテーブルを選択
	select case Request("hidShoriTblflg")
	case "2"
		xShoriTbl = " WM_FDB商品情報条件設定_パターン明細 "
		xSql =			" Select max(DL表示順) "
		xSql = xSql	&	" from " & xShoriTbl
		xSql = xSql	&	" where	SESSIONID		='"	&	Session.SessionID & "'"
		xSql = xSql	&	" and	作成日時		='"	&	Request("hidCreateData") & "'"
		apstrResult = cfMkArraySearchData(xSQL,xSelectItemCnt,xSelectItemTbl,false)
		xHyouzijun = cint(xSelectItemTbl(0,0))
	case else
		xShoriTbl = " WM_FDB商品情報条件設定_項目設定 "
	end select
	
	
	xSql =			" Select	項目連番,マスタ識別CD,表示順 "
		if Request("hidShoriTblflg") ="2" then
			xSql = xSql	&	",Row_Number() over (order by 常時表示フラグ desc ,マスタ識別CD,表示順,項目連番) "
		end if
	xSql = xSql	&	" from		" & xShoriTbl
		if Request("hidShoriTblflg") ="2" then
			xSql = xSql	&	" Where		((表示フラグ		=	1	) or (常時表示フラグ = 1 and マスタ識別CD = 0))"
		else
			xSql = xSql	&	" Where		表示フラグ		=	1	"
		end if
	xSql = xSql	&	" and		選択フラグ		= 0 "
	xSql = xSql	&	" and		SESSIONID		= '"	&	Session.SessionID & "'"
	xSql = xSql	&	" and		作成日時		= '"	&	Request("hidCreateData") & "'"
	if Request("hidShoriTblflg") ="0" then
		xSql = xSql	&	" and		照会フラグ		= 0 "
	end if
	apstrResult = cfMkArraySearchData(xSQL,xHyouziItemCnt,xHyouziItemTbl,false)
	'■変数初期化■
	xSql=""
	'☆★Update文を複数作成★☆
	for xIdx = 0 to xHyouziItemCnt-1
		xSql = xSql	&	" Update	" & xShoriTbl
		xSql = xSql	&	" Set	選択フラグ = 1 "
		if Request("hidShoriTblflg") ="2" then
			xNumber = xHyouzijun + cint(xHyouziItemTbl(3,xidx))
			'最大値を超える場合は戻す。(999として登録)
			if xNumber =1000 then
				xNumber = 999
			end if
			xSql = xSql	&	" ,DL表示順 = " & xNumber
		end if
		xSql = xSql &	" Where		SESSIONID		='"	&	Session.SessionID & "'"
		xSql = xSql	&	" and		作成日時		='"	&	Request("hidCreateData") & "'"
		xSql = xSql	&	" and		マスタ識別CD	="	&	xHyouziItemTbl(1,xidx)
		xSql = xSql	&	" and		項目連番		="	&	xHyouziItemTbl(0,xidx)
	next
	'■表示項目無し時はSQL文無しの為■
	if xSql <>"" then
		objConn.execute xSQL
	end if
	
End Sub
%>

<%
Sub asAllKaijo()
'************************************************************************
'*  関数名　　: asAllSentaku() 
'*  版数　　　: 001
'*  機能概要　: 表示されているカテゴリー全てに表示フラグをたてる
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/4 Rev 9.11.4 新規作成 by Seike
'************************************************************************
	
	'処理するテーブルを選択
	select case Request("hidShoriTblflg")
	case "2"
		xShoriTbl = " WM_FDB商品情報条件設定_パターン明細 "
	case else
		xShoriTbl = " WM_FDB商品情報条件設定_項目設定 "
	end select

	'☆★Update文作成★☆
	xSql =			" Update	" & xShoriTbl
	xSql = xSql	&	" Set	選択フラグ = 0 "
	if Request("hidShoriTblflg") = "2" then
		xSql = xSql	&	",DL表示順 = 0 "
	end if
	xSql = xSql &	" Where		SESSIONID		='"	&	Session.SessionID & "'"
	xSql = xSql	&	" and		作成日時		='"	&	Request("hidCreateData") & "'"
	if xSql <>"" then
		objConn.execute xSQL
	end if
	
End Sub
%>