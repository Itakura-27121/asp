<%@ Language=VBScript %>
<!-- Rev 22.1.17 default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        : FDB専用メニュー画面
'*  更新履歴    : 2008/11/04 Ver 001 新規作成  by 土井 
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
    'メイン
    call asMain
    
Sub asMain()
'************************************************************************
'*  関数名      : asMain
'*  機能概要    : 主処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : 2008/11/04 Ver 001 新規作成  by 土井 
'*              : Rev 17.11.27 No.17_034 PHPログオン対応・独自実装を共通処理に戻す by 吉村
'************************************************************************
    
    'セッションチェック
    If Not cfSessionSet() Then
        Exit Sub
    End If
    If Not cfSessionChk() Then
        Exit Sub
    End If
    
    '専用セッション値設定
    SESSION("BrcCD") = 0
    Session("LogonName") = Session("UserName")
    Session("CompName") = Session("ComName")
    
	'企業・業者区分(企業:3,業者2)
	if Request("hidType")<>"" then
		Session("hidType")=Request("hidType")
	end if
	'ワーク用利用者区分設定
	if Request("hidMenuType")="" then
		Session("WK_ComType") = Session("ComType")
	else
		Session("WK_ComType") = Request("hidMenuType")
	end if

	if Request("hidKigyoType") <> "" then
		Session("KigyoType") = Request("hidKigyoType")
		Session("WK_ComCD") = Request("hidComCd")
		Session("WK_ComName") = Request("hidComName")
		Session("WK_BrcCD") = 0
		Session("WK_BrcName") = ""
	end if
	
	'ワーク用コード/名称設定
	if Session("KigyoType") = "" then
		Session("WK_ComCD") = Session("ComCD")
		Session("WK_ComName") = Session("CompName")
		Session("WK_BrcCD") = 0
		Session("WK_BrcName") = ""
	end if
    
    '表示
    Call asCreateHtml
    
End Sub

Sub asCreateHtml()
'************************************************************************
'*  関数名      : asCreateHtml
'*  機能概要    : HTML作成処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.11.27 No.17_034 PHPログオン対応・新規作成 by 吉村
'************************************************************************
    Dim xblnExistsMenu
    Dim xstrMenuId
    Dim xstrMenuNm
    
    xblnExistsMenu = afGetMenuTitle(xstrMenuId, xstrMenuNm)
%>
<html>
<head>
    <META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
    <META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
    <title>メニュー</title>
</head>
    <frameset rows="90px,*,50px" frameborder="no" border="0" framespacing="1" cols="*">
        <!--ヘッダファイル指定-->
        <frame name="fraTop" scrolling="no" src="head.asp" marginheight="5px" marginwidth="0px">
        <frameset cols="*,170px,780px,*" frameborder="no" border="0" framespacing="1">
            <frame name="null" src="null.asp">
            <frame name="contents" src="contents.asp" target="main" marginheight="0px" marginwidth="5px" scrolling=auto noresize>
            <% if xblnExistsMenu then %>
            <frame name="main" src="menu.asp?hidMenuId=<%=xstrMenuId%>&hidMenuNm=<%=xstrMenuNm%>" marginheight="0px" marginwidth="5px" scrolling=auto>
            <% else %>
            <frame name="main" src="null.asp" marginheight="0px" marginwidth="5px" scrolling=auto>
            <% end if %>
            <frame name="null" src="null.asp">
        </frameset> 
        <!--フッタファイル指定-->
        <frame name="fraBottom" scrolling="no" src="bottom.asp" marginheight="0px" marginwidth="0px">
    </frameset>
    <!--フレームが使用できないブラウザでの処理-->
    <noframes>
    <body>
    <p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
    </body>
    </noframes>
    <script language="JavaScript">
    <!--
    //ブラウザの戻るボタンを無効化
    history.forward();
    //-->
    </script>
</html>
<%
End Sub

function afGetMenuTitle(ByRef rstrMenuId, ByRef rstrMenuNm)
'************************************************************************
'*  関数名      : afGetMenuTitle
'*  機能概要    : ﾒﾆｭｰ定義ﾃﾞｰﾀの取得
'*  引数        : ByRef rstrMenuId : ﾒﾆｭｰ番号(OUT)
'*              : ByRef rstrMenuNm : ﾒﾆｭｰ名(OUT)
'*  戻り値      : True:データあり、False:データ無しまたはエラー
'*  備考        : 
'*  更新履歴    : 2008/11/04 Ver 001 新規作成  by 土井 
'*              : Rev 17.11.27 No.17_034 PHPログオン対応・入出力修正 by 吉村
'************************************************************************
Dim xSql
Dim xResult
Dim xTemp
Dim xTempAry()

    afGetMenuTitle = false
    
    xSql = "SELECT M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号, "
    xSql = xSql & " M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名, "
    xSql = xSql & " IsNull(M_ﾒﾆｭｰ表示順.表示順,99999) as Col_Order "
    xSql = xSql & " FROM M_ﾒﾆｭｰ管理 "
    xSql = xSql & " LEFT JOIN M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ "
    xSql = xSql & " ON M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 = M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 "
    xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰ表示順 "
    xSql = xSql & " ON M_ﾒﾆｭｰ管理.企業CD = M_ﾒﾆｭｰ表示順.企業CD "
    xSql = xSql & " AND  M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ表示順.ﾒﾆｭｰ番号 "
    xSql = xSql & " WHERE M_ﾒﾆｭｰ管理.企業CD = " & Session("ComCd") 
    xSql = xSql & " AND M_ﾒﾆｭｰ管理.ﾕｰｻﾞID = '" & Session("LogonID") & "'"
    xSql = xSql & " AND M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.FDBﾒﾆｭｰﾌﾗｸﾞ = 1"
    xSql = xSql & " ORDER BY Col_Order, "
    xSql = xSql & " M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順, "
    xSql = xSql & " M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 "
    
    xResult = cfMkArraySearchData(xSql,xTemp,xTempAry,true)
    select case xResult
    case SQL_NG       '異常終了
        'call asDisplayMsg(99)
        'call csOutputLogTxt(err.number, "afGetMenuTitle(contents_p.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
        exit function
    case SQL_DATA_NONE 'データ無し
        'call asDisplayMsg(0)
        exit function
    case SQL_SUCCESS  '成功
        rstrMenuId = cstr(xTempAry(0,0))
        rstrMenuNm = xTempAry(1,0)
        afGetMenuTitle = True
    end select
    
end function
%>
