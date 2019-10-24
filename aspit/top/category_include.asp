<!-- category_include.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : category_include.asp
'*  機能概要    : ASPITからのお知らせ、掲示板、ログオフなどのグローバルメニューを表示するasp
'*  備考        : フレームありの場合、『トップ画面のフレーム左下』に表示
'*              : Rev 16.9.6現在の表示ボタンについて
'*              : ・ご利用ガイド
'*              : ・ASPITからのお知らせ
'*              : ・掲示板
'*              : ・社内情報交換
'*              : ・会員様個人情報（パスワード変更画面）
'*              : ・ログオン履歴
'*              : ・マイメニュー設定
'*              : ・ダウンロード
'*              : ・ＦＡＱ
'*              : ・簡単ログオン
'*              : ・実践衛生管理の基礎知識
'*              : ・ユーザログオン
'*              : ・ユーザログオフ
'*              : ・ログオフ
'*              : ・お問い合わせ
'*  更新履歴    : Rev 12.2.16  新規作成(category.aspから移植) by 鈴木
'*              : Rev 13.3.26  ご利用ガイドを追加 by 田坂
'*              : Rev 13.7.30  ボタンを追加 by 森川
'*              : Rev 15.11.18 「お問い合わせ」のURLを変更 by 森川
'*              : Rev 16.9.6   No.16_028 スマホ一発発注　他 簡単ログオン対応 by 吉村
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'*              : Rev 18.2.28  「他のお問合せ方法はコチラ」ボタンの遷移先を変更（help-2184）by 末永
'*              : Rev 18.10.1  「掲示板」「社内情報交換」ボタンを非表示に変更 by ISP河野
'************************************************************************
CONST P_CON_CATEGORY_TitleColor="#F97C00"

Dim apstrCategory_FaqUserUseFlg
    apstrCategory_FaqUserUseFlg = "1"   '⇒"1"以外:FAQを管理者にのみOPEN　"1"：一般ﾕｰｻﾞにもOPEN-------≫FAQﾃﾞｰﾀ整備後、"1"にしてください

Dim apstrCategory_ReturnUrl             ' ""：個別ﾒﾆｭｰ無し　""以外：個別ﾒﾆｭｰ有り（ﾛｸﾞｲﾝ画面のURL）

Dim apstrCategory_FrameFlag             'フレームありフラグ
    apstrCategory_FrameFlag = ""


Sub asCategory_Main
'************************************************************************
'*  関数名      : Sub asCategory_Main()
'*  機能概要    : メイン
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'************************************************************************
    
    '個別ﾒﾆｭｰ使用判定
    If afCheckKobetsuMenu(apstrCategory_ReturnUrl) = False Then
        Exit Sub
    End If
    
    '掲示板ボタン表示判定
    If afCheckUsingBBS() = False Then
        Call asTopErrorHTML(99)
        Exit Sub
    End If
    
    'ログオン履歴ボタン表示判定
    If afCheckUsingLogonHistory() = False Then
        Call asTopErrorHTML(99)
        Exit Sub
    End If
    
    'マイメニューボタン表示判定
    If apstrCategory_ReturnUrl = "" Then '個別ﾒﾆｭｰでないときのみ
        If afCheckUsingMyMenu() = False Then
            Call asTopErrorHTML(99)
            Exit Sub
        End If
    End If
    
    '社内情報交換ボタン表示判定
    If (Trim(CStr(SESSION("ComType"))) <> CON_MAKERKBN) And (Trim(CStr(SESSION("ComType"))) <> CON_SV) Then
        apUsingIntra = True
    Else
        apUsingIntra = False
    End If
    
    'HTML作成
    Call asCategory_EditHtml
    
End Sub


Sub asCategory_EditHtml()
'************************************************************************
'*  関数名      : Sub asCategory_EditHtml()
'*  機能概要    : 画面表示
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'*              : Rev 13.3.26  ご利用ガイドを追加 by 田坂
'*              : Rev 13.7.30  ボタンを追加 by 森川
'*              : Rev 15.11.18 「お問い合わせ」のURLを変更 by 森川
'*              : Rev 16.9.6   No.16_028 スマホ一発発注　他 簡単ログオン対応 by 吉村
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'*              : Rev 18.2.28  「他のお問合せ方法はコチラ」ボタンの遷移先を変更（help-2184）by 末永
'************************************************************************
    Dim xToday
    Dim xStartDateYobi
    Dim xLastDay
    Dim xIdx
    Dim xDate
    Dim xIdxW
    Dim xSql
    Dim xHoliday()
    Dim xHolidayCnt
    Dim xHelpDesk
    
On Error Resume Next
    
    xToday = now
    
    '当月の祝祭日情報取得
    xSql = "select 年月日 from M_祝祭日 "
    xSql = xSql & "where 年月日 like '" & datepart("yyyy",xToday) & "/" & right("0" & datepart("m",xToday),2) & "/%'"
    'SQL実行
    select case  cfMkArraySearchData(xSql,xHolidayCnt,xHoliday,False)
    case SQL_DATA_NONE 'データ無し
    case SQL_NG        '異常終了
        call csOutputLogTxt(err.number, "asCategory_EditHtml(category.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
        call asTopErrorHTML(99)
        exit sub
    end select
    
    xSql = "select 問合せ番号 from M_ﾍﾙﾌﾟﾃﾞｽｸ情報"
    'SQL実行
    select case  cfGetSearchData(xSql,xHelpDesk,False)
    case SQL_DATA_NONE 'データ無し
        call asTopErrorHTML(1)
    case SQL_NG        '異常終了
        call csOutputLogTxt(err.number, "asCategory_EditHtml(category.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
        call asTopErrorHTML(99)
        exit sub
    end select
    
    'Rev 18.10.1  「掲示板」「社内情報交換」ボタンを非表示に変更 Add ++
    apUsingBBS = False
    apUsingIntra = False
    'Rev 18.10.1  「掲示板」「社内情報交換」ボタンを非表示に変更 Add --
    
If apstrCategory_FrameFlag = "1" Then
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%  If Not cfEqDeviceType(G_CON_DEVICE_PC) Then 'ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末 %>
<meta name="format-detection" content="telephone=no" />
<link rel="StyleSheet" type="text/css" href="../portal/common/ss_portal_tablet.css">
<%  Else 'PC端末 %>
<link rel="StyleSheet" type="text/css" href="<%=PORTAL_STYLESHEET%>">
<style type="text/css">
<!-- 
td {font-size:8pt;}
-->
</style>
<%  End If %>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<%
    Call asCategory_Javascript()
%>
</head>
<body class="clsTopCategory" leftmargin="0px" style="overflow-x:hidden;">
<%
End If
%>

<table height="95%" width="100%" align="center" valign="top" border="0">
<tr align="center" valign="top">
    <td>
        <% If CStr(SESSION("ComType")) = CON_SIIRE Then %>
        <img src="../top/images/btnGoriyouGuide_off.jpg"
         id="imgGoriyouGuide" alt="ご利用ガイドを表示します" title="ご利用ガイドを表示します" style="cursor: pointer" width="150" height="35"
         onMouseOver="asjCategoryMouseEventJPG(imgGoriyouGuide,'btnGoriyouGuide_on');window.status='ご利用ガイドを表示します'"
         onMouseOut="asjCategoryMouseEventJPG(imgGoriyouGuide,'btnGoriyouGuide_off');window.status=''"
         onclick="asjOpenGoriyouGuide();"
        >
        <br>
        <% End If %>
        <img src="../top/images/btnOshirase.gif"
         id="imgOshirase" alt="ASPITからのお知らせ一覧画面を表示します" title="ASPITからのお知らせ一覧画面を表示します" style="cursor: pointer" width="150" height="35"
         onMouseOver="asjCategoryMouseEvent(imgOshirase,'btnOshiraseOn');window.status='ASPITからのお知らせ一覧画面を表示します'"
         onMouseOut="asjCategoryMouseEvent(imgOshirase,'btnOshirase');window.status=''"
         onclick="asjCategoryClickButton('../INF/default.asp')"
        >
        <br>
        <% If apUsingBBS = True Then %>
        <img src="../top/images/btnBbs.gif"
         id="imgBbs" alt="掲示板一覧画面を表示します" title="掲示板一覧画面を表示します" style="cursor: pointer" width="150" height="35"
         onMouseOver="asjCategoryMouseEvent(imgBbs,'btnBbsOn');window.status='掲示板一覧画面を表示します'"
         onMouseOut="asjCategoryMouseEvent(imgBbs,'btnBbs');window.status=''"
         onclick="asjCategoryClickButton('../bbs/default.asp')"
        >
        <br>
        <% End If %>
        <% If apUsingIntra = True Then %>
        <img src="../top/images/btnIntra.gif"
         id="imgIntra" alt="社内情報交換一覧画面を表示します" title="社内情報交換一覧画面を表示します" style="cursor: pointer" width="150" height="35"
         onMouseOver="asjCategoryMouseEvent(imgIntra,'btnIntraOn');window.status='社内情報交換一覧画面を表示します'"
         onMouseOut="asjCategoryMouseEvent(imgIntra,'btnIntra');window.status=''"
         onclick="asjCategoryClickButton('../BBS/default_intra.asp')"
        >
        <br>
        <% End If %>
        <% If trim(SESSION("ComType"))="1" Then %>
        <img src="../top/images/btnUserData.gif"
         id="imgUserData" alt="会員情報一覧画面を表示します" title="会員情報一覧画面を表示します" style="cursor: pointer" width="150" height="35"
         onMouseOver="asjCategoryMouseEvent(imgUserData,'btnUserDataOn');window.status='会員情報一覧画面を表示します'"
         onMouseOut="asjCategoryMouseEvent(imgUserData,'btnUserData');window.status=''"
         onclick="asjCategoryClickButton('../MNT/default.asp')"
        >
        <% Else %>
        <img src="../top/images/btnUserData.gif"
         id="imgUserData" alt="パスワード変更画面を表示します" title="パスワード変更画面を表示します" style="cursor: pointer" width="150" height="35"
         onMouseOver="asjCategoryMouseEvent(imgUserData,'btnUserDataOn');window.status='パスワード変更画面を表示します'"
         onMouseOut="asjCategoryMouseEvent(imgUserData,'btnUserData');window.status=''"
         onclick="asjCategoryClickButton('../MNT/passkoushin.asp')"
        >
        <% End If %>
        <br>
        <% If apUsingLogonHistory = True Then %>
        <img src="../top/images/btnLogon.gif"
         id="imgLogon" alt="ログオン履歴一覧画面を表示します" title="ログオン履歴一覧画面を表示します" style="cursor: pointer" width="150" height="35"
         onMouseOver="asjCategoryMouseEvent(imgLogon,'btnLogonOn');window.status='ログオン履歴一覧画面を表示します'"
         onMouseOut="asjCategoryMouseEvent(imgLogon,'btnLogon');window.status=''"
         onclick="asjCategoryClickButton('../loginH/default.asp')"
        >
        <br>
        <% End If %>
        <% If apUsingMyMenu = True Then %>
        <img src="../top/images/btnMyMenu.gif"
         id="imgMyMenu" alt="マイメニュー設定画面を表示します" title="マイメニュー設定画面を表示します" style="cursor: pointer" width="150" height="35"
         onMouseOver="asjCategoryMouseEvent(imgMyMenu,'btnMyMenuOn');window.status='マイメニュー設定画面を表示します'"
         onMouseOut="asjCategoryMouseEvent(imgMyMenu,'btnMyMenu');window.status=''"
         onclick="asjCategoryClickButton('../MyMenu/default.asp')"
        >
        <br>
        <% End If %>
        <% If cfEqDeviceType(G_CON_DEVICE_PC) Then 'PC端末のみ %>
        <img src="../top/images/btnDl.gif"
         id="imgDl" alt="ダウンロード一覧画面を表示します" title="ダウンロード一覧画面を表示します" style="cursor: pointer" width="150" height="35"
         onMouseOver="asjCategoryMouseEvent(imgDl,'btnDlOn');window.status='ダウンロード一覧画面を表示します'"
         onMouseOut="asjCategoryMouseEvent(imgDl,'btnDl');window.status=''"
         onclick="asjCategoryClickButton('../PDL/default.asp')"
        >
        <br>
        <% End If %>
        <% If trim(SESSION("ComType"))="1" Or apstrCategory_FaqUserUseFlg ="1" Then '管理者か一般ﾕｰｻﾞ使用ﾌﾗｸﾞがONのとき表示 %>
        <img src="../top/images/btnFaq.gif"
         id="imgFaq" alt="よくある質問画面を表示します" title="よくある質問画面を表示します" style="cursor: pointer" width="150" height="35"
         onMouseOver="asjCategoryMouseEvent(imgFaq,'btnFaqOn');window.status='よくある質問画面を表示します'"
         onMouseOut="asjCategoryMouseEvent(imgFaq,'btnFaq');window.status=''"
         onclick="asjCategoryClickButton('../FAQ/default.asp')"
        >
        <br>
        <% End If %>
        <% If Not(trim(SESSION("Admin_ComType")) = "1") Then 'ユーザログオン後の管理者は利用不可 %>
        <img src="../top/images/btnGotoTMFK70-off.gif"
         id="imgGotoTMFK70" alt="簡単ログオン設定" title="簡単ログオン設定" style="cursor: pointer" width="150" height="35"
         onMouseOver="asjCategoryMouseEvent(imgGotoTMFK70,'btnGotoTMFK70-on');window.status='簡単ログオン設定'"
         onMouseOut="asjCategoryMouseEvent(imgGotoTMFK70,'btnGotoTMFK70-off');window.status=''"
         onclick="asjCategoryClickButton('../food/tm/tmfk70/default.asp')"
        >
        <br>
        <% End If %>
        <% If trim(SESSION("ComType")) <> "2" And trim(SESSION("ComType")) <> "6" Then '仕入れ先とメーカー以外でログインした時に表示 %>
        <img src="../top/images/eiseikanri-off.jpg"
         id="imgEiseiKanri" alt="衛生管理情報サービス" title="衛生管理情報サービス" style="cursor: pointer" width="150" height="35"
         onMouseOver="asjCategoryMouseEventJPG(imgEiseiKanri,'eiseikanri-on');window.status='衛生管理情報サービス'"
         onMouseOut="asjCategoryMouseEventJPG(imgEiseiKanri,'eiseikanri-off');window.status=''"
         onclick="asjOpenLink('http://www.kao.co.jp/pro/aspit/index.html','衛生管理情報サービス','no','no','no','no','yes','yes');"
        >
        <br>
        <% End If %>
    </td>
</tr>
<tr height="50px" align="center" valign="top">
    <td>
        <% If trim(SESSION("ComType"))="1" Then %>
        <img src="../top/images/btnUserLogon.gif"
         id="imgUserLogon" alt="ユーザログオン画面を表示します" title="ユーザログオン画面を表示します" style="cursor: pointer" width="150" height="35"
         onMouseOver="asjCategoryMouseEvent(imgUserLogon,'btnUserLogonOn');window.status='ユーザログオン画面を表示します'"
         onMouseOut="asjCategoryMouseEvent(imgUserLogon,'btnUserLogon');window.status=''"
         onclick="asjCategoryClickButton('../portal/userlogin.asp')"
        >
        <br>
        <% End If %>
        <% If trim(SESSION("Admin_ComType"))="1" Then %>  
        <img src="../top/images/btnUserLogoff.gif"
         id="imgUserLogoff" alt="管理者用の画面へ戻ります" title="管理者用の画面へ戻ります" style="cursor: pointer" width="150" height="35"
         onMouseOver="asjCategoryMouseEvent(imgUserLogoff,'btnUserLogoffOn');window.status='管理者用の画面へ戻ります'"
         onMouseOut="asjCategoryMouseEvent(imgUserLogoff,'btnUserLogoff');window.status=''"
         onclick="asjCategoryClickButton('../top/category.asp')"
        >
        <br>
        <% End If %>
        <img src="../top/images/btnLogoff.gif"
         id="imgLogoff" alt="ログオフします" title="ログオフします" style="cursor: pointer" width="150" height="35"
         onMouseOver="asjCategoryMouseEvent(imgLogoff,'btnLogoffOn');window.status='ログオフします'"
         onMouseOut="asjCategoryMouseEvent(imgLogoff,'btnLogoff');window.status=''"
         onclick="document.frmLogoff.submit();"
        >
    </td>
</tr>
<tr height="100px" valign="bottom">
    <td>
        <%'カレンダー%>
        <table bgcolor="white" border="1" bordercolor="blue" bordercolordark="blue" align="center" style="border-collapse:collapse;" width="130px">
        <tr bgcolor="blue" align="center">
            <td><font color="white"><%=datepart("m",now)%>月</font></td>
        </tr>
        <tr>
            <td>
                <table bgcolor="white" class="clsTopCalender">
                <tr bgcolor="white" align="center">
                    <td width="20px"><font color="red">日</font></td>
                    <td width="20px">月</td>
                    <td width="20px">火</td>
                    <td width="20px">水</td>
                    <td width="20px">木</td>
                    <td width="20px">金</td>
                    <td width="20px"><font color="blue">土</font></td>  
                </tr>
<%
    '当月開始日の曜日取得
    xStartDateYobi = Weekday(datepart("yyyy",xToday) & "/" & datepart("m",xToday) & "/1")
    '当月終了日取得
    If CInt(datepart("m",xToday)) <> 12 Then
        xLastDay = datepart("d",dateadd("d",-1,datepart("yyyy",xToday) & "/" & (datepart("m",xToday) + 1) & "/1"))
    Else
        xLastDay = datepart("d",dateadd("d",-1,(datepart("yyyy",xToday) + 1) & "/1/1"))
    End If
    
    
    xIdxW=0
    xDate=1
    Response.Write "<tr align='center'>"
    For xIdx = 1 To 42
        If xIdx < xStartDateYobi or xDate>xLastDay Then
            Response.Write "<td></td>"
        Else
            If xDate=datepart("d",xToday) Then  '今日
                Response.Write "<td bgcolor='" & P_CON_CATEGORY_TitleColor & "'><font color='white'>" & xDate & "</font></td>"
            Else
                If afCategory_IsHoliday(xDate,xHoliday,xHolidayCnt) = True Then '祝祭日
                    Response.Write "<td><font color='red'>" & xDate & "</font></td>"
                Else
                    Select Case (xIdx Mod 7)
                    Case 0       '土曜
                        Response.Write "<td><font color='blue'>" & xDate & "</font></td>"
                    Case 1       '日曜
                        Response.Write "<td><font color='red'>" & xDate & "</font></td>"
                    Case Else    'その他平日        
                        Response.Write "<td>" & xDate & "</td>"
                    End Select
                End If
            End If
            
            xDate = xDate + 1
        End If
        If (xIdx Mod 7) = 0 Then
            If xDate <= xLastDay Then
                Response.Write "</tr>" & vbcrlf & "<tr align='center'>"
            Else
                Response.Write "</tr>"
                Exit For
            End If
        End If
    Next
%>
                </table>
            </td>
        </tr>
        </table>
    </td>
</tr>
<tr height="45px" align="center" valign="bottom">
    <td>
        <p>ASPITヘルプデスク<br>
        お問い合わせ番号<br>
        <font color="blue" style="FONT-SIZE: 14pt;"><b><%=xHelpDesk%></b></font>
        <img src="../top/images/toiawase.jpg"
         id="imgToiawase" alt="お問い合わせ" title="お問い合わせ" style="cursor: pointer" width="161" height="51"
         onMouseOver=";window.status='お問い合わせ'"
         onMouseOut="window.status=''"
         onclick="asjOpenLink('https://aspit.jp/contact/','お問い合わせサービス','no','no','no','no','yes','yes');"
        >
        <br>
        </p>
    </td>
</tr>
</table>

<%'画面遷移用フォーム%>
<form method="post" action name="frmCategoryMenu" target="_top">
    <input type="hidden" name="hidUserLogoff" id="hidUserLogoff" value="1">
</form>
<form method="get" action="<%= LOAD_MAPPATH_2 %>/api/auth/logoff" name="frmLogoff" target="_top">
<%
If trim(SESSION("Admin_ComType")) = "1" Then
    '管理者のﾕｰｻﾞｰﾛｸﾞｲﾝ時は通常ﾛｸﾞｲﾝ画面へ戻す
    apstrCategory_ReturnUrl =""
End If
%>
    <input type="hidden" name="strPath" value="<%=apstrCategory_ReturnUrl%>">
</form>
<form method="post" action="news.asp" name="frmNews" target="fraNews">
</form>
    
<%If apstrCategory_FrameFlag = "1" Then%>
</body>
</html>
<%End If%>
<%
End Sub


Function afCategory_IsHoliday(vDate,vHoliday(),vHolidayCnt)
'************************************************************************
'*  関数名      : Function afCategory_IsHoliday()
'*  機能概要    : 祝祭日かどうか判定
'*  引数        : ByVal vDate       : 判定対象日付(IN)
'*              : ByVal vHoliday()  : 祝祭日データ(IN)
'*              : ByVal vHolidayCnt : 祝祭日件数(IN)
'*  戻り値      : True:祝祭日である、False:祝祭日でない
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'************************************************************************
Dim xIdx
    
    afCategory_IsHoliday = False
    
    if vHolidayCnt > 0 Then
        for xIdx = 0 to ubound(vHoliday,2)
            if cint(vDate) = cint(right(vHoliday(0,xIdx),2)) Then
                afCategory_IsHoliday = True  '祝祭日データとマッチ
                exit function
            End If
        next 
    End If

End Function


Sub asCategory_UserLogoff
'************************************************************************
'*  関数名      : Sub asCategory_UserLogoff()
'*  機能概要    : ﾕｰｻﾞﾛｸﾞｲﾝ状態から管理者ﾛｸﾞｲﾝ状態へ戻す
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'************************************************************************
    Session("ComCD")    = Session("Admin_ComCD")
    Session("LogonID")  = Session("Admin_LogonID") 
    Session("BrcCD")    = Session("Admin_BrcCD") 
    Session("ComName")  = Session("Admin_ComName") 
    Session("BrcName")  = Session("Admin_BrcName") 
    Session("ComType")  = Session("Admin_ComType") 
    Session("DB_TYPE")  = Session("Admin_DB_TYPE") 
    Session("MenuType") = Session("Admin_MenuType") 
    Session("UserName") = Session("Admin_UserName") 
    
    'ワーク系のセッション値も値を再設定する（「Rev 17.11.27 No.17_034 PHPログオン対応」で処理変更）
    SESSION("WK_ComType") = Session("Admin_ComType")
    SESSION("WK_ComCD")   = Session("Admin_ComCD")
    SESSION("WK_ComName") = Session("Admin_ComName")
    SESSION("WK_BrcCD")   = Session("Admin_BrcCD")
    SESSION("WK_BrcName") = Session("Admin_BrcName")
    
    Session("Admin_ComCD")    = ""
    Session("Admin_LogonID")  = ""
    Session("Admin_BrcCD")    = ""
    Session("Admin_ComName")  = ""
    Session("Admin_BrcName")  = ""
    Session("Admin_ComType")  = ""
    Session("Admin_DB_TYPE")  = ""
    Session("Admin_MenuType") = ""
    Session("Admin_UserName") = ""
    
    'ログオン情報テーブルのセッション値を更新
    If Not cfUpdateSessionValues(objConn) Then
        Response.Redirect (LOAD_MAPPATH & "/food/common/errorselect.asp?errorCd=0")
    End If
    
    Response.Redirect "../portal/default.asp"
    
End Sub


Sub asCategory_Javascript()
'************************************************************************
'*  関数名      : Sub asCategory_Javascript()
'*  機能概要    : JavascriptのHtmlを出力する
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 12.2.16  新規作成 by 鈴木
'*              : Rev 13.3.26  asjCategoryMouseEventJPGを追加 by 田坂
'*              : Rev 13.3.28  asjOpenGoriyouGuideを追加 by 田坂
'*              : Rev 13.7.30  asjOpenLinkを追加 by 森川
'************************************************************************
%>
<script type="text/javascript">
<!--

//コマンドボタン動作処理
function asjCategoryMouseEvent(vImg,vNm){
    vImg.src="../top/images/" + vNm + ".gif"
}
function asjCategoryMouseEventJPG(vImg, vNm) {
    vImg.src = "../top/images/" + vNm + ".jpg"
}

//ボタン押下時
function asjCategoryClickButton(vAction){
    document.frmCategoryMenu.action=vAction;
    document.frmCategoryMenu.submit();
}

//ご利用ガイドウィンドウを画面中央で開く
function asjOpenGoriyouGuide() {

   // サブウインドウの設定
   var subw = 710;   // サブウインドウの横幅
   var subh = 400;   // サブウインドウの高さ
   var subp = '../top/GoriyouGuide/default.asp';   // 表示するページ(URL)
   var subn = 'ご利用ガイド';   // サブウインドウの名称

   // 表示座標の計算
   var subx = ( screen.availWidth  - subw ) / 2;   // X座標
   var suby = ( screen.availHeight - subh ) / 2;   // Y座標

   // サブウインドウのオプション文字列を作る
   var SubWinOpt = "width=" + subw + ",height=" + subh + ",top=" + suby + ",left=" + subx;

   // サブウインドウを表示
   window.open(subp, subn, SubWinOpt);
}

//リンクをポップアップで開く
function asjOpenLink(strUrl,strNm,strMenu,strTol,strLoc,strStat,strRsize,strScrl) {

   // サブウインドウの設定
   var subw = 1065;   // サブウインドウの横幅
   var subh = 600;   // サブウインドウの高さ
   var subp = strUrl;   // 表示するページ(URL)
   var subn = strNm;   // サブウインドウの名称
   var subm = strMenu;   // サブウインドウのメニューバーの有無【yes:有、no:無】
   var subt = strTol;   // サブウインドウのツールバーの有無【yes:有、no:無】
   var subl = strLoc;   // サブウインドウのアドレスバーの有無【yes:有、no:無】
   var subst = strStat;   // サブウインドウのステータスバーの有無【yes:有、no:無】
   var subrs = strRsize;   // サブウインドウのリサイズの可否【yes:可、no:不可】
   var subsc = strScrl;   // サブウインドウのスクロールバーの有無【yes:有、no:無】

   // 表示座標の計算
   var subx = ( screen.availWidth  - subw ) / 2;   // X座標
   var suby = ( screen.availHeight - subh ) / 2;   // Y座標

   // サブウインドウのオプション文字列を作る
   var SubWinOpt = "width=" + subw + ",height=" + subh + ",top=" + suby + ",left=" + subx
       SubWinOpt = SubWinOpt + ",menubar =" + subm
       SubWinOpt = SubWinOpt + ",toolbar =" + subt
       SubWinOpt = SubWinOpt + ",location =" + subl
       SubWinOpt = SubWinOpt + ",status =" + subst
       SubWinOpt = SubWinOpt + ",resizable =" + subrs
       SubWinOpt = SubWinOpt + ",scrollbars =" + subsc;

   // サブウインドウを表示
   window.open(subp, subn, SubWinOpt);
}

//-->
</script>
<%
End Sub
%>
