<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 12.2.16 category.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../top/common.asp"-->
<!--#INCLUDE FILE="../top/category_include.asp"-->
<%
'************************************************************************
'*  ファイル名  : category.asp
'*  機能概要    : トップ画面（左下）
'*  備考        : 『portal/default.aspのフレーム左下』に割り当てられているasp
'*              : 処理の実態はcategory_include.aspのasCategory_Main内
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'*              : Rev 10.3.24  スーパーバイザー機能対応 by 鈴木
'*              : Rev 11.1.26  iPad/iPhone対応 by 神田
'*              : Rev 11.8.9   Android端末対応(Includeするﾌｧｲﾙをcommon_t以下に変更) by 神田
'*              : Rev 12.2.16  フレーム無しTOP画面に対応(大部分をcategory_include.aspに移行) by 鈴木
'*              : Rev 16.9.6   No.16_028 スマホ一発発注　他 ファイル説明の整理(※リリース不要) by 吉村
'************************************************************************
    
    apstrCategory_FrameFlag = "1"
    
    'DB接続
    If Not cfConnectDatabase() Then
        Call asTopErrorHTML(99)
        Response.End()
    End If
    
    If trim(request("hidUserLogoff"))="1" Then
        'ﾕｰｻﾞﾛｸﾞｵﾌ
        Call asCategory_UserLogoff
    Else
        'その他
        Call asCategory_Main
    End If
    
    'DB接続解除
    Call cfCloseDatabase
    
%>
