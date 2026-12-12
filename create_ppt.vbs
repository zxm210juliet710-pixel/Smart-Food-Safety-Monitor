' ============================================================
' 卫生食物管理器 PPT 生成脚本 (VBScript)
' ============================================================

Dim pptPath
pptPath = Replace(WScript.ScriptFullName, WScript.ScriptName, "") & "卫生食物管理器.pptx"

Dim pptApp, presentation, slide
Set pptApp = CreateObject("PowerPoint.Application")
pptApp.Visible = True
Set presentation = pptApp.Presentations.Add()

' 幻灯片尺寸 16:9
presentation.PageSetup.SlideWidth = 960
presentation.PageSetup.SlideHeight = 540

' 颜色常量
Dim DarkGreen, ForestGreen, LightGreen, PaleGreen, Cream, DarkText, White, Orange, Red
DarkGreen = &H2D5F2C
ForestGreen = &H3D8B37
LightGreen = &H62BC97
PaleGreen = &H00F5E8
Cream = &H00F5F5
DarkText = &H1B3A1B
White = &HFFFFFF
Orange = &H227EE6
Red = &H2B39C0

Sub AddText(slide, text, x, y, w, h, fontSize, bold, color)
    Dim tb
    Set tb = slide.Shapes.AddTextbox(1, x, y, w, h)
    tb.TextFrame.TextRange.Text = text
    tb.TextFrame.TextRange.Font.Size = fontSize
    If bold Then tb.TextFrame.TextRange.Font.Bold = True
    tb.TextFrame.TextRange.Font.Color.RGB = color
    tb.TextFrame.WordWrap = True
End Sub

Sub AddShapeBox(slide, x, y, w, h, fillColor, borderColor)
    Dim sh
    Set sh = slide.Shapes.AddShape(1, x, y, w, h)
    sh.Fill.ForeColor.RGB = fillColor
    sh.Line.ForeColor.RGB = borderColor
    sh.Line.Weight = 1
End Sub

' ============================================================
' Slide 1: 封面
' ============================================================
WScript.Echo "Creating Slide 1: Cover..."
Set slide = presentation.Slides.Add(1, 1)
slide.Background.Fill.ForeColor.RGB = DarkGreen
slide.Shapes.Title.TextFrame.TextRange.Text = "卫生食物管理器"
slide.Shapes.Title.TextFrame.TextRange.Font.Size = 44
slide.Shapes.Title.TextFrame.TextRange.Font.Bold = True
slide.Shapes.Title.TextFrame.TextRange.Font.Color.RGB = White
slide.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = "FOOD HYGIENE MANAGER"
slide.Shapes.Placeholders.Item(2).TextFrame.TextRange.Font.Size = 20
slide.Shapes.Placeholders.Item(2).TextFrame.TextRange.Font.Color.RGB = LightGreen

AddText slide, "基于 SDG 11 的学校食堂食品安全智能监管系统", 60, 410, 840, 40, 16, False, PaleGreen
AddText slide, "设计者：李嘉琦  |  适用场景：学校食堂厨房", 60, 470, 840, 30, 12, False, LightGreen

' ============================================================
' Slide 2: 目录
' ============================================================
WScript.Echo "Creating Slide 2: Contents..."
Set slide = presentation.Slides.Add(2, 2)
slide.Background.Fill.ForeColor.RGB = White
slide.Shapes.Title.TextFrame.TextRange.Text = "目录 CONTENTS"
slide.Shapes.Title.TextFrame.TextRange.Font.Size = 32
slide.Shapes.Title.TextFrame.TextRange.Font.Bold = True
slide.Shapes.Title.TextFrame.TextRange.Font.Color.RGB = DarkGreen

Dim contents
contents = Array( _
    Array("01", "项目背景", "为什么要做这个系统"), _
    Array("02", "SDG 与我们", "SDG 整体框架 & SDG 11 详解"), _
    Array("03", "系统架构", "三级分级总览图"), _
    Array("04", "第一级：用户端", "学生/老师意见箱 + 摄像头"), _
    Array("05", "第二级：管理员端", "后台管理系统七大模块"), _
    Array("06", "第三级：硬件监测", "Arduino + 传感器 + WebUSB"), _
    Array("07", "技术亮点", "AI 识别 + 相似度比对"), _
    Array("08", "总结与展望", "未来发展方向") _
)

Dim i, y
For i = 0 To 7
    y = 100 + i * 45
    If i Mod 2 = 0 Then
        AddShapeBox slide, 60, y - 8, 880, 38, PaleGreen, PaleGreen
    End If
    AddText slide, contents(i)(0), 80, y, 50, 30, 16, True, ForestGreen
    AddText slide, contents(i)(1), 140, y, 300, 30, 16, True, DarkText
    AddText slide, contents(i)(2), 450, y, 470, 30, 13, False, &H555555
Next

' ============================================================
' Slide 3: 项目背景
' ============================================================
WScript.Echo "Creating Slide 3: Background..."
Set slide = presentation.Slides.Add(3, 2)
slide.Background.Fill.ForeColor.RGB = White
slide.Shapes.Title.TextFrame.TextRange.Text = "项目背景"
slide.Shapes.Title.TextFrame.TextRange.Font.Size = 32
slide.Shapes.Title.TextFrame.TextRange.Font.Bold = True
slide.Shapes.Title.TextFrame.TextRange.Font.Color.RGB = DarkGreen

' 问题框
AddShapeBox slide, 50, 90, 420, 400, &HDEC5FD, Red
AddText slide, "遇到的问题", 70, 110, 380, 40, 20, True, Red
AddText slide, "• 学校食堂饭里经常有异物 (头发、塑料片、虫子等)" & vbCrLf & _
              "• 学生和老师不知道向谁反映，没有便捷反馈渠道" & vbCrLf & _
              "• 管理者无法快速定位问题源头" & vbCrLf & _
              "• 担心有人吃出食品安全问题，影响师生健康", _
              70, 160, 380, 300, 14, False, &H333333

' 方案框
AddShapeBox slide, 490, 90, 420, 400, PaleGreen, ForestGreen
AddText slide, "解决方案", 510, 110, 380, 40, 20, True, ForestGreen
AddText slide, "• 搭建"卫生食物管理器"网站" & vbCrLf & _
              "  让每个人都能方便地拍照上传问题" & vbCrLf & _
              "• AI 辅助识别异物类型和位置" & vbCrLf & _
              "  自动比对历史记录发现规律" & vbCrLf & _
              "• 管理员后台实时查看所有反馈" & vbCrLf & _
              "  快速响应、定位源头、整改" & vbCrLf & _
              "• 接入 Arduino 蜂鸣器硬件" & vbCrLf & _
              "  异常情况即时警报提醒", _
              510, 160, 380, 300, 14, False, &H333333

' ============================================================
' Slide 4: SDG 与我们
' ============================================================
WScript.Echo "Creating Slide 4: SDG..."
Set slide = presentation.Slides.Add(4, 2)
slide.Background.Fill.ForeColor.RGB = White
slide.Shapes.Title.TextFrame.TextRange.Text = "SDG 与我们"
slide.Shapes.Title.TextFrame.TextRange.Font.Size = 32
slide.Shapes.Title.TextFrame.TextRange.Font.Bold = True
slide.Shapes.Title.TextFrame.TextRange.Font.Color.RGB = DarkGreen

AddText slide, "联合国可持续发展目标 (SDG) 共 17 个目标，我们的项目主要呼应 SDG 11", _
              50, 85, 860, 50, 14, False, &H555555

AddShapeBox slide, 50, 150, 860, 360, DarkGreen, DarkGreen
AddText slide, "SDG 11", 80, 170, 200, 50, 40, True, White
AddText slide, "可持续城市和社区", 290, 175, 600, 40, 24, True, LightGreen
AddText slide, "让城市和人类住区包容、安全、有韧性和可持续" & vbCrLf & vbCrLf & _
              "与我们项目的关联：" & vbCrLf & _
              "- 目标 11.1 建设安全、有韧性、可持续的食品供应环境" & vbCrLf & _
              "- 目标 11.3 提高城市安全，减少食品健康风险" & vbCrLf & _
              "- 目标 11.5 提高社区应对公共卫生危机的能力" & vbCrLf & _
              "- 目标 11.7 提供开放、可达的食品卫生监管渠道", _
              80, 235, 800, 260, 14, False, White

' ============================================================
' Slide 5: 系统架构
' ============================================================
WScript.Echo "Creating Slide 5: Architecture..."
Set slide = presentation.Slides.Add(5, 2)
slide.Background.Fill.ForeColor.RGB = White
slide.Shapes.Title.TextFrame.TextRange.Text = "系统架构 - 三级分级"
slide.Shapes.Title.TextFrame.TextRange.Font.Size = 32
slide.Shapes.Title.TextFrame.TextRange.Font.Bold = True
slide.Shapes.Title.TextFrame.TextRange.Font.Color.RGB = DarkGreen

' 第三级
AddShapeBox slide, 50, 100, 860, 120, PaleGreen, DarkGreen
AddShapeBox slide, 50, 100, 10, 120, DarkGreen, DarkGreen
AddText slide, "第三级 | 硬件监测层", 80, 110, 800, 35, 16, True, DarkGreen
AddText slide, "摄像头实时拍摄 | 警报传感器 | Arduino 蜂鸣器 | USB 硬件连接", _
              80, 150, 810, 65, 13, False, &H333333

' 第二级
AddShapeBox slide, 50, 250, 860, 120, PaleGreen, ForestGreen
AddShapeBox slide, 50, 250, 10, 120, ForestGreen, ForestGreen
AddText slide, "第二级 | 管理员后台层", 80, 260, 800, 35, 16, True, ForestGreen
AddText slide, "管理员登录/注册 | 检查器管理 | 意见箱查看 | 异常处理 | 储存空间 | 系统设置", _
              80, 300, 810, 65, 13, False, &H333333

' 第一级
AddShapeBox slide, 50, 400, 860, 120, PaleGreen, LightGreen
AddShapeBox slide, 50, 400, 10, 120, LightGreen, LightGreen
AddText slide, "第一级 | 用户反馈层", 80, 410, 800, 35, 16, True, LightGreen
AddText slide, "学生/老师拍照上传 | 食品卫生意见箱 | 摄像头检查器 | AI 自动识别异物", _
              80, 450, 810, 65, 13, False, &H333333

' 箭头
AddText slide, "数据流 -->", 400, 525, 160, 25, 12, True, DarkGreen

' ============================================================
' Slide 6: 第一级 - 用户端
' ============================================================
WScript.Echo "Creating Slide 6: User Level..."
Set slide = presentation.Slides.Add(6, 2)
slide.Background.Fill.ForeColor.RGB = White
slide.Shapes.Title.TextFrame.TextRange.Text = "第一级：用户端 (学生 / 老师)"
slide.Shapes.Title.TextFrame.TextRange.Font.Size = 32
slide.Shapes.Title.TextFrame.TextRange.Font.Bold = True
slide.Shapes.Title.TextFrame.TextRange.Font.Color.RGB = DarkGreen

' 卡片1
AddShapeBox slide, 50, 90, 410, 410, PaleGreen, ForestGreen
AddText slide, "食品卫生意见箱", 70, 110, 370, 35, 18, True, ForestGreen
AddText slide, "- 支持手机拍照 / 相册上传" & vbCrLf & _
              "- 填写问题描述和发现地点" & vbCrLf & _
              "  (二楼餐厅、取餐窗口、厨房等)" & vbCrLf & _
              "- 选择身份：学生 / 老师" & vbCrLf & _
              "- 支持匿名提交 (保护隐私)" & vbCrLf & _
              "- 提交后自动进入 AI 识别" & vbCrLf & _
              "  结果送入管理员终端", _
              70, 155, 370, 330, 13, False, &H333333

' 卡片2
AddShapeBox slide, 500, 90, 410, 410, PaleGreen, ForestGreen
AddText slide, "摄像头检查器", 520, 110, 370, 35, 18, True, ForestGreen
AddText slide, "- 使用电脑摄像头实时拍摄" & vbCrLf & _
              "- 一键拍照获取食品画面" & vbCrLf & _
              "- 支持改用图片上传" & vbCrLf & _
              "- 提交后 AI 自动标记：" & vbCrLf & _
              "  * 是否发现异物" & vbCrLf & _
              "  * 异物类型 / 位置" & vbCrLf & _
              "  * 识别置信度" & vbCrLf & _
              "- 与历史图片相似度比对", _
              520, 155, 370, 330, 13, False, &H333333

' ============================================================
' Slide 7: 第二级 - 管理员端
' ============================================================
WScript.Echo "Creating Slide 7: Admin Level..."
Set slide = presentation.Slides.Add(7, 2)
slide.Background.Fill.ForeColor.RGB = White
slide.Shapes.Title.TextFrame.TextRange.Text = "第二级：管理员后台"
slide.Shapes.Title.TextFrame.TextRange.Font.Size = 32
slide.Shapes.Title.TextFrame.TextRange.Font.Bold = True
slide.Shapes.Title.TextFrame.TextRange.Font.Color.RGB = DarkGreen

Dim adminFeats
adminFeats = Array( _
    Array("首页", "检查情况总览"), _
    Array("检查器管理", "3台设备状态"), _
    Array("检查记录", "历史数据查询"), _
    Array("意见箱", "查看用户提交"), _
    Array("异常处理", "处理异常警报"), _
    Array("储存空间", "图片数据存储"), _
    Array("系统设置", "参数偏好配置") _
)

Dim idx, col, row, x, y
For idx = 0 To 6
    col = idx Mod 3
    row = Int(idx / 3)
    x = 270 + col * 200
    y = 90 + row * 120
    AddShapeBox slide, x, y, 180, 100, PaleGreen, LightGreen
    AddText slide, adminFeats(idx)(0), x + 8, y + 10, 164, 25, 13, True, DarkGreen
    AddText slide, adminFeats(idx)(1), x + 8, y + 40, 164, 50, 11, False, &H666666
Next

AddText slide, "管理员可实时查看所有用户提交的食品卫生问题，配合 AI 识别结果快速定位、确认和处理", _
              50, 460, 860, 40, 13, True, DarkGreen

' ============================================================
' Slide 8: 第三级 - 硬件监测
' ============================================================
WScript.Echo "Creating Slide 8: Hardware Level..."
Set slide = presentation.Slides.Add(8, 2)
slide.Background.Fill.ForeColor.RGB = White
slide.Shapes.Title.TextFrame.TextRange.Text = "第三级：硬件监测系统"
slide.Shapes.Title.TextFrame.TextRange.Font.Size = 32
slide.Shapes.Title.TextFrame.TextRange.Font.Bold = True
slide.Shapes.Title.TextFrame.TextRange.Font.Color.RGB = DarkGreen

AddShapeBox slide, 50, 90, 380, 410, &H7E3C2F, &H7E3C2F
AddText slide, "硬件连接流程", 70, 100, 340, 35, 18, True, White
AddText slide, "1. 插入 USB 硬件" & vbCrLf & _
              "2. 扫描检测 (WebUSB)" & vbCrLf & _
              "3. 确认硬件" & vbCrLf & _
              "4. 系统自动启动运行" & vbCrLf & vbCrLf & _
              "未确认硬件前，所有识别方式均锁定" & vbCrLf & _
              "硬件拔出时自动断开系统", _
              70, 150, 340, 280, 14, False, White

AddShapeBox slide, 460, 90, 450, 115, White, ForestGreen
AddShapeBox slide, 460, 90, 8, 115, &D8503A, &D8503A
AddText slide, "摄像头识别", 480, 102, 410, 30, 16, True, &D8503A
AddText slide, "通过 USB 摄像头实时拍摄食品画面进行图像识别", _
              480, 135, 410, 50, 13, False, &H333333

AddShapeBox slide, 460, 235, 450, 115, White, ForestGreen
AddShapeBox slide, 460, 235, 8, 115, &D8503A, &D8503A
AddText slide, "警报传感器", 480, 247, 410, 30, 16, True, &D8503A
AddText slide, "检测异常 (异物、温度、烟雾) 触发警报", _
              480, 280, 410, 50, 13, False, &H333333

AddShapeBox slide, 460, 380, 450, 115, White, ForestGreen
AddShapeBox slide, 460, 380, 8, 115, &D8503A, &D8503A
AddText slide, "传感器数据", 480, 392, 410, 30, 16, True, &D8503A
AddText slide, "读取温湿度、重量、气体等数据综合判断", _
              480, 425, 410, 50, 13, False, &H333333

AddShapeBox slide, 460, 505, 450, 30, Orange, Orange
AddText slide, "Arduino UNO 蜂鸣器：提交问题时串口触发警报", _
              470, 507, 430, 28, 12, True, White

' ============================================================
' Slide 9: 技术亮点
' ============================================================
WScript.Echo "Creating Slide 9: Tech Highlights..."
Set slide = presentation.Slides.Add(9, 2)
slide.Background.Fill.ForeColor.RGB = White
slide.Shapes.Title.TextFrame.TextRange.Text = "技术亮点"
slide.Shapes.Title.TextFrame.TextRange.Font.Size = 32
slide.Shapes.Title.TextFrame.TextRange.Font.Bold = True
slide.Shapes.Title.TextFrame.TextRange.Font.Color.RGB = DarkGreen

Dim hl, hls
hls = Array( _
    Array("AI 辅助异物识别", Array("自动判断是否有异物", "标记类型和位置", "输出置信度百分比", "AI 标记框展示")), _
    Array("历史相似度比对", Array("自动比对历史图片", "发现同类问题规律", "显示相似度百分比", "帮助定位源头")), _
    Array("匿名保护机制", Array("师生可匿名提交", "管理员仅看身份类型", "保护反映人隐私", "鼓励更多反馈")) _
)

Dim hlIdx
For hlIdx = 0 To 2
    x = 50 + hlIdx * 300
    AddShapeBox slide, x, 90, 280, 410, PaleGreen, ForestGreen
    AddShapeBox slide, x + 95, 105, 90, 90, DarkGreen, DarkGreen
    AddText slide, CStr(hlIdx + 1), x + 115, 115, 50, 70, 40, True, White
    AddText slide, hls(hlIdx)(0), x + 10, 215, 260, 35, 16, True, DarkGreen
    AddText slide, "1. " & hls(hlIdx)(1)(0) & vbCrLf & _
                  "2. " & hls(hlIdx)(1)(1) & vbCrLf & _
                  "3. " & hls(hlIdx)(1)(2) & vbCrLf & _
                  "4. " & hls(hlIdx)(1)(3), _
                  x + 15, 260, 250, 230, 13, False, &H333333
Next

' ============================================================
' Slide 10: 总结
' ============================================================
WScript.Echo "Creating Slide 10: Conclusion..."
Set slide = presentation.Slides.Add(10, 1)
slide.Background.Fill.ForeColor.RGB = DarkGreen
slide.Shapes.Title.TextFrame.TextRange.Text = "总结与展望"
slide.Shapes.Title.TextFrame.TextRange.Font.Size = 40
slide.Shapes.Title.TextFrame.TextRange.Font.Bold = True
slide.Shapes.Title.TextFrame.TextRange.Font.Color.RGB = White

AddShapeBox slide, 50, 140, 400, 330, White, White
AddText slide, "已实现的功能", 70, 150, 360, 35, 18, True, LightGreen
AddText slide, "- 完整的用户反馈流程" & vbCrLf & _
              "  (拍照上传 AI 识别 管理员查看)" & vbCrLf & _
              "- 管理员后台七大模块" & vbCrLf & _
              "- Arduino 蜂鸣器硬件联动" & vbCrLf & _
              "- 历史记录相似度比对" & vbCrLf & _
              "- 匿名保护机制" & vbCrLf & _
              "- SDG 11 可持续发展理念落地", _
              70, 195, 360, 260, 13, False, White

AddShapeBox slide, 510, 140, 400, 330, Orange, Orange
AddText slide, "未来展望", 530, 150, 360, 35, 18, True, White
AddText slide, "- 接入更多 AI 模型提高准确率" & vbCrLf & _
              "- 增加食品安全科普模块" & vbCrLf & _
              "- 数据可视化仪表盘" & vbCrLf & _
              "- 推广到更多食堂形成可复制方案" & vbCrLf & _
              "- 连接真实传感器构建物联网系统", _
              530, 195, 360, 260, 13, False, White

AddShapeBox slide, 50, 490, 860, 35, &H1B3A1B, &H1B3A1B
AddText slide, "感谢聆听 - 让每一顿饭都吃得安心", 60, 493, 840, 30, 14, True, White

' ============================================================
' 保存
' ============================================================
WScript.Echo "Saving PPT..."
On Error Resume Next
presentation.SaveAs pptPath, 24
Dim errNo, errDesc
errNo = Err.Number
errDesc = Err.Description
On Error GoTo 0

If errNo <> 0 Then
    WScript.Echo "Save failed: " & errDesc
    WScript.Echo "Trying alternative..."
    On Error Resume Next
    presentation.SaveAs pptPath, 1
    errNo = Err.Number
    On Error GoTo 0
End If

If errNo = 0 Then
    WScript.Echo "PPT created successfully!"
    WScript.Echo "Saved to: " & pptPath
Else
    WScript.Echo "All saves failed. Error: " & errDesc
End If

presentation.Close
pptApp.Quit
Set presentation = Nothing
Set pptApp = Nothing
