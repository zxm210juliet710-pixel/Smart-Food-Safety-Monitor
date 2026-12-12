﻿# ============================================================
# 卫生食物管理器 PPT 生成脚本
# ============================================================

$ErrorActionPreference = "Stop"
$pptPath = "d:\李嘉琦MP4\RITE__R____\aright\卫生食物管理器.pptx"

# 启动 PowerPoint
$pptApp = New-Object -ComObject PowerPoint.Application
$pptApp.Visible = -1  # msoTrue
$presentation = $pptApp.Presentations.Add()

# 幻灯片尺寸 16:9
$presentation.PageSetup.SlideWidth = 960
$presentation.PageSetup.SlideHeight = 540

# 颜色定义 (RGB)
$DarkGreen = 0x2D5F2C    # 深森林绿
$ForestGreen = 0x3D8B37  # 森林绿
$LightGreen = 0x97BC62   # 浅苔绿
$PaleGreen = 0xE8F5E9    # 淡绿背景
$Cream = 0xF5F5F5        # 米白
$DarkText = 0x1B3A1B     # 深绿文字
$White = 0xFFFFFF
$Orange = 0xE67E22       # 橙色（强调）
$Red = 0xC0392B          # 红色（警告）

function Add-TitleSlide {
    param($pres, $title, $subtitle)
    $slide = $pres.Slides.Add($pres.Slides.Count + 1, 1)  # 1 = ppLayoutTitle
    $slide.Background.Fill.ForeColor.RGB = $DarkGreen
    
    # 标题
    $titleShape = $slide.Shapes.Title
    $titleShape.TextFrame.TextRange.Text = $title
    $titleShape.TextFrame.TextRange.Font.Size = 44
    $titleShape.TextFrame.TextRange.Font.Bold = -1
    $titleShape.TextFrame.TextRange.Font.Color.RGB = $White
    
    # 副标题
    if ($subtitle) {
        $subShape = $slide.Shapes.Placeholders.Item(2)
        $subShape.TextFrame.TextRange.Text = $subtitle
        $subShape.TextFrame.TextRange.Font.Size = 20
        $subShape.TextFrame.TextRange.Font.Color.RGB = $LightGreen
    }
    return $slide
}

function Add-ContentSlide {
    param($pres, $title)
    $slide = $pres.Slides.Add($pres.Slides.Count + 1, 2)  # 2 = ppLayoutText
    $slide.Background.Fill.ForeColor.RGB = $White
    
    $titleShape = $slide.Shapes.Title
    $titleShape.TextFrame.TextRange.Text = $title
    $titleShape.TextFrame.TextRange.Font.Size = 32
    $titleShape.TextFrame.TextRange.Font.Bold = -1
    $titleShape.TextFrame.TextRange.Font.Color.RGB = $DarkGreen
    
    return $slide
}

function Set-ShapeText {
    param($shape, $text, $fontSize = 14, $bold = $false, $color = $DarkText)
    $shape.TextFrame.TextRange.Text = $text
    $shape.TextFrame.TextRange.Font.Size = $fontSize
    if ($bold) { $shape.TextFrame.TextRange.Font.Bold = -1 }
    $shape.TextFrame.TextRange.Font.Color.RGB = $color
    $shape.TextFrame.WordWrap = -1
}

# ============================================================
# Slide 1: 封面
# ============================================================
Write-Output "Creating Slide 1: Cover..."
$slide1 = Add-TitleSlide -pres $presentation -title "卫生食物管理器" -subtitle "FOOD HYGIENE MANAGER"

# 装饰性绿色条
$decorBar = $slide1.Shapes.AddShape(1, 60, 380, 840, 6)  # 1 = rectangle
$decorBar.Fill.ForeColor.RGB = $LightGreen
$decorBar.Line.Visible = 0

# 副标题下方补充文字
$subText = $slide1.Shapes.AddTextbox(1, 60, 410, 840, 40)
Set-ShapeText -shape $subText -text "基于 SDG 11 的学校食堂食品安全智能监管系统" -fontSize 16 -color $PaleGreen
$subText.TextFrame.TextRange.ParagraphFormat.Alignment = 2  # 居中

# 页脚
$footer1 = $slide1.Shapes.AddTextbox(1, 60, 470, 840, 30)
Set-ShapeText -shape $footer1 -text "设计者：李嘉琦  |  适用场景：学校食堂厨房" -fontSize 12 -color $LightGreen
$footer1.TextFrame.TextRange.ParagraphFormat.Alignment = 2

# ============================================================
# Slide 2: 目录
# ============================================================
Write-Output "Creating Slide 2: Contents..."
$slide2 = Add-ContentSlide -pres $presentation -title "目录 CONTENTS"

# 左侧装饰条
$sideBar = $slide2.Shapes.AddShape(1, 40, 80, 8, 400)
$sideBar.Fill.ForeColor.RGB = $DarkGreen
$sideBar.Line.Visible = 0

$contents = @(
    @{Num = "01"; Title = "项目背景"; Desc = "为什么要做这个系统"},
    @{Num = "02"; Title = "SDG 与我们"; Desc = "SDG 整体框架 & SDG 11 详解"},
    @{Num = "03"; Title = "系统架构"; Desc = "三级分级总览图"},
    @{Num = "04"; Title = "第一级：用户端"; Desc = "学生/老师意见箱 + 摄像头"},
    @{Num = "05"; Title = "第二级：管理员端"; Desc = "后台管理系统"},
    @{Num = "06"; Title = "第三级：硬件监测"; Desc = "Arduino + 传感器"},
    @{Num = "07"; Title = "技术亮点"; Desc = "AI 识别 + 相似度比对"},
    @{Num = "08"; Title = "总结与展望"; Desc = "未来发展方向"}
)

for ($i = 0; $i -lt $contents.Count; $i++) {
    $y = 100 + ($i * 45)
    if ($i % 2 -eq 0) {
        $bgRect = $slide2.Shapes.AddShape(1, 60, $y - 8, 880, 38)
        $bgRect.Fill.ForeColor.RGB = $PaleGreen
        $bgRect.Line.Visible = 0
    }
    
    # 序号
    $numBox = $slide2.Shapes.AddTextbox(1, 80, $y, 50, 30)
    Set-ShapeText -shape $numBox -text $contents[$i].Num -fontSize 16 -bold $true -color $ForestGreen
    
    # 标题
    $titleBox = $slide2.Shapes.AddTextbox(1, 140, $y, 300, 30)
    Set-ShapeText -shape $titleBox -text $contents[$i].Title -fontSize 16 -bold $true -color $DarkText
    
    # 描述
    $descBox = $slide2.Shapes.AddTextbox(1, 450, $y, 470, 30)
    Set-ShapeText -shape $descBox -text $contents[$i].Desc -fontSize 13 -color 0x555555
}

# ============================================================
# Slide 3: 项目背景
# ============================================================
Write-Output "Creating Slide 3: Background..."
$slide3 = Add-ContentSlide -pres $presentation -title "项目背景"

# 左侧大框 - 问题
$problemBox = $slide3.Shapes.AddShape(1, 50, 90, 420, 400)
$problemBox.Fill.ForeColor.RGB = 0xFDEDEC  # 浅红
$problemBox.Line.ForeColor.RGB = $Red
$problemBox.Line.Weight = 2

$problemTitle = $slide3.Shapes.AddTextbox(1, 70, 110, 380, 40)
Set-ShapeText -shape $problemTitle -text "⚠ 遇到的问题" -fontSize 20 -bold $true -color $Red

$problemText = @"
• 学校食堂饭里经常有异物
  （头发、塑料片、虫子等）

• 学生和老师不知道向谁反映
  没有便捷的反馈渠道

• 管理者无法快速定位问题源头
  不知道是哪个环节出了错

• 担心有人吃出食品安全问题
  影响师生健康
"@
$problemContent = $slide3.Shapes.AddTextbox(1, 70, 160, 380, 300)
Set-ShapeText -shape $problemContent -text $problemText -fontSize 14 -color 0x333333

# 右侧大框 - 方案
$solutionBox = $slide3.Shapes.AddShape(1, 490, 90, 420, 400)
$solutionBox.Fill.ForeColor.RGB = $PaleGreen
$solutionBox.Line.ForeColor.RGB = $ForestGreen
$solutionBox.Line.Weight = 2

$solutionTitle = $slide3.Shapes.AddTextbox(1, 510, 110, 380, 40)
Set-ShapeText -shape $solutionTitle -text "✓ 解决方案" -fontSize 20 -bold $true -color $ForestGreen

$solutionText = @"
• 搭建一个「卫生食物管理器」网站
  让每个人都能方便地拍照上传问题

• AI 辅助识别异物类型和位置
  自动比对历史记录发现规律

• 管理员后台实时查看所有反馈
  快速响应、定位源头、整改

• 接入 Arduino 蜂鸣器硬件
  异常情况即时警报提醒
"@
$solutionContent = $slide3.Shapes.AddTextbox(1, 510, 160, 380, 300)
Set-ShapeText -shape $solutionContent -text $solutionText -fontSize 14 -color 0x333333

# ============================================================
# Slide 4: SDG 与我们
# ============================================================
Write-Output "Creating Slide 4: SDG..."
$slide4 = Add-ContentSlide -pres $presentation -title "SDG 与我们"

# SDG 整体介绍
$sdgIntro = $slide4.Shapes.AddTextbox(1, 50, 85, 860, 50)
Set-ShapeText -shape $sdgIntro -text "联合国可持续发展目标（SDG）共 17 个目标，我们的项目主要呼应 SDG 11" -fontSize 14 -color 0x555555

# SDG 11 大卡片
$sdg11Box = $slide4.Shapes.AddShape(1, 50, 150, 860, 360)
$sdg11Box.Fill.ForeColor.RGB = $DarkGreen
$sdg11Box.Line.Visible = 0

$sdg11Title = $slide4.Shapes.AddTextbox(1, 80, 170, 200, 50)
Set-ShapeText -shape $sdg11Title -text "SDG 11" -fontSize 40 -bold $true -color $White

$sdg11Subtitle = $slide4.Shapes.AddTextbox(1, 290, 175, 600, 40)
Set-ShapeText -shape $sdg11Subtitle -text "可持续城市和社区" -fontSize 24 -bold $true -color $LightGreen

$sdg11Goal = @"
让城市和人类住区包容、安全、有韧性和可持续

与我们项目的关联：
▸ 目标 11.1  — 建设安全、有韧性、可持续的食品供应环境
▸ 目标 11.3  — 提高城市安全，减少食品健康风险
▸ 目标 11.5  — 提高社区应对公共卫生危机的能力
▸ 目标 11.7  — 提供开放、可达的食品卫生监管渠道
"@
$sdg11Content = $slide4.Shapes.AddTextbox(1, 80, 235, 800, 260)
Set-ShapeText -shape $sdg11Content -text $sdg11Goal -fontSize 14 -color $White

# 强调条
$accentBar = $slide4.Shapes.AddShape(1, 80, 480, 800, 4)
$accentBar.Fill.ForeColor.RGB = $Orange
$accentBar.Line.Visible = 0

# ============================================================
# Slide 5: 系统架构总览
# ============================================================
Write-Output "Creating Slide 5: Architecture..."
$slide5 = Add-ContentSlide -pres $presentation -title "系统架构 · 三级分级"

# 三个层级卡片
$layers = @(
    @{
        Y = 100
        Title = "第三级"
        Subtitle = "硬件监测层"
        Color = $DarkGreen
        Desc = "摄像头实时拍摄`n警报传感器`nArduino 蜂鸣器`nUSB 硬件连接"
    },
    @{
        Y = 250
        Title = "第二级"
        Subtitle = "管理员后台层"
        Color = $ForestGreen
        Desc = "管理员登录/注册`n检查器管理`n意见箱查看`n异常处理`n储存空间管理"
    },
    @{
        Y = 400
        Title = "第一级"
        Subtitle = "用户反馈层"
        Color = $LightGreen
        Desc = "学生/老师拍照上传`n食品卫生意见箱`n摄像头检查器`nAI 自动识别异物"
    }
)

foreach ($layer in $layers) {
    # 层级卡片
    $card = $slide5.Shapes.AddShape(1, 50, $layer.Y, 860, 120)
    $card.Fill.ForeColor.RGB = $PaleGreen
    $card.Line.ForeColor.RGB = $layer.Color
    $card.Line.Weight = 1.5
    
    # 左侧色条
    $leftBar = $slide5.Shapes.AddShape(1, 50, $layer.Y, 10, 120)
    $leftBar.Fill.ForeColor.RGB = $layer.Color
    $leftBar.Line.Visible = 0
    
    # 层级数字和标题
    $layerBox = $slide5.Shapes.AddTextbox(1, 80, $layer.Y + 10, 180, 35)
    Set-ShapeText -shape $layerBox -text "$($layer.Title) | $($layer.Subtitle)" -fontSize 16 -bold $true -color $layer.Color
    
    # 描述内容
    $contentBox = $slide5.Shapes.AddTextbox(1, 80, $layer.Y + 50, 810, 65)
    Set-ShapeText -shape $contentBox -text $layer.Desc -fontSize 13 -color 0x333333
}

# 箭头指示方向
$arrow = $slide5.Shapes.AddShape(1, 430, 515, 100, 25)
$arrow.Fill.ForeColor.RGB = $DarkGreen
$arrow.Line.Visible = 0
$arrowText = $slide5.Shapes.AddTextbox(1, 440, 515, 80, 25)
Set-ShapeText -shape $arrowText -text "数据流 →" -fontSize 12 -bold $true -color $White

# ============================================================
# Slide 6: 第一级 - 用户端
# ============================================================
Write-Output "Creating Slide 6: User Level..."
$slide6 = Add-ContentSlide -pres $presentation -title "第一级：用户端（学生 / 老师）"

# 两个功能卡片
# 卡片1 - 意见箱
$card1 = $slide6.Shapes.AddShape(1, 50, 90, 410, 410)
$card1.Fill.ForeColor.RGB = $PaleGreen
$card1.Line.ForeColor.RGB = $ForestGreen
$card1.Line.Weight = 1.5

$card1Title = $slide6.Shapes.AddTextbox(1, 70, 110, 370, 35)
Set-ShapeText -shape $card1Title -text "📸 食品卫生意见箱" -fontSize 18 -bold $true -color $ForestGreen

$card1Features = @"
▸ 支持手机拍照 / 相册上传

▸ 填写问题描述和发现地点
  （二楼餐厅、取餐窗口、厨房等）

▸ 选择身份：学生 / 老师

▸ 支持匿名提交
  （保护反映人隐私）

▸ 提交后自动进入 AI 识别
  结果送入管理员终端
"@
$card1Content = $slide6.Shapes.AddTextbox(1, 70, 155, 370, 330)
Set-ShapeText -shape $card1Content -text $card1Features -fontSize 13 -color 0x333333

# 卡片2 - 摄像头检查器
$card2 = $slide6.Shapes.AddShape(1, 500, 90, 410, 410)
$card2.Fill.ForeColor.RGB = $PaleGreen
$card2.Line.ForeColor.RGB = $ForestGreen
$card2.Line.Weight = 1.5

$card2Title = $slide6.Shapes.AddTextbox(1, 520, 110, 370, 35)
Set-ShapeText -shape $card2Title -text "🎥 摄像头检查器" -fontSize 18 -bold $true -color $ForestGreen

$card2Features = @"
▸ 使用电脑摄像头实时拍摄

▸ 一键拍照获取食品画面

▸ 支持改用图片上传

▸ 提交后 AI 自动标记：
  • 是否发现异物
  • 异物类型
  • 异物位置
  • 识别置信度

▸ 与历史图片相似度比对
  发现同类问题
"@
$card2Content = $slide6.Shapes.AddTextbox(1, 520, 155, 370, 330)
Set-ShapeText -shape $card2Content -text $card2Features -fontSize 13 -color 0x333333

# ============================================================
# Slide 7: 第二级 - 管理员端
# ============================================================
Write-Output "Creating Slide 7: Admin Level..."
$slide7 = Add-ContentSlide -pres $presentation -title "第二级：管理员后台"

# 登录区域
$loginBox = $slide7.Shapes.AddShape(1, 50, 90, 200, 120)
$loginBox.Fill.ForeColor.RGB = $DarkGreen
$loginBox.Line.Visible = 0

$loginTitle = $slide7.Shapes.AddTextbox(1, 60, 100, 180, 30)
Set-ShapeText -shape $loginTitle -text "🔐 安全登录" -fontSize 14 -bold $true -color $White

$loginText = $slide7.Shapes.AddTextbox(1, 60, 135, 180, 65)
Set-ShapeText -shape $loginText -text "管理员账号密码登录`n支持新账户注册" -fontSize 12 -color $LightGreen

# 后台功能网格
$features = @(
    @{Icon = "🏠"; Name = "首页"; Desc = "检查情况总览"},
    @{Icon = "📷"; Name = "检查器管理"; Desc = "3台设备定时拍摄状态"},
    @{Icon = "📋"; Name = "检查记录"; Desc = "历史检查数据查询"},
    @{Icon = "📮"; Name = "意见箱"; Desc = "查看用户提交内容"},
    @{Icon = "⚠️"; Name = "异常处理"; Desc = "处理异常和警报"},
    @{Icon = "💾"; Name = "储存空间"; Desc = "图片和数据存储"},
    @{Icon = "⚙️"; Name = "系统设置"; Desc = "参数和偏好配置"}
)

for ($i = 0; $i -lt $features.Count; $i++) {
    $col = $i % 3
    $row = [math]::Floor($i / 3)
    $x = 270 + ($col * 200)
    $y = 90 + ($row * 120)
    
    $featBox = $slide7.Shapes.AddShape(1, $x, $y, 180, 100)
    $featBox.Fill.ForeColor.RGB = $PaleGreen
    $featBox.Line.ForeColor.RGB = $LightGreen
    $featBox.Line.Weight = 1
    
    $iconBox = $slide7.Shapes.AddTextbox(1, $x + 8, $y + 5, 40, 30)
    Set-ShapeText -shape $iconBox -text $features[$i].Icon -fontSize 20
    
    $nameBox = $slide7.Shapes.AddTextbox(1, $x + 50, $y + 10, 120, 25)
    Set-ShapeText -shape $nameBox -text $features[$i].Name -fontSize 13 -bold $true -color $DarkGreen
    
    $descBox = $slide7.Shapes.AddTextbox(1, $x + 8, $y + 45, 164, 45)
    Set-ShapeText -shape $descBox -text $features[$i].Desc -fontSize 11 -color 0x666666
}

# 底部说明
$bottomNote = $slide7.Shapes.AddTextbox(1, 50, 460, 860, 40)
Set-ShapeText -shape $bottomNote -text "✓ 管理员可实时查看所有用户提交的食品卫生问题，配合 AI 识别结果快速定位、确认和处理" -fontSize 13 -bold $true -color $DarkGreen

# ============================================================
# Slide 8: 第三级 - 硬件监测
# ============================================================
Write-Output "Creating Slide 8: Hardware Level..."
$slide8 = Add-ContentSlide -pres $presentation -title "第三级：硬件监测系统"

# 左侧 - 硬件连接流程
$flowBox = $slide8.Shapes.AddShape(1, 50, 90, 380, 410)
$flowBox.Fill.ForeColor.RGB = 0x2F3C7E
$flowBox.Line.Visible = 0

$flowTitle = $slide8.Shapes.AddTextbox(1, 70, 100, 340, 35)
Set-ShapeText -shape $flowTitle -text "🔌 硬件连接流程" -fontSize 18 -bold $true -color $White

$flowSteps = @"
① 插入 USB 硬件
  ↓
② 扫描检测（WebUSB）
  ↓
③ 确认硬件
  ↓
④ 系统自动启动运行
"@
$flowContent = $slide8.Shapes.AddTextbox(1, 70, 150, 340, 200)
Set-ShapeText -shape $flowContent -text $flowSteps -fontSize 14 -color 0xFFF9C4

$flowNote = $slide8.Shapes.AddTextbox(1, 70, 360, 340, 120)
Set-ShapeText -shape $flowNote -text "未确认硬件前，所有识别方式均锁定`n硬件拔出时自动断开系统" -fontSize 12 -color 0xFFF9C4

# 右侧 - 三种识别方式
$modes = @(
    @{Name = "📹 摄像头识别"; Desc = "通过 USB 摄像头实时拍摄食品画面进行图像识别"; Color = 0x17835D},
    @{Name = "🚨 警报传感器"; Desc = "检测异常（异物、温度、烟雾）触发警报"; Color = 0xD8503A},
    @{Name = "📡 传感器数据"; Desc = "读取温湿度、重量、气体等数据综合判断"; Color = 0xC98219}
)

for ($i = 0; $i -lt 3; $i++) {
    $y = 90 + ($i * 135)
    
    $modeCard = $slide8.Shapes.AddShape(1, 460, $y, 450, 115)
    $modeCard.Fill.ForeColor.RGB = $White
    $modeCard.Line.ForeColor.RGB = $modes[$i].Color
    $modeCard.Line.Weight = 2
    
    $modeLeft = $slide8.Shapes.AddShape(1, 460, $y, 8, 115)
    $modeLeft.Fill.ForeColor.RGB = $modes[$i].Color
    $modeLeft.Line.Visible = 0
    
    $modeName = $slide8.Shapes.AddTextbox(1, 480, $y + 12, 410, 30)
    Set-ShapeText -shape $modeName -text $modes[$i].Name -fontSize 16 -bold $true -color $modes[$i].Color
    
    $modeDesc = $slide8.Shapes.AddTextbox(1, 480, $y + 50, 410, 55)
    Set-ShapeText -shape $modeDesc -text $modes[$i].Desc -fontSize 13 -color 0x333333
}

# Arduino 特别说明
$arduinoBox = $slide8.Shapes.AddShape(1, 460, 500, 450, 30)
$arduinoBox.Fill.ForeColor.RGB = 0xE67E22
$arduinoBox.Line.Visible = 0
$arduinoText = $slide8.Shapes.AddTextbox(1, 470, 500, 430, 30)
Set-ShapeText -shape $arduinoText -text "🔔 Arduino UNO 蜂鸣器：提交问题时串口触发警报" -fontSize 12 -bold $true -color $White

# ============================================================
# Slide 9: 技术亮点
# ============================================================
Write-Output "Creating Slide 9: Tech Highlights..."
$slide9 = Add-ContentSlide -pres $presentation -title "技术亮点"

$highlights = @(
    @{
        Icon = "🤖"
        Title = "AI 辅助异物识别"
        Points = @(
            "自动判断是否有异物",
            "标记异物类型和位置",
            "输出识别置信度百分比",
            "AI 标记框直观展示"
        )
    },
    @{
        Icon = "🔍"
        Title = "历史相似度比对"
        Points = @(
            "自动比对历史图片",
            "发现同类问题规律",
            "显示相似度百分比",
            "帮助定位源头"
        )
    },
    @{
        Icon = "🔒"
        Title = "匿名保护机制"
        Points = @(
            "学生老师可匿名提交",
            "管理员仅看到身份类型",
            "保护反映人隐私安全",
            "鼓励更多反馈"
        )
    }
)

for ($i = 0; $i -lt 3; $i++) {
    $x = 50 + ($i * 300)
    
    $hlBox = $slide9.Shapes.AddShape(1, $x, 90, 280, 410)
    $hlBox.Fill.ForeColor.RGB = $PaleGreen
    $hlBox.Line.ForeColor.RGB = $ForestGreen
    $hlBox.Line.Weight = 1.5
    
    # 顶部装饰圆
    $circle = $slide9.Shapes.AddShape(9, $x + 95, 105, 90, 90)  # 9 = oval
    $circle.Fill.ForeColor.RGB = $DarkGreen
    $circle.Line.Visible = 0
    
    $iconBox = $slide9.Shapes.AddTextbox(1, $x + 95, 115, 90, 70)
    Set-ShapeText -shape $iconBox -text $highlights[$i].Icon -fontSize 40
    $iconBox.TextFrame.TextRange.ParagraphFormat.Alignment = 2
    
    # 标题
    $titleBox = $slide9.Shapes.AddTextbox(1, $x + 10, 215, 260, 35)
    Set-ShapeText -shape $titleBox -text $highlights[$i].Title -fontSize 16 -bold $true -color $DarkGreen
    $titleBox.TextFrame.TextRange.ParagraphFormat.Alignment = 2
    
    # 要点
    $pointText = ($highlights[$i].Points | ForEach-Object { "✓ $_" }) -join "`n"
    $pointsBox = $slide9.Shapes.AddTextbox(1, $x + 15, 260, 250, 230)
    Set-ShapeText -shape $pointsBox -text $pointText -fontSize 13 -color 0x333333
}

# ============================================================
# Slide 10: 总结与展望
# ============================================================
Write-Output "Creating Slide 10: Conclusion..."
$slide10 = Add-TitleSlide -pres $presentation -title "总结与展望" -subtitle "Conclusion & Outlook"

# 左侧 - 已实现
$doneBox = $slide10.Shapes.AddShape(1, 50, 140, 400, 330)
$doneBox.Fill.ForeColor.RGB = $White
$doneBox.Line.Visible = 0

$doneTitle = $slide10.Shapes.AddTextbox(1, 70, 150, 360, 35)
Set-ShapeText -shape $doneTitle -text "✓ 已实现的功能" -fontSize 18 -bold $true -color $LightGreen

$doneText = @"
▸ 完整的用户反馈流程
  （拍照上传 → AI 识别 → 管理员查看）

▸ 管理员后台七大模块

▸ Arduino 蜂鸣器硬件联动

▸ 历史记录相似度比对

▸ 匿名保护机制

▸ SDG 11 可持续发展理念
  在食品监管中的落地
"@
$doneContent = $slide10.Shapes.AddTextbox(1, 70, 195, 360, 260)
Set-ShapeText -shape $doneContent -text $doneText -fontSize 13 -color $White

# 右侧 - 未来
$futureBox = $slide10.Shapes.AddShape(1, 510, 140, 400, 330)
$futureBox.Fill.ForeColor.RGB = $Orange
$futureBox.Line.Visible = 0

$futureTitle = $slide10.Shapes.AddTextbox(1, 530, 150, 360, 35)
Set-ShapeText -shape $futureTitle -text "→ 未来展望" -fontSize 18 -bold $true -color $White

$futureText = @"
▸ 接入更多 AI 模型提高
  异物识别准确率

▸ 增加食品安全知识科普
  模块，提升师生意识

▸ 数据可视化仪表盘
  发现季节性规律

▸ 推广到更多食堂
  形成可复制方案

▸ 连接真实传感器硬件
  构建完整物联网系统
"@
$futureContent = $slide10.Shapes.AddTextbox(1, 530, 195, 360, 260)
Set-ShapeText -shape $futureContent -text $futureText -fontSize 13 -color $White

# 底部致谢
$thanksBox = $slide10.Shapes.AddShape(1, 50, 490, 860, 35)
$thanksBox.Fill.ForeColor.RGB = 0x1B3A1B
$thanksBox.Line.Visible = 0

$thanksText = $slide10.Shapes.AddTextbox(1, 60, 493, 840, 30)
Set-ShapeText -shape $thanksText -text "感谢聆听 · 让每一顿饭都吃得安心" -fontSize 14 -bold $true -color $White
$thanksText.TextFrame.TextRange.ParagraphFormat.Alignment = 2

# ============================================================
# 保存 PPT
# ============================================================
Write-Output "Saving PPT..."
$tempPath = "$env:TEMP\foodhygiene.pptx"
# 24 = ppSaveAsOpenXMLPresentation (.pptx)
$presentation.SaveAs($tempPath, 24)
Write-Output "Saved temp file, copying to final location..."

# 先关闭释放内存
$presentation.Close()
$pptApp.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($pptApp) | Out-Null
[System.GC]::Collect()
[System.GC]::WaitForPendingFinalizers()

# 复制到目标路径
Copy-Item -Path $tempPath -Destination $pptPath -Force
Remove-Item -Path $tempPath -ErrorAction SilentlyContinue

Write-Output "Done! PPT created successfully."
Write-Output "File: $pptPath"
