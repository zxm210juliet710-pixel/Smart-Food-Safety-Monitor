# ============================================================
# 卫生食物管理器 PPTX 构建脚本 v2
# ============================================================
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$outPath = "d:\李嘉琦MP4\RITE__R____\aright\卫生食物管理器.pptx"
$tempDir = "$env:TEMP\pptx_build2"
if (Test-Path $tempDir) { Remove-Item -Recurse -Force $tempDir }
$null = New-Item -ItemType Directory -Force -Path "$tempDir\ppt\slides\_rels","$tempDir\ppt\_rels","$tempDir\ppt\slideMasters\_rels","$tempDir\ppt\slideLayouts\_rels","$tempDir\ppt\theme","$tempDir\_rels"

function W([string]$P, [string]$C) {
    [System.IO.File]::WriteAllText($P, $C, [System.Text.UTF8Encoding]::new($true))
}

# --- 基础 slide 模板 ---
function New-SlideXml([int]$n, [string]$title, [string]$bodyInnerXml) {
@"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgRef idx="1"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/>
          <a:p><a:r><a:rPr lang="zh-CN" sz="40" b="1"><a:solidFill><a:srgbClr val="2D5F2C"/></a:solidFill></a:rPr><a:t>$title</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/>
$bodyInnerXml
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>
"@
}

# --- 段落 helper ---
function Para([string]$text, [int]$sz=16, [string]$color="333333", [bool]$bold=$false) {
    $b = if ($bold) { ' b="1"' } else { '' }
    $t = [System.Security.SecurityElement]::Escape($text)
    return "          <a:p><a:r><a:rPr lang=`"zh-CN`" sz=`"$sz`"$b><a:solidFill><a:srgbClr val=`"$color`"/></a:solidFill></a:rPr><a:t>$t</a:t></a:r></a:p>"
}

Write-Output "=== Creating slides ==="

# ========== Slide 1: 封面 ==========
Write-Output "  Slide 1: Cover"
$b1 = Para "卫生食物管理器" 32 "2D5F2C" $true
$b1 += Para "FOOD HYGIENE MANAGER" 20 "3D8B37" $true
$b1 += Para "基于 SDG 11 的学校食堂食品安全智能监管系统" 16 "333333" $false
$b1 += Para "设计者：李嘉琦  |  适用场景：学校食堂厨房" 14 "666666" $false
W "$tempDir\ppt\slides\slide1.xml" (New-SlideXml 1 "卫生食物管理器" $b1)

# ========== Slide 2: 目录 ==========
Write-Output "  Slide 2: Contents"
$b2 = Para "01  项目背景 — 为什么要做这个系统" 16 "3D8B37" $true
$b2 += Para "02  SDG 与我们 — SDG 11 可持续城市和社区" 16 "3D8B37" $true
$b2 += Para "03  系统架构 — 三级分级总览图" 16 "3D8B37" $true
$b2 += Para "04  第一级：用户端 — 意见箱 + 摄像头" 16 "3D8B37" $true
$b2 += Para "05  第二级：管理员端 — 后台七大模块" 16 "3D8B37" $true
$b2 += Para "06  第三级：硬件监测 — Arduino + 传感器" 16 "3D8B37" $true
$b2 += Para "07  技术亮点 — AI 识别 + 相似度比对" 16 "3D8B37" $true
$b2 += Para "08  总结与展望 — 未来发展方向" 16 "3D8B37" $true
W "$tempDir\ppt\slides\slide2.xml" (New-SlideXml 2 "目录 CONTENTS" $b2)

# ========== Slide 3: 项目背景 ==========
Write-Output "  Slide 3: Background"
$b3 = Para "问题：" 18 "C0392B" $true
$b3 += Para ([char]0x2022 + " 学校食堂饭里经常有异物（头发、塑料片、虫子等）") 15 "333333" $false
$b3 += Para ([char]0x2022 + " 学生和老师不知道向谁反映，没有便捷反馈渠道") 15 "333333" $false
$b3 += Para ([char]0x2022 + " 管理者无法快速定位问题源头") 15 "333333" $false
$b3 += Para ([char]0x2022 + " 担心有人吃出食品安全问题，影响师生健康") 15 "333333" $false
$b3 += Para "解决方案：" 18 "2C5F2D" $true
$b3 += Para ([char]0x2022 + " 搭建网站，让人人都能拍照上传食品问题") 15 "333333" $false
$b3 += Para ([char]0x2022 + " AI 辅助识别异物类型和位置，自动比对历史记录") 15 "333333" $false
$b3 += Para ([char]0x2022 + " 管理员后台实时查看所有反馈，快速响应整改") 15 "333333" $false
$b3 += Para ([char]0x2022 + " 接入 Arduino 蜂鸣器硬件，异常即时警报") 15 "333333" $false
W "$tempDir\ppt\slides\slide3.xml" (New-SlideXml 3 "项目背景" $b3)

# ========== Slide 4: SDG 与我们 ==========
Write-Output "  Slide 4: SDG"
$b4 = Para "联合国可持续发展目标 (SDG) 共 17 个目标，我们的项目主要呼应 SDG 11" 14 "666666" $false
$b4 += Para "SDG 11" 40 "2C5F2D" $true
$b4 += Para "可持续城市和社区" 24 "3D8B37" $true
$b4 += Para "让城市和人类住区包容、安全、有韧性和可持续" 16 "333333" $false
$b4 += Para "与我们项目的关联：" 18 "2C5F2D" $true
$b4 += Para ([char]0x2022 + " 目标 11.1 — 建设安全、有韧性、可持续的食品供应环境") 15 "333333" $false
$b4 += Para ([char]0x2022 + " 目标 11.3 — 提高城市安全，减少食品健康风险") 15 "333333" $false
$b4 += Para ([char]0x2022 + " 目标 11.5 — 提高社区应对公共卫生危机的能力") 15 "333333" $false
$b4 += Para ([char]0x2022 + " 目标 11.7 — 提供开放、可达的食品卫生监管渠道") 15 "333333" $false
W "$tempDir\ppt\slides\slide4.xml" (New-SlideXml 4 "SDG 与我们" $b4)

# ========== Slide 5: 系统架构 ==========
Write-Output "  Slide 5: Architecture"
$b5 = Para "第三级 | 硬件监测层" 18 "2C5F2D" $true
$b5 += Para "摄像头实时拍摄 | 警报传感器 | Arduino 蜂鸣器 | USB 硬件连接" 15 "444444" $false
$b5 += Para "↓ 数据流 ↓" 14 "3D8B37" $true
$b5 += Para "第二级 | 管理员后台层" 18 "2C5F2D" $true
$b5 += Para "登录注册 | 检查器管理 | 意见箱 | 异常处理 | 储存空间 | 系统设置" 15 "444444" $false
$b5 += Para "↓ 数据流 ↓" 14 "3D8B37" $true
$b5 += Para "第一级 | 用户反馈层" 18 "2C5F2D" $true
$b5 += Para "学生/老师拍照上传 | 意见箱 | 摄像头检查器 | AI 识别异物" 15 "444444" $false
$b5 += Para "用户 → 管理员 → 硬件（反馈 → 管理 → 监测）" 15 "C0392B" $true
W "$tempDir\ppt\slides\slide5.xml" (New-SlideXml 5 "系统架构 · 三级分级" $b5)

# ========== Slide 6: 第一级 用户端 ==========
Write-Output "  Slide 6: User Level"
$b6 = Para "食品卫生意见箱" 20 "2C5F2D" $true
$b6 += Para ([char]0x2022 + " 支持手机拍照 / 相册上传 / 使用示例图片") 15 "333333" $false
$b6 += Para ([char]0x2022 + " 填写问题描述和发现地点（餐厅、窗口、厨房等）") 15 "333333" $false
$b6 += Para ([char]0x2022 + " 选择身份：学生 / 老师") 15 "333333" $false
$b6 += Para ([char]0x2022 + " 支持匿名提交（保护反映人隐私）") 15 "333333" $false
$b6 += Para ([char]0x2022 + " 提交后自动进入 AI 识别，结果送入管理员终端") 15 "333333" $false
$b6 += Para "摄像头检查器" 20 "2C5F2D" $true
$b6 += Para ([char]0x2022 + " 使用电脑摄像头实时拍摄，一键拍照") 15 "333333" $false
$b6 += Para ([char]0x2022 + " AI 自动标记：异物类型 / 位置 / 置信度") 15 "333333" $false
$b6 += Para ([char]0x2022 + " 与历史图片相似度比对，发现同类问题规律") 15 "333333" $false
W "$tempDir\ppt\slides\slide6.xml" (New-SlideXml 6 "第一级：用户端（学生 / 老师）" $b6)

# ========== Slide 7: 第二级 管理员端 ==========
Write-Output "  Slide 7: Admin Level"
$b7 = Para "管理员登录注册系统" 18 "2C5F2D" $true
$b7 += Para "账号密码登录，支持新账户注册，保护系统安全" 15 "333333" $false
$b7 += Para "后台七大功能模块" 18 "2C5F2D" $true
$b7 += Para "① 首页 — 检查情况总览" 14 "333333" $false
$b7 += Para "② 检查器管理 — 3 台设备定时拍摄状态" 14 "333333" $false
$b7 += Para "③ 检查记录 — 历史数据查询" 14 "333333" $false
$b7 += Para "④ 意见箱 — 查看所有用户提交内容" 14 "333333" $false
$b7 += Para "⑤ 异常处理 — 处理异常和警报" 14 "333333" $false
$b7 += Para "⑥ 储存空间 — 图片和数据存储管理" 14 "333333" $false
$b7 += Para "⑦ 系统设置 — 参数和偏好配置" 14 "333333" $false
W "$tempDir\ppt\slides\slide7.xml" (New-SlideXml 7 "第二级：管理员后台" $b7)

# ========== Slide 8: 第三级 硬件监测 ==========
Write-Output "  Slide 8: Hardware Level"
$b8 = Para "硬件连接流程" 18 "2C5F2D" $true
$b8 += Para "① 插入 USB 硬件  →  ② 扫描检测 (WebUSB)  →  ③ 确认硬件  →  ④ 系统运行" 15 "333333" $false
$b8 += Para "未确认硬件前，所有识别方式均锁定；硬件拔出时自动断开" 14 "666666" $false
$b8 += Para "三种识别方式" 18 "2C5F2D" $true
$b8 += Para ([char]0x2022 + " 摄像头识别 — USB 摄像头实时拍摄食品画面") 15 "333333" $false
$b8 += Para ([char]0x2022 + " 警报传感器 — 检测异常（异物、温度、烟雾）触发警报") 15 "333333" $false
$b8 += Para ([char]0x2022 + " 传感器数据 — 温湿度 / 重量 / 气体综合判断") 15 "333333" $false
$b8 += Para "Arduino UNO 蜂鸣器" 18 "E67E22" $true
$b8 += Para "提交问题时网页通过串口发送信号，蜂鸣器鸣叫提醒管理员" 14 "333333" $false
W "$tempDir\ppt\slides\slide8.xml" (New-SlideXml 8 "第三级：硬件监测系统" $b8)

# ========== Slide 9: 技术亮点 ==========
Write-Output "  Slide 9: Tech Highlights"
$b9 = Para "AI 辅助异物识别" 20 "2C5F2D" $true
$b9 += Para "自动判断是否有异物 / 标记类型和位置 / 输出置信度百分比 / AI 标记框直观展示" 15 "333333" $false
$b9 += Para "历史相似度比对" 20 "2C5F2D" $true
$b9 += Para "自动比对历史图片 / 发现同类问题规律 / 显示相似度 / 帮助定位源头" 15 "333333" $false
$b9 += Para "匿名保护机制" 20 "2C5F2D" $true
$b9 += Para "学生老师可匿名提交 / 管理员仅看身份类型 / 保护隐私 / 鼓励更多反馈" 15 "333333" $false
$b9 += Para "所有 AI 结果仅供辅助判断，最终由管理员人工确认" 15 "C0392B" $true
W "$tempDir\ppt\slides\slide9.xml" (New-SlideXml 9 "技术亮点" $b9)

# ========== Slide 10: 总结与展望 ==========
Write-Output "  Slide 10: Conclusion"
$b10 = Para "已实现" 20 "2C5F2D" $true
$b10 += Para ([char]0x2022 + " 完整用户反馈流程（拍照上传 → AI 识别 → 管理员查看）") 15 "333333" $false
$b10 += Para ([char]0x2022 + " 管理员后台七大模块 + Arduino 蜂鸣器硬件联动") 15 "333333" $false
$b10 += Para ([char]0x2022 + " 历史记录相似度比对 + 匿名保护机制") 15 "333333" $false
$b10 += Para ([char]0x2022 + " SDG 11 可持续发展理念在食品监管中的落地") 15 "333333" $false
$b10 += Para "未来展望" 20 "E67E22" $true
$b10 += Para ([char]0x2022 + " 接入更多 AI 模型，提高异物识别准确率") 15 "333333" $false
$b10 += Para ([char]0x2022 + " 增加食品安全科普模块 + 数据可视化仪表盘") 15 "333333" $false
$b10 += Para ([char]0x2022 + " 推广到更多食堂，连接真实传感器构建物联网系统") 15 "333333" $false
W "$tempDir\ppt\slides\slide10.xml" (New-SlideXml 10 "总结与展望" $b10)

# =======================
# 构建关系文件
# =======================
Write-Output "=== Building relationships ==="

W "$tempDir\[Content_Types].xml" '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>'

W "$tempDir\_rels\.rels" '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>'

$presXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId2"/>
    <p:sldId id="257" r:id="rId3"/>
    <p:sldId id="258" r:id="rId4"/>
    <p:sldId id="259" r:id="rId5"/>
    <p:sldId id="260" r:id="rId6"/>
    <p:sldId id="261" r:id="rId7"/>
    <p:sldId id="262" r:id="rId8"/>
    <p:sldId id="263" r:id="rId9"/>
    <p:sldId id="264" r:id="rId10"/>
    <p:sldId id="265" r:id="rId11"/>
  </p:sldIdLst>
  <p:sldSz cx="9144000" cy="5143500"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>
"@
W "$tempDir\ppt\presentation.xml" $presXml

$presRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide3.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide4.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide5.xml"/>
  <Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide6.xml"/>
  <Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide7.xml"/>
  <Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide8.xml"/>
  <Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide9.xml"/>
  <Relationship Id="rId11" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide10.xml"/>
</Relationships>
"@
W "$tempDir\ppt\_rels\presentation.xml.rels" $presRels

W "$tempDir\ppt\slideMasters\slideMaster1.xml" '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:bg><p:bgRef idx="1"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree/></p:cSld><p:clrMap><a:bg1><a:srgbClr val="FFFFFF"/></a:bg1><a:tx1><a:srgbClr val="2D5F2C"/></a:tx1><a:bg2><a:srgbClr val="E8F5E9"/></a:bg2><a:tx2><a:srgbClr val="333333"/></a:tx2><a:accent1><a:srgbClr val="3D8B37"/></a:accent1><a:accent2><a:srgbClr val="62BC97"/></a:accent2><a:accent3><a:srgbClr val="227EE6"/></a:accent3><a:accent4><a:srgbClr val="C0392B"/></a:accent4><a:accent5><a:srgbClr val="E67E22"/></a:accent5><a:accent6><a:srgbClr val="2C5F2D"/></a:accent6><a:hlink><a:srgbClr val="3D8B37"/></a:hlink><a:folHlink><a:srgbClr val="62BC97"/></a:folHlink></p:clrMap><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>'
W "$tempDir\ppt\slideMasters\_rels\slideMaster1.xml.rels" '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>'

W "$tempDir\ppt\slideLayouts\slideLayout1.xml" '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="titleAndContent"><p:cSld><p:spTree/></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'
W "$tempDir\ppt\slideLayouts\_rels\slideLayout1.xml.rels" '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>'

W "$tempDir\ppt\theme\theme1.xml" '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="FoodHygiene"><a:themeElements><a:clrScheme name="FoodHygiene"><a:dk1><a:srgbClr val="2D5F2C"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="333333"/></a:dk2><a:lt2><a:srgbClr val="E8F5E9"/></a:lt2><a:accent1><a:srgbClr val="3D8B37"/></a:accent1><a:accent2><a:srgbClr val="62BC97"/></a:accent2><a:accent3><a:srgbClr val="227EE6"/></a:accent3><a:accent4><a:srgbClr val="C0392B"/></a:accent4><a:accent5><a:srgbClr val="E67E22"/></a:accent5><a:accent6><a:srgbClr val="2C5F2D"/></a:accent6><a:hlink><a:srgbClr val="3D8B37"/></a:hlink><a:folHlink><a:srgbClr val="62BC97"/></a:folHlink></a:clrScheme><a:fontScheme name="FoodHygiene"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface="Microsoft YaHei"/></a:majorFont><a:minorFont><a:latin typeface="Arial"/><a:ea typeface="Microsoft YaHei"/></a:minorFont></a:fontScheme><a:fmtScheme name="FoodHygiene"><a:fillStyleLst><a:solidFill><a:srgbClr val="2D5F2C"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln><a:solidFill><a:srgbClr val="3D8B37"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>'

$slideRel = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>'
for ($i = 1; $i -le 10; $i++) {
    W "$tempDir\ppt\slides\_rels\slide$i.xml.rels" $slideRel
}

# =======================
# 打包成 ZIP (.pptx)
# =======================
Write-Output "=== Creating PPTX archive ==="
if (Test-Path $outPath) { Remove-Item $outPath -Force }

$zip = [System.IO.Compression.ZipFile]::Open($outPath, [System.IO.Compression.ZipArchiveMode]::Create)
Get-ChildItem -Path $tempDir -Recurse -File | ForEach-Object {
    $relative = $_.FullName.Substring($tempDir.Length).TrimStart('\') -replace '\\','/'
    $entry = $zip.CreateEntry($relative, [System.IO.Compression.CompressionLevel]::Optimal)
    $stream = $entry.Open()
    $fs = [System.IO.File]::OpenRead($_.FullName)
    $fs.CopyTo($stream)
    $fs.Close()
    $stream.Close()
}
$zip.Dispose()
Remove-Item -Recurse -Force $tempDir

Write-Output ""
$size = [math]::Round((Get-Item $outPath).Length / 1KB, 2)
Write-Output "Done! PPT created successfully."
Write-Output "Path: $outPath"
Write-Output "Size: $size KB"
Write-Output "Slides: 10"
