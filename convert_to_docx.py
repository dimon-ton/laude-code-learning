from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

# Create a new Document
doc = Document()

# Set default font for the document
style = doc.styles['Normal']
font = style.font
font.name = 'TH Sarabun New'
font.size = Pt(16)

# Title
title = doc.add_heading('การเรียนรู้ Claude Code - แผนที่เส้นทางของคุณ', level=0)
title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

# Section 1
doc.add_heading('1. พื้นฐาน (เริ่มต้นที่นี่)', level=1)
doc.add_paragraph('คู่มือเริ่มต้นอย่างรวดเร็ว: ติดตั้งและรันคำสั่งแรกของคุณ', style='List Bullet')
doc.add_paragraph('เวิร์กโฟลว์ทั่วไป: เรียนรู้รูปแบบการใช้งานจริงสำหรับ:', style='List Bullet')
doc.add_paragraph('การสร้างและแก้ไขเอกสาร (Markdown, รายงาน, บทความ)', style='List Bullet 2')
doc.add_paragraph('การวิเคราะห์ข้อมูลและประมวลผลไฟล์ (CSV, JSON, ไฟล์ข้อความ)', style='List Bullet 2')
doc.add_paragraph('การค้นคว้าและรวบรวมข้อมูล (ค้นหาเว็บ, สำรวจไฟล์)', style='List Bullet 2')
doc.add_paragraph('การจัดระเบียบไฟล์และการดำเนินการเป็นชุด', style='List Bullet 2')
doc.add_paragraph('การเขียนและแก้ไขข้อบกพร่องของโค้ด', style='List Bullet 2')
doc.add_paragraph('การสร้างและแปลงเนื้อหา', style='List Bullet 2')

# Section 2
doc.add_heading('2. ฟีเจอร์หลัก', level=1)
doc.add_paragraph('โหมดโต้ตอบ: ทำงานแบบสนทนากับ Claude ในทุกงาน', style='List Bullet')
doc.add_paragraph('คำสั่งแบบสแลช: สร้างทางลัดที่กำหนดเองใน .claude/commands/ สำหรับเวิร์กโฟลว์ที่ทำซ้ำๆ', style='List Bullet')
doc.add_paragraph('การเลือกโมเดล: เลือกระหว่าง Sonnet, Opus และ Haiku ตามความซับซ้อนของงาน', style='List Bullet')
doc.add_paragraph('การดำเนินการกับไฟล์: อ่าน แก้ไข และเขียนไฟล์ทุกประเภทอย่างมีประสิทธิภาพ', style='List Bullet')
doc.add_paragraph('การผสานรวมเว็บ: ค้นหาเว็บและดึงเนื้อหาจาก URL', style='List Bullet')
doc.add_paragraph('คำสั่ง Bash: รันคำสั่งเทอร์มินัลสำหรับการดำเนินการระบบ', style='List Bullet')

# Section 3
doc.add_heading('3. Claude Code ช่วยอะไรได้บ้าง', level=1)

doc.add_heading('เนื้อหาและการเขียน', level=2)
doc.add_paragraph('ร่าง แก้ไข และจัดรูปแบบเอกสาร (รายงาน, บทความ, คู่มือ)', style='List Bullet')
doc.add_paragraph('สร้างเนื้อหาที่มีโครงสร้าง (ตาราง, รายการ, โครงร่าง)', style='List Bullet')
doc.add_paragraph('แปลงระหว่างรูปแบบต่างๆ (Markdown, ข้อความธรรมดา, ข้อมูลที่มีโครงสร้าง)', style='List Bullet')
doc.add_paragraph('ตรวจทานและปรับปรุงคุณภาพการเขียน', style='List Bullet')

doc.add_heading('ข้อมูลและการวิเคราะห์', level=2)
doc.add_paragraph('ประมวลผลและแปลงไฟล์ข้อมูล (CSV, JSON, XML)', style='List Bullet')
doc.add_paragraph('แยกข้อมูลจากไฟล์ข้อความขนาดใหญ่', style='List Bullet')
doc.add_paragraph('สร้างรายงานและสรุปจากข้อมูล', style='List Bullet')
doc.add_paragraph('ค้นหาและกรองเนื้อหาในไฟล์', style='List Bullet')

doc.add_heading('การค้นคว้าและการเรียนรู้', level=2)
doc.add_paragraph('ค้นหาเว็บสำหรับข้อมูลปัจจุบัน', style='List Bullet')
doc.add_paragraph('สำรวจและทำความเข้าใจโครงสร้างไฟล์', style='List Bullet')
doc.add_paragraph('สรุปเอกสารและบทความ', style='List Bullet')
doc.add_paragraph('ตอบคำถามเกี่ยวกับหัวข้อใดก็ได้ด้วยการค้นคว้า', style='List Bullet')

doc.add_heading('ระบบอัตโนมัติและการเพิ่มประสิทธิภาพ', level=2)
doc.add_paragraph('เปลี่ยนชื่อหรือจัดระเบียบไฟล์เป็นชุด', style='List Bullet')
doc.add_paragraph('รันคำสั่งและสคริปต์ในเชลล์', style='List Bullet')
doc.add_paragraph('สร้างเทมเพลตและเวิร์กโฟลว์ที่ใช้ซ้ำได้', style='List Bullet')
doc.add_paragraph('ทำงานไฟล์ที่ซ้ำซากแบบอัตโนมัติ', style='List Bullet')

doc.add_heading('การพัฒนาซอฟต์แวร์', level=2)
doc.add_paragraph('เขียน แก้ไขข้อบกพร่อง และปรับปรุงโค้ด', style='List Bullet')
doc.add_paragraph('การดำเนินการ Git และ pull requests', style='List Bullet')
doc.add_paragraph('การสร้างการทดสอบและตรวจสอบโค้ด', style='List Bullet')
doc.add_paragraph('สำรวจและทำความเข้าใจ codebase', style='List Bullet')

# Section 4
doc.add_heading('4. ความสามารถขั้นสูง', level=1)
doc.add_paragraph('Subagents: มอบหมายงานเฉพาะทาง (การสำรวจ, การค้นคว้า, การวางแผน)', style='List Bullet')
doc.add_paragraph('Hooks: ทำงานอัตโนมัติเมื่อเกิดเหตุการณ์ (เช่น การตรวจสอบก่อนการดำเนินการกับไฟล์)', style='List Bullet')
doc.add_paragraph('การผสานรวม MCP: เชื่อมต่อกับเครื่องมือและแหล่งข้อมูลภายนอก', style='List Bullet')
doc.add_paragraph('Plugins & Skills: ขยายฟังก์ชันสำหรับโดเมนเฉพาะ (PDF, Excel ฯลฯ)', style='List Bullet')
doc.add_paragraph('การประมวลผลแบบขนาน: รันงานอิสระหลายงานพร้อมกัน', style='List Bullet')

# Section 5
doc.add_heading('5. ตัวเลือกการผสานรวม', level=1)
doc.add_paragraph('VS Code: ส่วนขยายดั้งเดิมสำหรับความช่วยเหลือในโปรแกรมแก้ไข', style='List Bullet')
doc.add_paragraph('JetBrains: การผสานรวม IntelliJ, PyCharm, WebStorm', style='List Bullet')
doc.add_paragraph('Terminal: ใช้ Claude Code โดยตรงจากบรรทัดคำสั่ง', style='List Bullet')
doc.add_paragraph('IDE ใดก็ได้: ทำงานกับโปรแกรมแก้ไขใดก็ได้ผ่านอินเทอร์เฟซบรรทัดคำสั่ง', style='List Bullet')

# Section 6
doc.add_heading('6. ทีมและองค์กร', level=1)
doc.add_paragraph('ระบบอัตโนมัติของเวิร์กโฟลว์: คำสั่งที่กำหนดเองสำหรับกระบวนการของทีม', style='List Bullet')
doc.add_paragraph('มาตรฐานเอกสาร: การจัดรูปแบบและเทมเพลตที่สอดคล้องกัน', style='List Bullet')
doc.add_paragraph('ไปป์ไลน์การประมวลผลข้อมูล: การแปลงไฟล์แบบอัตโนมัติ', style='List Bullet')
doc.add_paragraph('การจัดการความรู้: จัดระเบียบและค้นหาเอกสาร', style='List Bullet')

# Section 7
doc.add_heading('แนวทางปฏิบัติที่ดีที่สุดที่ควรเรียนรู้', level=1)
doc.add_paragraph('เริ่มต้นจากสิ่งเล็กๆ: เริ่มต้นด้วยงานง่ายๆ เช่น การอ่านไฟล์และการแก้ไขพื้นฐาน', style='List Number')
doc.add_paragraph('ใช้รายการสิ่งที่ต้องทำ: ให้ Claude วางแผนและติดตามเวิร์กโฟลว์ที่ซับซ้อนหลายขั้นตอน', style='List Number')
doc.add_paragraph('ใช้ประโยชน์จากเครื่องมือแบบขนาน: Claude สามารถรันการดำเนินการหลายอย่างพร้อมกันได้', style='List Number')
doc.add_paragraph('คำสั่งที่กำหนดเอง: สร้างทางลัดสำหรับงานที่ทำซ้ำๆ (ไม่ใช่แค่โค้ด!)', style='List Number')
doc.add_paragraph('อ่านผลลัพธ์ของเครื่องมือ: ทำความเข้าใจว่า Claude กำลังทำอะไรในแต่ละขั้นตอน', style='List Number')
doc.add_paragraph('การค้นคว้าทางเว็บ: ใช้การค้นหาเว็บสำหรับข้อมูลล่าสุด', style='List Number')
doc.add_paragraph('รูปแบบไฟล์: ใช้รูปแบบ glob เพื่อทำงานกับไฟล์หลายไฟล์พร้อมกัน', style='List Number')

# Section 8
doc.add_heading('แหล่งข้อมูล', level=1)
doc.add_paragraph('เอกสาร: https://code.claude.com/docs/', style='List Bullet')
doc.add_paragraph('คู่มือเริ่มต้นอย่างรวดเร็ว: https://code.claude.com/docs/en/quickstart.md', style='List Bullet')
doc.add_paragraph('เวิร์กโฟลว์ทั่วไป: https://code.claude.com/docs/en/common-workflows.md', style='List Bullet')
doc.add_paragraph('รายงานปัญหา: https://github.com/anthropics/claude-code/issues', style='List Bullet')

# Section 9
doc.add_heading('ขั้นตอนต่อไป', level=1)
doc.add_paragraph('เลือกพื้นที่ที่จะสำรวจ:')
doc.add_paragraph('การตั้งค่าคำสั่งแบบสแลชที่กำหนดเองสำหรับเวิร์กโฟลว์ของคุณ', style='List Bullet')
doc.add_paragraph('การกำหนดค่า hooks สำหรับระบบอัตโนมัติ', style='List Bullet')
doc.add_paragraph('การติดตั้งเซิร์ฟเวอร์ MCP เพื่อขยายความสามารถ', style='List Bullet')
doc.add_paragraph('การตั้งค่าการผสานรวม IDE', style='List Bullet')
doc.add_paragraph('เทมเพลตเอกสารและเวิร์กโฟลว์เนื้อหา', style='List Bullet')
doc.add_paragraph('การประมวลผลข้อมูลและระบบอัตโนมัติของไฟล์', style='List Bullet')
doc.add_paragraph('เทคนิคการค้นคว้าและรวบรวมข้อมูล', style='List Bullet')
doc.add_paragraph('แนวทางปฏิบัติที่ดีที่สุดสำหรับกรณีการใช้งานเฉพาะของคุณ', style='List Bullet')

# Save the document
doc.save(r'C:\Users\saich\Documents\Claude Code Learning\mastering-claude-code-th.docx')
print("Document created successfully!")
