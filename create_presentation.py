from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

# Create a presentation object
prs = Presentation()
prs.slide_width = Inches(10)
prs.slide_height = Inches(7.5)

def add_title_slide(prs, title, subtitle):
    """Add a title slide"""
    slide_layout = prs.slide_layouts[6]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)

    # Add title
    left = Inches(0.5)
    top = Inches(2)
    width = Inches(9)
    height = Inches(1.5)
    title_box = slide.shapes.add_textbox(left, top, width, height)
    title_frame = title_box.text_frame
    title_frame.text = title
    title_p = title_frame.paragraphs[0]
    title_p.font.size = Pt(44)
    title_p.font.bold = True
    title_p.font.color.rgb = RGBColor(0, 51, 102)
    title_p.alignment = PP_ALIGN.CENTER

    # Add subtitle
    left = Inches(0.5)
    top = Inches(4)
    width = Inches(9)
    height = Inches(2)
    subtitle_box = slide.shapes.add_textbox(left, top, width, height)
    subtitle_frame = subtitle_box.text_frame
    subtitle_frame.text = subtitle
    subtitle_p = subtitle_frame.paragraphs[0]
    subtitle_p.font.size = Pt(18)
    subtitle_p.font.color.rgb = RGBColor(0, 0, 0)
    subtitle_p.alignment = PP_ALIGN.CENTER

    return slide

def add_content_slide(prs, title, content_lines):
    """Add a content slide with title and bullet points"""
    slide_layout = prs.slide_layouts[6]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)

    # Add title
    left = Inches(0.5)
    top = Inches(0.3)
    width = Inches(9)
    height = Inches(0.8)
    title_box = slide.shapes.add_textbox(left, top, width, height)
    title_frame = title_box.text_frame
    title_frame.text = title
    title_p = title_frame.paragraphs[0]
    title_p.font.size = Pt(32)
    title_p.font.bold = True
    title_p.font.color.rgb = RGBColor(0, 51, 102)

    # Add content
    left = Inches(0.5)
    top = Inches(1.3)
    width = Inches(9)
    height = Inches(5.7)
    content_box = slide.shapes.add_textbox(left, top, width, height)
    text_frame = content_box.text_frame
    text_frame.word_wrap = True

    for i, line in enumerate(content_lines):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()

        # Determine indentation level
        indent_level = 0
        clean_line = line
        if line.startswith('    '):
            indent_level = 2
            clean_line = line[4:]
        elif line.startswith('  '):
            indent_level = 1
            clean_line = line[2:]

        p.text = clean_line
        p.level = indent_level
        p.font.size = Pt(14) if indent_level == 0 else Pt(12)
        p.font.color.rgb = RGBColor(0, 0, 0)
        p.space_after = Pt(8)

    return slide

# Slide 1: Title Slide
add_title_slide(
    prs,
    "RetailCo Sales Analytics & Strategic Insights\nDashboard Assessment-4",
    "Presenter: Savio Gonsalves-57958\nCourse: ICT-702 Business Analytics & Visualization\nInstitution: Victoria Institute of Technology"
)

# Slide 2: Executive Summary
add_content_slide(prs, "Executive Summary", [
    "The Challenge:",
    "  To solve RetailCo's promotional optimization challenge and address inconsistent results from promotional activities.",
    "",
    "The Data:",
    "  An analysis of three years (2010-2012) of sales information from 45 stores.",
    "",
    "The Solution:",
    "  A comprehensive exploratory data analysis (EDA) and a user-friendly, interactive Power BI dashboard.",
    "",
    "Key Findings:",
    "  • Store Type A and Department 92.0 are the most successful performers, especially during major holiday periods.",
    "  • Targeted promotions combined with optimized inventory management create the most powerful business effects."
])

# Slide 3: Project Introduction & Objectives
add_content_slide(prs, "Project Introduction & Objectives", [
    "The Problem:",
    "  RetailCo experiences inconsistent performance from its promotional investments. The most significant performance changes occur during critical, revenue-generating holiday seasons.",
    "",
    "Project Objectives:",
    "  • Analyze historical sales data to identify high-performing and weak market areas.",
    "  • Analyze how seasonal events (like holidays) impact weekly sales to improve inventory planning and promotional timing.",
    "  • Deliver an interactive Power BI dashboard to allow non-technical stakeholders to explore sales trends.",
    "  • Measure the business impact of findings to support future decisions on investment, staffing, and stock allocation."
])

# Slide 4: Methodology
add_content_slide(prs, "Methodology", [
    "Data Collection & Integration:",
    "  • Used internal sales data, including store achievements, department sales, and promotional adjustments.",
    "  • Data was cleaned and preprocessed (e.g., missing value treatment, date format conversion).",
    "",
    "Analytical Tools:",
    "  • Microsoft Excel: Used for preliminary data exploration, cleaning, and merging.",
    "  • Power BI: Used to build the user-friendly, interactive dashboard.",
    "",
    "Analytical Techniques:",
    "  • Sales performance was analyzed using KPIs, bar charts, pie charts, and line graphs.",
    "  • This identified total revenue trends, holiday impact, and performance by department and store type."
])

# Slide 5: Key Assumptions & Limitations
add_content_slide(prs, "Key Assumptions & Limitations", [
    "Assumption: 20% Profit Margin",
    "  An \"Estimated Profit\" was calculated using a standard 20% margin because actual cost data was missing.",
    "",
    "",
    "Limitation: No Customer Data",
    "  • The dataset did not include customer-related data (e.g., age, gender, behavior).",
    "  • This restricts any analysis for customer segmentation or personalization."
])

# Slide 6: The RetailCo Sales Dashboard (2010–2012)
add_content_slide(prs, "The RetailCo Sales Dashboard (2010–2012)", [
    "This Power BI dashboard provides a centralized, dynamic view of RetailCo's sales performance.",
    "",
    "It includes dynamic slicers that allow stakeholders to filter data by year, department, or holiday status to gain granular insights."
])

# Slide 7: Dashboard Insights: Key Performance Indicators (KPIs)
add_content_slide(prs, "Dashboard Insights: Key Performance Indicators (KPIs)", [
    "Total Sales (2010-2012): $6.23 Billion",
    "  This reflects a strong financial scale and market reach across the 45-store network.",
    "",
    "Total Orders: 392,000",
    "  This figure represents weekly transactional entries, not individual customer orders, resulting in an estimated average order value of ~$15.9K per entry.",
    "",
    "Estimated Profit: $1.25 Billion",
    "  Based on the 20% margin assumption, this provides a reliable benchmark for evaluating overall profitability."
])

# Slide 8: Dashboard Insights: Sales Over Time (Line Chart)
add_content_slide(prs, "Dashboard Insights: Sales Over Time", [
    "Clear Holiday Spikes:",
    "  The business sees distinct sales peaks during holiday seasons.",
    "  • Dec 2010 Peak: $80.9M",
    "  • Dec 2011 Peak: $77.0M",
    "",
    "Stable Baseline:",
    "  Regular, non-holiday weeks show consistent sales around $40M to $50M.",
    "",
    "The Holiday Uplift:",
    "  • On average, sales during holiday weeks are 7.6% higher than non-holiday periods.",
    "  • In-depth analysis shows specific departments can see uplifts of 10% to over 25%, with some even surpassing 40%."
])

# Slide 9: Dashboard Insights: Performance by Category
add_content_slide(prs, "Dashboard Insights: Performance by Category", [
    "Top Performing Departments (Bar Chart):",
    "  • #1: Dept 92: $448.2M in sales, highlighting its dominance.",
    "  • #2: Dept 95: ~$419M",
    "  • #3: Dept 38: ~$368M",
    "  • Underperformers: Depts 10 and 81 (under $150M) require performance reviews.",
    "",
    "Performance by Store Type (Pie Chart):",
    "  • Type A: 64.31% of total sales (~$4.01B). This type is the critical driver of company performance.",
    "  • Type B: 29.64% of total sales.",
    "  • Type C: 6.05% of total sales."
])

# Slide 10: Business Impact Valuation
add_content_slide(prs, "Business Impact Valuation", [
    "Identified Imbalance:",
    "  The analysis confirms a significant performance imbalance, with Store Type A contributing over 60% of total revenue.",
    "",
    "Prioritize Type A:",
    "  Expansion plans, inventory stocking, and marketing efforts should be prioritized for Store Type A to secure market share and improve profitability.",
    "",
    "Strategic Planning:",
    "  • Promotions: The steady dominance of Department 92 can be used to direct future promotional strategies.",
    "  • Logistics & Staffing: Holiday performance insights support strategic decisions on advertising schedules, supply chain modifications, and staffing levels."
])

# Slide 11: Key Recommendations
add_content_slide(prs, "Key Recommendations", [
    "• Capitalize on Holiday Peaks:",
    "    Increase stock levels and workforce during peak holiday periods to maximize sales potential.",
    "",
    "• Focus on Winners:",
    "    Prioritize investments and promotions in the highest-performing areas: Store Type A and Department 92.",
    "",
    "• Analyze Underperformers:",
    "    Apply similar successful strategies to underperforming stores and departments to analyze their specific challenges.",
    "",
    "• Invest in Future Analytics:",
    "    Develop predictive models for more precise inventory management and to better measure campaign effectiveness."
])

# Slide 12: Ethical Considerations
add_content_slide(prs, "Ethical Considerations", [
    "• Data Privacy:",
    "    Real-world applications of this analysis must adhere to privacy restrictions like Australia's Privacy Act and the GDPR.",
    "",
    "• Algorithmic Bias:",
    "    Relying solely on historical sales data risks negatively impacting underperforming stores if external factors (e.g., local economy) are not considered.",
    "",
    "• Transparency & Human Impact:",
    "    The dashboard must be transparent for all users. Analytics-driven decisions regarding resource allocation can impact staff and customers, requiring a balance between business objectives and fairness."
])

# Slide 13: Conclusion
add_content_slide(prs, "Conclusion", [
    "This project successfully converted complex retail sales data into relevant, actionable insights using a user-friendly dashboard.",
    "",
    "RetailCo can now make more informed, evidence-based decisions by understanding the critical connections between store types, departmental performance, and seasonal trends.",
    "",
    "Implementing these recommendations provides RetailCo with the tools to adapt proactively, improve customer service, and boost overall financial performance."
])

# Slide 14: Thank You
add_title_slide(
    prs,
    "Thank You",
    "Questions?"
)

# Save the presentation
prs.save('RetailCo_Sales_Analytics_Presentation.pptx')
print("Presentation created successfully: RetailCo_Sales_Analytics_Presentation.pptx")
