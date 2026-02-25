#!/usr/bin/env python3
"""
Update the Local Government Guide to Green Star Communities from PILOT (v1) to v2.

This script modifies the Word document to reflect the Green Star Communities v2
framework based on the v2 Submission Guidelines (February 2025).
"""

from docx import Document
from docx.shared import Pt
import copy
import re

INPUT_FILE = '/home/user/gscgov/Local Govenment Guide Green Star Communities_Draft 160912.docx'
OUTPUT_FILE = '/home/user/gscgov/Local Government Guide Green Star Communities v2.docx'

doc = Document(INPUT_FILE)

# =============================================================================
# Helper: replace text in a paragraph while preserving formatting
# =============================================================================

def replace_in_paragraph(paragraph, old_text, new_text):
    """Replace text in paragraph preserving run formatting where possible."""
    full_text = paragraph.text
    if old_text not in full_text:
        return False

    # Simple case: text is in a single run
    for run in paragraph.runs:
        if old_text in run.text:
            run.text = run.text.replace(old_text, new_text)
            return True

    # Complex case: text spans multiple runs - rebuild
    new_full = full_text.replace(old_text, new_text)
    if paragraph.runs:
        first_run = paragraph.runs[0]
        for run in paragraph.runs[1:]:
            run.text = ''
        first_run.text = new_full
    return True


def set_paragraph_text(paragraph, new_text):
    """Set paragraph text preserving the style of the first run."""
    if paragraph.runs:
        first_run = paragraph.runs[0]
        for run in paragraph.runs[1:]:
            run.text = ''
        first_run.text = new_text
    else:
        paragraph.text = new_text


# =============================================================================
# 1. Update cover title
# =============================================================================
for p in doc.paragraphs:
    if 'Local Government Guide' in p.text and 'Green Star' in p.text:
        set_paragraph_text(p, 'Local Government Guide to\nGreen Star Communities v2')
        break

# =============================================================================
# 2. Update draft date
# =============================================================================
for p in doc.paragraphs:
    if '[DRAFT 15 September 2012]' in p.text:
        set_paragraph_text(p, 'Updated February 2025')
        break

# =============================================================================
# 3. Update Introduction section
# =============================================================================
for i, p in enumerate(doc.paragraphs):
    if 'GBCA) has released the Green Star' in p.text and 'PILOT' in p.text:
        set_paragraph_text(p,
            'The Green Building Council of Australia (GBCA) has released Green Star Communities v2, '
            'a comprehensive rating tool designed to guide the planning, design and delivery of master '
            'planned precincts and communities. Green Star Communities v2 responds to the evolving needs '
            'of the built environment by promoting healthy, resilient and thriving places for people to '
            'live, work, learn and connect. The GBCA believes this rating tool will provide Local Government '
            'with both a policy framework and best practice yardstick for embedding sustainability into '
            'their plan making activities.')

    if 'purpose of this Guide is to provide local government' in p.text:
        set_paragraph_text(p,
            'The purpose of this Guide is to provide local government with relevant information to '
            'encourage best practice sustainable planning outcomes. In particular, the Guide seeks to '
            'provide information on how Local Government can play a role in encouraging Green Star '
            'Communities v2 outcomes for their region, city and local communities. This Guide provides '
            'information across four elements:')


# =============================================================================
# 4. Update "About Green Star - Communities" section heading
# =============================================================================
for i, p in enumerate(doc.paragraphs):
    if p.text.strip() in ('About Green Star – Communities', 'About Green Star \u2013 Communities',
                          'About Green Star - Communities'):
        set_paragraph_text(p, 'About Green Star Communities v2')
        break

# =============================================================================
# 5. Update "background" subsection
# =============================================================================
for i, p in enumerate(doc.paragraphs):
    if p.style.name == 'Heading 2' and p.text.strip().lower() == 'background':
        set_paragraph_text(p, 'Background')
        break

for i, p in enumerate(doc.paragraphs):
    if 'After ten years of transforming' in p.text:
        set_paragraph_text(p,
            'For over two decades, the GBCA has been transforming the Australian property sector to '
            'build greener, more efficient buildings. The GBCA is now uniquely placed to expand its '
            'influence in promoting broader sustainable built environment outcomes. Green Star '
            'Communities v2 helps achieve this by promoting the development of sustainable precincts, '
            'neighbourhoods and communities. The rating tool was developed through a comprehensive '
            'engagement process with industry, including a scoping phase for the Future Focus program, '
            'a consultation phase, and a drafting phase with Expert Reference Panels and Technical '
            'Advisory Groups, reflecting over four years of engagement.')

    if 'use of rating tools to influence development outcomes' in p.text:
        set_paragraph_text(p,
            'The use of rating tools to influence development outcomes at a precinct and communities '
            'scale continues to grow globally. Green Star Communities v2 builds on this international '
            'experience and has been developed in close consultation with government and industry to '
            'respond to the defining sustainability challenges of the next decade, including climate '
            'change, health and wellbeing, biodiversity, resilience, and social inclusion.')

    if 'Pearl Community Rating System' in p.text:
        set_paragraph_text(p,
            'Green Star Communities v2 extends beyond environmental considerations to address these '
            'critical issues. Guided by eight holistic categories, the rating tool establishes a new '
            'definition of sustainable precincts to ensure our cities and communities are healthy, '
            'thriving, inclusive places for people and planet.')

    if "Acknowledging these existing national and global efforts" in p.text:
        set_paragraph_text(p,
            'Green Star Communities v2 is a versatile rating tool designed to support diverse precinct '
            'typologies and delivery models. It caters to all types of master planned precincts under '
            'development including greenfield residential developments, urban infill and brownfield '
            'developments, business parks, campuses, airports and industrial parks.')

    if 'Fundamentally, the Green Star' in p.text and 'National Framework' in p.text:
        set_paragraph_text(p,
            'Green Star Communities v2 sets a pathway to decarbonise our built environment well in '
            'advance of 2050 through its Climate Positive Pathway. The rating tool also introduces a '
            'Nature Positive Pathway to safeguard ecosystems and enhance biodiversity. It introduces '
            'a flexible, ongoing certification process that allows users to demonstrate both their '
            'design commitments and delivered outcomes.')


# =============================================================================
# 6. Update "the National Framework" subsection -> "The v2 Framework"
# =============================================================================
for i, p in enumerate(doc.paragraphs):
    if p.style.name == 'Heading 2' and 'national framework' in p.text.lower():
        set_paragraph_text(p, 'The v2 Framework')
        break

for i, p in enumerate(doc.paragraphs):
    if 'Green Star Communities National Framework was developed through an extensive 18-month' in p.text:
        set_paragraph_text(p,
            'Green Star Communities v2 was developed through the Future Focus program, announced '
            'in March 2018, which set out to revise Green Star to ensure the Australian built '
            'environment met the megatrends and issues facing the industry in the next decade. '
            'Following extensive consultation, the program resulted in significant changes including '
            'a revised and expanded framework with a greater social focus, increased stringency for '
            'the highest rating, and an increased focus on reducing carbon emissions.')

    if 'vision identifies that' in p.text and 'sustainable community embodies' in p.text:
        set_paragraph_text(p,
            'The Future Focus program sets out the following objectives: recognise world leadership '
            'and maintain best practice; address climate change; focus on people\'s health, wellbeing, '
            'and human rights; respond to increased expectations; focus on outcomes and ongoing '
            'performance; and improve the user-experience and reduce cost.')

    if p.text.strip() == 'The vision is underpinned by five key principles, these are:':
        set_paragraph_text(p,
            'The rating tool is structured into eight categories that are defined by a distinct outcome:')

# Update the five principles list to eight categories
principles_updated = 0
for i, p in enumerate(doc.paragraphs):
    if p.style.name == 'List Paragraph' and p.text.strip() == 'Liveability' and principles_updated == 0:
        set_paragraph_text(p, 'Responsible \u2013 Ensures the precinct is planned, designed and constructed to a high standard')
        principles_updated += 1
    elif p.style.name == 'List Paragraph' and p.text.strip() == 'Economic' and principles_updated == 1:
        set_paragraph_text(p, 'Healthy \u2013 Promotes initiatives that improve the physical and mental health of the community')
        principles_updated += 1
    elif p.style.name == 'List Paragraph' and p.text.strip() == 'Environment' and principles_updated == 2:
        set_paragraph_text(p, 'Resilient \u2013 Strengthens the community\'s capacity to mitigate, adapt and respond to shocks and long-term stressors')
        principles_updated += 1
    elif p.style.name == 'List Paragraph' and p.text.strip() == 'Design Excellence' and principles_updated == 3:
        set_paragraph_text(p, 'Positive \u2013 Provides a pathway for precincts to minimise carbon emissions from materials and energy consumption')
        principles_updated += 1
    elif p.style.name == 'List Paragraph' and p.text.strip() == 'Leadership and Governance' and principles_updated == 4:
        set_paragraph_text(p, 'Places \u2013 Supports the creation of accessible, safe, and vibrant places that respect connections to Country')
        principles_updated += 1
        break

# Update the objectives list items to remaining categories
objectives_section_found = False
for i, p in enumerate(doc.paragraphs):
    if 'The objectives of the framework are to:' in p.text:
        set_paragraph_text(p, '')
        objectives_section_found = True
        continue

    if objectives_section_found and p.style.name == 'List Paragraph':
        if 'national consistency' in p.text.lower():
            set_paragraph_text(p, 'People \u2013 Embraces the diversity of people, experiences and perspectives that contribute to the community')
        elif 'innovation and excellence' in p.text.lower():
            set_paragraph_text(p, 'Nature \u2013 Safeguards ecosystems by protecting, restoring and enhancing nature')
        elif 'integration' in p.text.lower() and 'spectrum' in p.text.lower():
            set_paragraph_text(p, 'Leadership \u2013 Recognises projects that set a strategic direction, build a vision for industry, or enhance the industry\'s capacity to innovate')
        elif 'stakeholder engagement' in p.text.lower():
            set_paragraph_text(p, '')
        elif 'assessment and evaluation' in p.text.lower():
            set_paragraph_text(p, '')
            objectives_section_found = False

# Update the paragraph about the framework being used
for i, p in enumerate(doc.paragraphs):
    if 'Green Star - Communities National Framework' in p.text and 'being used for many purposes' in p.text:
        set_paragraph_text(p,
            'Green Star Communities v2 awards three levels of certification: 4 Star (Best Practice), '
            '5 Star (Australian Excellence), and 6 Star (World Leadership). There is a total of 100 '
            'points available within the rating tool, excluding additional points available through '
            'Leadership category credits. Projects can also achieve a Green Star Masterplanned '
            'assessment, which reflects the sustainability goals of their plans for development.')

    if 'Communities National Framework can be downloaded' in p.text:
        set_paragraph_text(p,
            'More information about Green Star Communities v2 is available from the GBCA website at '
            'www.gbca.org.au.')


# =============================================================================
# 7. Update "the pilot rating tool" subsection -> "The Rating Tool"
# =============================================================================
for i, p in enumerate(doc.paragraphs):
    if p.style.name == 'Heading 2' and 'pilot rating tool' in p.text.lower():
        set_paragraph_text(p, 'The Rating Tool')
        break

for i, p in enumerate(doc.paragraphs):
    if 'PILOT' in p.text and 'released in June 2012' in p.text:
        set_paragraph_text(p,
            'Green Star Communities v2 is a comprehensive rating tool for the planning, design and '
            'delivery of master planned precincts and communities. Released in February 2025, it is '
            'an independent, national, voluntary rating tool that drives the development of more '
            'sustainable, productive and liveable Australian communities.')

    if 'rating tool was developed by the GBCA in close collaboration' in p.text:
        set_paragraph_text(p,
            'The rating tool was developed by the GBCA through the Future Focus program in close '
            'collaboration with the market, including all three tiers of government, public and private '
            'sector developers, professional services providers, academia and other industry stakeholder '
            'groups. Over four years of engagement informed the development of the tool.')

    if 'Communities PILOT rating tool contains 38 credits' in p.text or \
       'PILOT rating tool contains 38 credits' in p.text:
        set_paragraph_text(p,
            'Green Star Communities v2 contains 47 credits across eight sustainability categories '
            'for the planning, design and delivery of sustainable communities. The rating tool assesses '
            'the sustainability performance of projects\' planning, design and construction outcomes '
            'against the following categories:')

# Update the old category list
categories_updated = 0
for i, p in enumerate(doc.paragraphs):
    if p.style.name == 'List Paragraph' and p.text.strip() == 'Governance;' and categories_updated == 0:
        set_paragraph_text(p, 'Responsible;')
        categories_updated += 1
    elif p.style.name == 'List Paragraph' and p.text.strip() == 'Design;' and categories_updated == 1:
        set_paragraph_text(p, 'Healthy;')
        categories_updated += 1
    elif p.style.name == 'List Paragraph' and p.text.strip() == 'Liveability;' and categories_updated == 2:
        set_paragraph_text(p, 'Resilient;')
        categories_updated += 1
    elif p.style.name == 'List Paragraph' and p.text.strip() == 'Economic Prosperity;' and categories_updated == 3:
        set_paragraph_text(p, 'Positive;')
        categories_updated += 1
    elif p.style.name == 'List Paragraph' and p.text.strip() == 'Environment; and' and categories_updated == 4:
        set_paragraph_text(p, 'Places;')
        categories_updated += 1
    elif p.style.name == 'List Paragraph' and p.text.strip() == 'Innovation.' and categories_updated == 5:
        set_paragraph_text(p, 'People;\nNature; and\nLeadership.')
        categories_updated += 1
        break

# Update the assessment panel paragraph
for i, p in enumerate(doc.paragraphs):
    if 'independent assessment panel awards points' in p.text:
        set_paragraph_text(p,
            'An independent third-party Certified Assessor assesses the project submission against '
            'the credit criteria. Each credit recognises up to three performance levels: Minimum '
            'Expectation (mandatory, no points), Credit Achievement (earns points), and Exceptional '
            'Performance (earns maximum points). A Green Star rating is subsequently determined based '
            'on total points and meeting all Minimum Expectations, the Climate Positive Pathway and '
            'Nature Positive Pathway requirements.')


# =============================================================================
# 8. Update "the opportunity for local government" subsection
# =============================================================================
for i, p in enumerate(doc.paragraphs):
    if 'PILOT rating tool presents a unique opportunity for Local Government' in p.text:
        set_paragraph_text(p,
            'Green Star Communities v2 presents a unique opportunity for Local Government, by defining '
            'best practice criteria for planning sustainable communities. The 47 credits within the '
            'rating tool are national and voluntary, developed by government and industry in partnership. '
            'The criteria have been benchmarked against international best practice and address critical '
            'contemporary issues including climate resilience, social inclusion, First Nations engagement, '
            'biodiversity, and affordable housing.')

    if 'These criteria provide a yardstick for local Government, to assess their own' in p.text:
        set_paragraph_text(p,
            'These criteria provide a yardstick for local government to assess their own plan making '
            'activities, as well as those by the private sector. Green Star Communities v2 provides '
            'a comprehensive framework for local government to assess the planning, design and '
            'construction of development within their local jurisdiction.')

    if 'following sections of this Guide provide detailed guidance on how local Government can embrace' in p.text:
        set_paragraph_text(p,
            'The following sections of this Guide provide detailed guidance on how local government can '
            'embrace the criteria within the Green Star Communities v2 rating tool, and provide the '
            'basis for achieving the outcomes the rating tool aspires to promote.')


# =============================================================================
# 9. Update "Leading by Example" section
# =============================================================================
for i, p in enumerate(doc.paragraphs):
    if 'consider reviewing the Green Star - Communities National Framework and PILOT rating tool' in p.text:
        set_paragraph_text(p,
            'When drafting a policy statement, consider reviewing the Green Star Communities v2 '
            'rating tool to ensure that the statement addresses all relevant areas of sustainable '
            'practice, or use specific achievement thresholds from the Minimum Expectations and '
            'credit criteria.')

    if 'Green Star - Communities can be an effective discussion starter' in p.text:
        set_paragraph_text(p,
            'It is also vital to engage in an ongoing conversation about sustainability goals with key '
            'stakeholders, including council members and planners, business owners, and community '
            'members. Green Star Communities v2 can be an effective discussion starter and resource '
            'during formal goal-setting exercises with stakeholders.')

    if 'PILOT rating tool includes several credits under the title' in p.text:
        set_paragraph_text(p,
            'Green Star Communities v2 includes credits across multiple categories that strongly '
            'relate to local government leadership. The Responsible category ensures high standards '
            'in planning, design and construction, while the People category embraces diversity and '
            'inclusion. The Places category supports accessible, safe and vibrant places. Together, '
            'these provide a basis for delivering sustainability leadership outcomes specific to the '
            'local jurisdiction.')


# =============================================================================
# 10. Update Specific Actions under Leading by Example
# =============================================================================
for i, p in enumerate(doc.paragraphs):
    if 'Communities National Framework to arrange the goals' in p.text:
        set_paragraph_text(p,
            'Utilise the Green Star Communities v2 framework to arrange the goals, objectives and '
            'principles within your Strategy, across the eight categories of Responsible, Healthy, '
            'Resilient, Positive, Places, People, Nature and Leadership.')

    if 'credits within the Green Star' in p.text and 'PILOT rating tool to establish specific' in p.text:
        set_paragraph_text(p,
            'Utilise the credits within the Green Star Communities v2 rating tool to establish specific '
            '(quantitative and/or qualitative) targets within your sustainability strategy, plan or policy.')

    if 'Communities National Framework to arrange the projects sustainability aspirations' in p.text:
        set_paragraph_text(p,
            'As part of key project tenders involving Local Government owned land, utilise the Green '
            'Star Communities v2 framework to arrange the project\'s sustainability aspirations. '
            'Referring to Green Star Communities v2 within the tender documents provides the industry '
            'with a clear set of sustainability categories and credits, which communicate the clear '
            'outcomes and objectives of the project at a strategic level.')

    if 'Specify the use of the Green Star' in p.text and 'PILOT rating tool as the method' in p.text:
        set_paragraph_text(p,
            'Specify the use of the Green Star Communities v2 rating tool as the method of sustainability '
            'performance for the project. Rather than seek a specific star rating (e.g., 5 Star Green Star), '
            'maintain flexibility in the tender response process and specify a rating of at least 4 Star '
            'Green Star Communities v2 (identified as \'Best Practice\'). This will encourage innovation '
            'from the private sector, knowing they have flexibility in the rating outcome and the credits '
            'by which to achieve the outcome.')

    if 'Gov-4 Engagement credit' in p.text:
        set_paragraph_text(p,
            'As a major facilitator of community and stakeholder engagement, Local Government can lead '
            'by example and undertake engagement activities in accordance with the Community Resilience '
            'credit within Green Star Communities v2. This credit identifies best practice methodologies '
            'for building the community\'s capacity to respond to shocks and stressors, including through '
            'effective stakeholder engagement.')


# =============================================================================
# 11. Update "Removing Barriers" section
# =============================================================================
for i, p in enumerate(doc.paragraphs):
    if 'support the use of the Green Star' in p.text and 'National Framework and PILOT' in p.text:
        set_paragraph_text(p,
            'One of the most meaningful ways to support the use of Green Star Communities v2 is to '
            'ensure that a local authority\'s land use zoning, codes, regulations, and policies are '
            'supportive of the rating system and its principles.')

    if 'variety of strategies identified in the Green Star' in p.text and 'can help you identify existing barriers' in p.text:
        set_paragraph_text(p,
            'The variety of strategies identified in Green Star Communities v2 can help you identify '
            'existing barriers and create new policies in harmony with the rating tool. By using this '
            'common language for interactions between stakeholders, local government and developers, '
            'the process of communicating needs and desired outcomes becomes easier. Ideally, the '
            'process would be effective to the point where council can simply ensure their regulations '
            'don\'t contradict Green Star Communities v2 and have confidence knowing that it will '
            'guide developers to the best outcomes for the whole community.')

    if 'revising zoning codes, comprehensive plans, or other action plans, the Green Star' in p.text:
        set_paragraph_text(p,
            'When revising zoning codes, comprehensive plans, or other action plans, Green Star '
            'Communities v2 provides a structure that is specific to community development. By '
            'utilising the tool for this purpose, the revisions will better align with the Green Star '
            'Communities v2 categories and credits, allowing effective comparison between what is '
            'desired and what is delivered.')

    if 'PILOT rating tool can provide a metric for assessing' in p.text or \
       ('provide a metric for assessing the performance' in p.text and 'gap analysis' in p.text):
        set_paragraph_text(p,
            'Green Star Communities v2 can provide a metric for assessing the performance of or '
            'undertaking a \'gap analysis\' of existing neighbourhoods. Local government is thus able '
            'to set a benchmark for the community and use the tool to guide further revitalisation or '
            'expansion efforts.')

    if 'Sustainable Communities or Neighbourhood Code is an ideal method' in p.text:
        set_paragraph_text(p,
            'A Sustainable Communities or Neighbourhood Code is an ideal method for promoting '
            'sustainable development outcomes on key project sites. Given that Green Star Communities '
            'v2 has been written in a language that maximises developer application, it is an ideal '
            'reference point for local government.')

    if "GBCA doesn't advocate the mandating of Green Star" in p.text:
        set_paragraph_text(p,
            'While GBCA doesn\'t advocate the mandating of Green Star as part of a development '
            'application, a simple checklist of the Green Star Communities v2 categories and credits '
            'could be a requirement which will get the industry thinking about the benefits. The benefit '
            'of this is that it will help local government to identify barriers to sustainable community '
            'development that are affecting the developers or development.')


# =============================================================================
# 12. Update Specific Actions under Removing Barriers
# =============================================================================
for i, p in enumerate(doc.paragraphs):
    if p.text.strip() == 'Incorporate Green Star \u2013 Communities into plan making':
        set_paragraph_text(p, 'Incorporate Green Star Communities v2 into plan making')

    if 'PILOT rating tool credit criteria to inspire' in p.text:
        set_paragraph_text(p,
            'Utilise the Green Star Communities v2 credit criteria to inspire your criteria, '
            'acceptable solutions and targets within your LEP, DCP, SEPP, SPP, Neighbourhood Plan, '
            'Structure Plan and Renewal Plans. This may include incorporating individual credit criteria '
            'from the rating tool, or whole categories.')

    if 'Revise zoning codes, overlays and other regulatory mechanisms to reflect Green Star' in p.text:
        set_paragraph_text(p, 'Revise zoning codes, overlays and other regulatory mechanisms to reflect Green Star Communities v2')

    if 'Align specific codes with the relevant credits' in p.text and 'Stormwater' in p.text:
        set_paragraph_text(p,
            'Align specific codes with the relevant credits from the rating tool (e.g., Stormwater Code '
            'embraces the Green Star Communities v2 criteria for Integrated Water Management)')

    if 'framework of Green Star' in p.text and 'PILOT rating tool, and references key credits' in p.text:
        set_paragraph_text(p,
            'Prepare a Code that is applicable to key development sites within the city and/or region '
            'which adopts the framework of Green Star Communities v2, and references key credits that '
            'align with other local provisions within the local government strategic plan. The sites '
            'subject to this Code would be those that demonstrate many of the attributes promoted by '
            'Green Star Communities v2. This may include close access to a range of amenities, close '
            'proximity to employment centres, education facilities and recreational facilities '
            '(including open space).')

    if p.text.strip() == 'Revise LEP, DCP, SEPP to suit Green Star \u2013 Communities or its framework':
        set_paragraph_text(p, 'Revise LEP, DCP, SEPP to suit Green Star Communities v2 or its framework')

    if p.text.strip() == 'Use Green Star \u2013 Communities as a performance metric for existing communities':
        set_paragraph_text(p, 'Use Green Star Communities v2 as a performance metric for existing communities')


# =============================================================================
# 13. Update "Providing Incentives" section
# =============================================================================
for i, p in enumerate(doc.paragraphs):
    if 'Communities developments will encourage the uptake' in p.text:
        set_paragraph_text(p,
            'Flexibility in zoning regulations, density and height bonuses allow for greater mixed '
            'use, greater returns for developers and building owners at sometimes no cost to the local '
            'authority. These types of incentives rewarded to healthy, efficient and high-performance '
            'Green Star Communities v2 developments will encourage the uptake and ultimately transform '
            'neighbourhood design.')

    if 'fee reductions for applications that develop to Green Star' in p.text and 'Communities standards' in p.text:
        set_paragraph_text(p,
            'Financial incentives could include fee reductions for applications that develop to Green '
            'Star Communities v2 standards. More proactive encouragement could be in the form of '
            'grants that have been effective in markets that might otherwise be resistant.')

    if 'Green Star Accredited Professionals (Communities)' in p.text and 'incentivise projects' in p.text:
        set_paragraph_text(p,
            'The provision of technical assistance by a local authority with staff that are Green Star '
            'Accredited Professionals is an approach that may incentivise projects which could otherwise '
            'not afford the expertise required by a Green Star project.')

    # Update the case study references to Green Star Communities v2
    if 'Green Door policy has four principles that align with the Green Star' in p.text:
        set_paragraph_text(p,
            'The Green Door policy has four principles that align with the Green Star Communities v2 rating tool:')


# =============================================================================
# 14. Update "Capacity Building" section
# =============================================================================
for i, p in enumerate(doc.paragraphs):
    if 'GBCA courses are offered to educate its members' in p.text and 'Communities rating tool' in p.text:
        set_paragraph_text(p,
            'GBCA courses are offered to educate its members, stakeholders and the broader community '
            'on the Green Star Communities v2 rating tool. Green Star Communities-specific courses are '
            'available which aid in conveying the benefits of using the rating tool and the benefits of '
            'communities that implement the requirements of the rating tool.')


# =============================================================================
# 15. Update "Moving Forward" section
# =============================================================================
for i, p in enumerate(doc.paragraphs):
    if p.style.name == 'Heading 2' and 'What elements of Green Star' in p.text:
        set_paragraph_text(p, 'What elements of Green Star Communities v2 are relevant to local government?')

    if 'table below identifies potential benefits' in p.text:
        set_paragraph_text(p,
            'The table below identifies potential benefits, opportunities and policy ideas that may be '
            'of interest to a local authority. They have been aligned against relevant Green Star '
            'Communities v2 credits.')

    if 'elements of the Green Star' in p.text and 'framework/tool' in p.text:
        set_paragraph_text(p,
            'The benefits and opportunities are not prescriptive. They are elements of the Green Star '
            'Communities v2 framework/tool that could be of interest to Local Government.')


# =============================================================================
# 16. Update the tables with new v2 credits
# =============================================================================

# Old -> New credit mapping
all_credit_mappings = {
    'LIV-2 Community Development': 'Community Resilience (Resilient)',
    'LIV-3 Healthy and Active Living': 'Healthy Communities (Healthy)',
    'LIV-4 Local Food Production': 'Healthy Communities (Healthy)',
    'LIV-5 Safe Places': 'Safe Places (Places)',
    'ECON-5 Affordability': 'Affordable Housing (People)',
    'ECON-6 Residential Incentives': 'Positive Buildings (Positive)',
    'ECON-7 Digital Economy': 'Efficient Infrastructure (Positive)',
    'ENV-3 Heat Island Effect': 'Heat Resilience (Resilient)',
    'ENV-4 Light Pollution': 'Sensitive Site Protection (Nature)',
    'ENV-5 Greenhouse Gas Emissions': 'Upfront Carbon Reduction (Positive)',
    'ENV-7 Green Buildings': 'Sustainable Buildings (Responsible)',
    'ENV-8 Potable Water Consumption': 'Water Resilience (Resilient)',
    'ENV-11 Waste Management': 'Efficient Waste Management (Responsible)',
    'Des-1 Site Location': 'Density and Amenity (Places)',
    'DES-3 Site Planning': 'Density and Amenity (Places)',
    'DES-4 Urban Design': 'Streets for People (Places)',
    'GOV-3 Sustainability Awareness': 'Industry Development (Responsible)',
    'GOV-4 Engagement': 'Community Resilience (Resilient)',
    'GOV-6 Adaptation and Resilience': 'Climate Resilience / Resilience Readiness (Resilient)',
}

# Cell content updates for table descriptions
cell_content_updates = {
    'GSAP-Communities': ('GSAP-Communities', 'Green Star Accredited Professional (Communities)'),
    'GSC promotes': ('GSC promotes', 'Green Star Communities v2 promotes'),
    'GSC rewards': ('GSC rewards', 'Green Star Communities v2 rewards'),
    'Active Transport criteria for street, speed and paths may trigger amendments to current requirements':
        ('Active Transport criteria for street, speed and paths may trigger amendments to current requirements',
         'Active Transport and Streets for People criteria may trigger amendments to current requirements'),
    'Delivered min. 20 Megabit/s':
        ('Delivered min. 20 Megabit/s internet connection and public access wifi',
         'Encourages efficient infrastructure including digital connectivity for the community'),
    'Regulations for ULOR':
        ('Regulations for ULOR and could be related',
         'Light pollution minimisation requirements align with local regulations'),
    'Helps to meet NSW Govt. Water 4 Life principles':
        ('Helps to meet NSW Govt. Water 4 Life principles',
         'Supports water resilience and integrated water management goals'),
    'Promotes PAYT':
        ('Promotes PAYT and other sustainable waste initiative',
         'Promotes sustainable waste management initiatives including waste diversion from landfill'),
    'compared to BAU development':
        ('Land value (compared to BAU development) becomes greater when smart growth principles guide planning',
         'Land value benefits when density is supported by adequate infrastructure and amenities'),
    'Green Star Communities v2 aims to be used as a method to streamline':
        ('Green Star Communities v2 aims to be used as a method to streamline the development process',
         'Green Star Communities v2 aims to be used as a method to streamline the development process'),
}

for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            cell_text = cell.text.strip()
            # Update credit names
            for old_credit, new_credit in all_credit_mappings.items():
                if old_credit in cell_text:
                    for paragraph in cell.paragraphs:
                        if old_credit in paragraph.text:
                            replace_in_paragraph(paragraph, old_credit, new_credit)

            # Update cell descriptions
            for key, (old_val, new_val) in cell_content_updates.items():
                if key in cell_text:
                    for paragraph in cell.paragraphs:
                        if old_val in paragraph.text:
                            replace_in_paragraph(paragraph, old_val, new_val)


# =============================================================================
# 17. Update "What can local government do right now?" items
# =============================================================================
for i, p in enumerate(doc.paragraphs):
    if p.text.strip() == 'Identify potential areas for new Green Star - Communities projects':
        set_paragraph_text(p, 'Identify potential areas for new Green Star Communities v2 projects')
    if 'Catalyse sustainable projects/Green Star - Communities projects' in p.text:
        set_paragraph_text(p, 'Catalyse sustainable projects/Green Star Communities v2 projects.')


# =============================================================================
# 18. Update Education section
# =============================================================================
for i, p in enumerate(doc.paragraphs):
    if p.style.name == 'Heading 2' and 'Education for Green Star' in p.text:
        set_paragraph_text(p, 'Education for Green Star Communities v2')

    if 'education team at the GBCA has structured a course introducing the Green Star Communities tool' in p.text:
        set_paragraph_text(p,
            'The education team at the GBCA offers training courses on Green Star Communities v2 '
            'including the Green Star Training Course, which is the first step towards becoming a '
            'Green Star Accredited Professional. GBCA\'s continuing professional development (CPD) '
            'program supports practitioners with vital knowledge on the implementation of Green Star '
            'tools.')

    if 'Other GBCA courses' in p.text and 'benefits for local government' in p.text:
        set_paragraph_text(p,
            'Other GBCA courses and resources available to local government:')

    if p.text.strip() == 'Green Star for Local Government & Green Star for Government':
        set_paragraph_text(p, 'Green Star Training Course and CPD program')

    if p.text.strip() == 'Innovation and other master classes':
        set_paragraph_text(p, 'Specialist courses and master classes')

    if 'Green guide to government' in p.text and 'accessible online' in p.text:
        set_paragraph_text(p, 'Green Star resources accessible online:')

    if 'GSAP' in p.text and 'Communities' in p.text and 'benefit of employing' in p.text:
        set_paragraph_text(p,
            'Green Star Accredited Professional (Communities) \u2013 benefit of employing or having '
            'employees as Green Star Communities Accredited Professionals')

    if 'Discounts for local government bodies' in p.text:
        set_paragraph_text(p, 'Training opportunities for local government bodies')


# =============================================================================
# 19. Update Further Information section
# =============================================================================
for i, p in enumerate(doc.paragraphs):
    if p.text.strip() == 'Adam Beck':
        set_paragraph_text(p, 'Green Building Council of Australia')
    if 'Executive Director Market Development' in p.text:
        set_paragraph_text(p, 'Market Engagement Team')
    if '0410 506 043' in p.text or 'adam.beck@gbca.org.au' in p.text:
        set_paragraph_text(p, 'www.gbca.org.au | info@gbca.org.au')


# =============================================================================
# 20. Global find-and-replace for remaining references
# =============================================================================
global_replacements = [
    ('Green Star \u2013 Communities PILOT', 'Green Star Communities v2'),
    ('Green Star - Communities PILOT', 'Green Star Communities v2'),
    ('Green Star \u2013 Communities', 'Green Star Communities v2'),
    ('Green Star - Communities', 'Green Star Communities v2'),
    ('the PILOT rating tool', 'the v2 rating tool'),
    ('PILOT rating tool', 'v2 rating tool'),
    ('PILOT tool', 'v2 rating tool'),
    ('38 credits across five sustainability categories (plus innovation)', '47 credits across eight sustainability categories'),
    ('38 credits', '47 credits'),
    ('38 criteria', '47 credits'),
    ('five sustainability categories (plus innovation)', 'eight sustainability categories'),
    ('five sustainability categories', 'eight sustainability categories'),
    ('five categories', 'eight categories'),
    ('National Framework', 'v2 framework'),
]

for p in doc.paragraphs:
    for old, new in global_replacements:
        if old in p.text:
            replace_in_paragraph(p, old, new)

# Also update in tables
for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                for old, new in global_replacements:
                    if old in paragraph.text:
                        replace_in_paragraph(paragraph, old, new)

# Update list paragraphs referencing old tool in case studies
for i, p in enumerate(doc.paragraphs):
    if p.style.name == 'List Paragraph':
        for old, new in global_replacements:
            if old in p.text:
                replace_in_paragraph(p, old, new)


# =============================================================================
# 21. Fix double-v2 references (Green Star Communities v2 v2)
# =============================================================================
def fix_double_v2(text):
    while 'Communities v2 v2' in text:
        text = text.replace('Communities v2 v2', 'Communities v2')
    return text

for p in doc.paragraphs:
    if 'Communities v2 v2' in p.text:
        if p.runs:
            for run in p.runs:
                run.text = fix_double_v2(run.text)
            # If still present (spans runs), rebuild
            if 'Communities v2 v2' in p.text:
                new_text = fix_double_v2(p.text)
                set_paragraph_text(p, new_text)

for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                if 'Communities v2 v2' in paragraph.text:
                    if paragraph.runs:
                        for run in paragraph.runs:
                            run.text = fix_double_v2(run.text)
                        if 'Communities v2 v2' in paragraph.text:
                            new_text = fix_double_v2(paragraph.text)
                            set_paragraph_text(paragraph, new_text)

# Also fix "v2 v2 framework" -> "v2 framework"
for p in doc.paragraphs:
    if 'v2 v2' in p.text:
        replace_in_paragraph(p, 'v2 v2', 'v2')

for table in doc.tables:
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                if 'v2 v2' in paragraph.text:
                    replace_in_paragraph(paragraph, 'v2 v2', 'v2')


# =============================================================================
# Save the updated document
# =============================================================================
doc.save(OUTPUT_FILE)
print(f"Updated document saved to: {OUTPUT_FILE}")
print("Done!")
