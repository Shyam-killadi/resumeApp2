from flask import Flask, render_template, request, send_file
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import os

app = Flask(__name__)

def extract_skills(jd_text: str):
    skills = {
        "Programming Languages": [],
        "Web & Scripting": [],
        "Databases": [],
        "Cloud Platforms": [],
        "Tools": [],
        "Analytics Tools": [],
        "Concepts": [],
        "Operating Systems": [],
        "Soft Skills": [],
        "Certifications & Others": []
    }

    jd_text = jd_text.lower()

    # Programming Languages
    if "python" in jd_text: skills["Programming Languages"].append("Python")
    if "java" in jd_text: skills["Programming Languages"].append("Java")
    if "c++" in jd_text: skills["Programming Languages"].append("C++")
    if "c " in jd_text or jd_text.startswith("c,") or " c," in jd_text: skills["Programming Languages"].append("C")
    if "c#" in jd_text: skills["Programming Languages"].append("C#")
    if "javascript" in jd_text: skills["Programming Languages"].append("JavaScript")
    if "typescript" in jd_text: skills["Programming Languages"].append("TypeScript")
    if "kotlin" in jd_text: skills["Programming Languages"].append("Kotlin")
    if "go " in jd_text or "golang" in jd_text: skills["Programming Languages"].append("Go")
    if "ruby" in jd_text: skills["Programming Languages"].append("Ruby")
    if "swift" in jd_text: skills["Programming Languages"].append("Swift")
    if "php" in jd_text: skills["Programming Languages"].append("PHP")
    if "scala" in jd_text: skills["Programming Languages"].append("Scala")
    if "r language" in jd_text or "r programming" in jd_text: skills["Programming Languages"].append("R")
    if "sql" in jd_text: skills["Programming Languages"].append("SQL")

    # Web & Scripting
    if "html" in jd_text: skills["Web & Scripting"].append("HTML5")
    if "css" in jd_text: skills["Web & Scripting"].append("CSS")
    if "react" in jd_text: skills["Web & Scripting"].append("React.js")
    if "redux" in jd_text: skills["Web & Scripting"].append("Redux")
    if "angular" in jd_text: skills["Web & Scripting"].append("Angular")
    if "vue" in jd_text: skills["Web & Scripting"].append("Vue.js")
    if "node" in jd_text: skills["Web & Scripting"].append("Node.js")
    if "express" in jd_text: skills["Web & Scripting"].append("Express.js")
    if "django" in jd_text: skills["Web & Scripting"].append("Django")
    if "flask" in jd_text: skills["Web & Scripting"].append("Flask")
    if "spring boot" in jd_text: skills["Web & Scripting"].append("Spring Boot")
    if "bootstrap" in jd_text: skills["Web & Scripting"].append("Bootstrap")
    if "jquery" in jd_text: skills["Web & Scripting"].append("jQuery")
    if "bash" in jd_text or "shell" in jd_text: skills["Web & Scripting"].append("Shell Scripting")
    if "powershell" in jd_text: skills["Web & Scripting"].append("PowerShell")
    if "rest" in jd_text or "rest api" in jd_text: skills["Web & Scripting"].append("REST APIs")
    if "graphql" in jd_text: skills["Web & Scripting"].append("GraphQL")
    if "xml" in jd_text: skills["Web & Scripting"].append("XML")
    if "json" in jd_text: skills["Web & Scripting"].append("JSON")

    # Databases
    if "mongodb" in jd_text: skills["Databases"].append("MongoDB")
    if "mysql" in jd_text: skills["Databases"].append("MySQL")
    if "postgresql" in jd_text or "postgres" in jd_text: skills["Databases"].append("PostgreSQL")
    if "oracle" in jd_text: skills["Databases"].append("Oracle")
    if "firebase" in jd_text: skills["Databases"].append("Firebase")
    if "sql server" in jd_text or "microsoft sql" in jd_text: skills["Databases"].append("Microsoft SQL Server")
    if "redis" in jd_text: skills["Databases"].append("Redis")
    if "cassandra" in jd_text: skills["Databases"].append("Cassandra")
    if "elasticsearch" in jd_text: skills["Databases"].append("Elasticsearch")

    # Cloud Platforms
    if "aws" in jd_text or "amazon web services" in jd_text: skills["Cloud Platforms"].append("AWS")
    if "azure" in jd_text or "microsoft azure" in jd_text: skills["Cloud Platforms"].append("Azure")
    if "gcp" in jd_text or "google cloud" in jd_text: skills["Cloud Platforms"].append("Google Cloud")
    if "firebase" in jd_text: skills["Cloud Platforms"].append("Firebase")
    if "ibm cloud" in jd_text: skills["Cloud Platforms"].append("IBM Cloud")
    if "oracle cloud" in jd_text: skills["Cloud Platforms"].append("Oracle Cloud")
    if "heroku" in jd_text: skills["Cloud Platforms"].append("Heroku")
    if "docker" in jd_text: skills["Tools"].append("Docker")
    if "kubernetes" in jd_text: skills["Cloud Platforms"].append("Kubernetes")

    # Tools
    if "git" in jd_text: skills["Tools"].append("Git")
    if "github" in jd_text: skills["Tools"].append("GitHub")
    if "gitlab" in jd_text: skills["Tools"].append("GitLab")
    if "bitbucket" in jd_text: skills["Tools"].append("Bitbucket")
    if "jenkins" in jd_text: skills["Tools"].append("Jenkins")
    if "travis ci" in jd_text: skills["Tools"].append("Travis CI")
    if "postman" in jd_text: skills["Tools"].append("Postman")
    if "jira" in jd_text: skills["Tools"].append("JIRA")
    if "selenium" in jd_text: skills["Tools"].append("Selenium")
    if "pytest" in jd_text: skills["Tools"].append("PyTest")
    if "junit" in jd_text: skills["Tools"].append("JUnit")
    if "testng" in jd_text: skills["Tools"].append("TestNG")
    if "android studio" in jd_text: skills["Tools"].append("Android Studio")
    if "vscode" in jd_text or "visual studio code" in jd_text: skills["Tools"].append("VS Code")
    if "eclipse" in jd_text: skills["Tools"].append("Eclipse")
    if "intellij" in jd_text: skills["Tools"].append("IntelliJ IDEA")
    if "maven" in jd_text: skills["Tools"].append("Maven")
    if "gradle" in jd_text: skills["Tools"].append("Gradle")
    if "terraform" in jd_text: skills["Tools"].append("Terraform")
    if "ansible" in jd_text: skills["Tools"].append("Ansible")
    if "puppet" in jd_text: skills["Tools"].append("Puppet")
    if "chef" in jd_text: skills["Tools"].append("Chef")
    if "soapui" in jd_text: skills["Tools"].append("SoapUI")
    if "travis" in jd_text: skills["Tools"].append("Travis")

    # Analytics Tools
    if "excel" in jd_text or "ms-excel" in jd_text: skills["Analytics Tools"].append("MS Excel")
    if "power bi" in jd_text: skills["Analytics Tools"].append("Power BI")
    if "tableau" in jd_text: skills["Analytics Tools"].append("Tableau")
    if "pandas" in jd_text: skills["Analytics Tools"].append("Pandas")
    if "numpy" in jd_text: skills["Analytics Tools"].append("NumPy")
    if "matplotlib" in jd_text: skills["Analytics Tools"].append("Matplotlib")
    if "d3.js" in jd_text: skills["Analytics Tools"].append("D3.js")
    if "sas" in jd_text: skills["Analytics Tools"].append("SAS")
    if "spss" in jd_text: skills["Analytics Tools"].append("SPSS")

    # Operating Systems
    if "windows" in jd_text: skills["Operating Systems"].append("Windows")
    if "linux" in jd_text or "ubuntu" in jd_text or "debian" in jd_text: skills["Operating Systems"].append("Linux")
    if "macos" in jd_text or "mac os" in jd_text: skills["Operating Systems"].append("MacOS")
    if "unix" in jd_text: skills["Operating Systems"].append("Unix")

    # Concepts
    if "agile" in jd_text: skills["Concepts"].append("Agile")
    if "scrum" in jd_text: skills["Concepts"].append("Scrum")
    if "kanban" in jd_text: skills["Concepts"].append("Kanban")
    if "sdlc" in jd_text: skills["Concepts"].append("SDLC")
    if "ci/cd" in jd_text or "pipeline" in jd_text: skills["Concepts"].append("CI/CD")
    if "devops" in jd_text: skills["Concepts"].append("DevOps")
    if "microservices" in jd_text: skills["Concepts"].append("Microservices")
    if "restful services" in jd_text or "restful apis" in jd_text: skills["Concepts"].append("RESTful Services")
    if "object-oriented programming" in jd_text or "oops" in jd_text: skills["Concepts"].append("OOPs")
    if "data analysis" in jd_text: skills["Concepts"].append("Data Analysis")
    if "data analytics" in jd_text: skills["Concepts"].append("Data Analytics")
    if "statistics" in jd_text: skills["Concepts"].append("Statistics")
    if "nlp" in jd_text: skills["Concepts"].append("Natural Language Processing")
    if "computer vision" in jd_text: skills["Concepts"].append("Computer Vision")
    if "multi-threading" in jd_text or "multithread" in jd_text: skills["Concepts"].append("Multi-threading")
    if "etl" in jd_text or "extract transform load" in jd_text: skills["Concepts"].append("ETL Processes")
    if "pivot table" in jd_text: skills["Concepts"].append("Pivot Table")
    if "data visualization" in jd_text: skills["Concepts"].append("Data Visualization")
    if "machine learning" in jd_text: skills["Concepts"].append("Machine Learning")
    if "deep learning" in jd_text: skills["Concepts"].append("Deep Learning")
    if "cloud native" in jd_text: skills["Concepts"].append("Cloud Native")
    if "serverless" in jd_text: skills["Concepts"].append("Serverless Architecture")

    # Soft Skills
    if "communication" in jd_text: skills["Soft Skills"].append("Communication")
    if "teamwork" in jd_text: skills["Soft Skills"].append("Team Collaboration")
    if "problem solving" in jd_text: skills["Soft Skills"].append("Problem Solving")
    if "adaptability" in jd_text: skills["Soft Skills"].append("Adaptability")
    if "leadership" in jd_text: skills["Soft Skills"].append("Leadership")
    if "critical thinking" in jd_text: skills["Soft Skills"].append("Critical Thinking")
    if "time management" in jd_text: skills["Soft Skills"].append("Time Management")
    if "stakeholder management" in jd_text: skills["Soft Skills"].append("Stakeholder Management")
    if "self motivation" in jd_text: skills["Soft Skills"].append("Self-motivation")

    # Certifications & Others
    if "sap" in jd_text: skills["Certifications & Others"].append("SAP")
    if "erp" in jd_text: skills["Certifications & Others"].append("ERP Modules")
    if "excel" in jd_text or "ms office" in jd_text: skills["Certifications & Others"].append("MS Office Suite (Excel, Word, PowerPoint)")
    if "matlab" in jd_text: skills["Certifications & Others"].append("MATLAB")
    if "labview" in jd_text: skills["Certifications & Others"].append("LabVIEW")
    if "tableau" in jd_text: skills["Certifications & Others"].append("Tableau")
    if "language:" in jd_text or "english" in jd_text or "italian" in jd_text or "spanish" in jd_text: skills["Certifications & Others"].append("Foreign Language Knowledge")

    # Remove duplicates from categories
    for category in skills:
        skills[category] = list(dict.fromkeys(skills[category]))

    # Add base skills if missing
    base_skills = {
        "Programming Languages": ["Java", "Python", "SQL"],
        "Web & Scripting": ["HTML5", "CSS"],
        "Databases": ["MySQL"],
        "Cloud Platforms": ["AWS"],
        "Tools": ["Git", "VS Code", "Eclipse"],
        "Analytics Tools": ["MS Excel"],
        "Operating Systems": ["Windows", "Linux"],
        "Concepts": ["OOPs", "SDLC"],
        "Soft Skills": ["Communication", "Team Collaboration"],
        "Certifications & Others": []
    }
    for category, bases in base_skills.items():
        for base in bases:
            if base not in skills[category]:
                skills[category].append(base)

    return skills

def add_horizontal_line(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hrule = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '8')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), '000000')
    hrule.append(bottom)
    p._p.get_or_add_pPr().append(hrule)
    return p

def add_bold_heading(doc, text, size=14):
    p = doc.add_paragraph()
    run = p.add_run(text.upper())
    run.bold = True
    run.font.size = Pt(size)
    run.font.name = "Calibri"
    return p

@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        jd_text = request.form["jd"]
        extracted_skills = extract_skills(jd_text)

        doc = Document()
        font_name = "Calibri"
        body_font_size = Pt(11)

        header = doc.add_paragraph()
        header.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = header.add_run("Shyam Killadi")
        run.bold = True
        run.font.size = Pt(18)
        run.font.name = font_name

        p_contact = doc.add_paragraph()
        p_contact.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_contact.add_run("Hyderabad, India | Phone: +91 9347794400 | Email: shyamkiladi56@gmail.com\n")
        p_contact.add_run("LinkedIn: linkedin.com/in/shyam-killadi-411a48242 | GitHub: github.com/shyam9347")

        add_horizontal_line(doc)


        # Professional Summary
        add_bold_heading(doc, "Professional Summary")
        doc.add_paragraph(
            "Computer Science graduate with hands-on experience in software development, web technologies, cloud platforms, and machine learning. Proficient in Java, Python, and modern frameworks, with strong problem-solving, analytical, and collaborative skills to deliver scalable solutions."
        )
        add_horizontal_line(doc)

        # Technical Skills
        add_bold_heading(doc, "Technical Skills")
        category_order = [
            "Programming Languages", "Web & Scripting",
            "Databases", "Cloud Platforms", "Tools", "Concepts"
        ]
        for category in category_order:
            if extracted_skills[category]:
                doc.add_paragraph(f"• {category}: {', '.join(extracted_skills[category])}")

        add_horizontal_line(doc)

        # Soft Skills
        add_bold_heading(doc, "Soft Skills")
        soft_skills_list = [
            "Analytical Thinking", "Problem Solving", "Teamwork & Collaboration",
            "Adaptability"
        ]
        for skill in soft_skills_list:
            doc.add_paragraph(f"• {skill}")

        add_horizontal_line(doc)

        # Projects - dynamic first project + base projects
        projects = []
        project_found = False
        for skill_category, skill_list in extracted_skills.items():
            for skill in skill_list:
                if project_found:
                    break
                # check dynamic projects based on skill roles here, for example:
                if skill == "Python Developer" or skill == "Python":
                    projects.append({
                        "title": "Advanced Python Automation",
                        "details": [
                            "Developed advanced Python automation scripts to streamline complex workflows, reducing manual effort by 50% and enhancing overall process efficiency.",
                            "Technologies: Python, Selenium, Requests"
                        ]
                    })
                    project_found = True
                elif skill == "Java Developer" or skill == "Java":
                    projects.append({
                        "title": "Enterprise Java Application Development",
                        "details": [
                            "Developed and deployed scalable Java Spring Boot microservices capable of handling high user loads, ensuring reliability, performance, and seamless system integration.",
                            "Technologies: Java, Spring Boot, REST APIs"
                        ]
                    })
                    #project_found = True
                #elif skill == "Web Developer" or skill in ["React.js", "Node.js", "Angular", "Vue.js"]:
                    #projects.append({
                        #"title": "Full Stack Web Application",
                        #"details": [
                            #"Created responsive and performant web applications with React and Node.js.",
                            #"Technologies: React.js, Node.js, Express.js, MongoDB"
                        #]
                    #})
                    project_found = True
                elif skill == "AI Engineer" or skill in ["Machine Learning", "Deep Learning", "NLP", "Computer Vision"]:
                    projects.append({
                        "title": "Deep Crack Detection on Concrete Surfaces Using Thermal Images ",
                        "details": [
                            "Developed a CNN-based deep learning model using thermal imaging with PyTorch and TensorFlow to detect and segment concrete cracks in low-light and noisy conditions.",
                            "Technologies: Python, TensorFlow, python"
                        ]
                    })
                    project_found = True
                elif skill == "QA Engineer" or skill in ["Selenium", "TestNG", "JUnit", "PyTest"]:
                    projects.append({
                        "title": "Automated Testing Framework",
                        "details": [
                            "Developed a robust automated testing framework that streamlined the QA process, reducing manual testing efforts by 30% and improving overall product reliability.",
                            "Technologies: Selenium, JUnit, TestNG, PyTest"
                        ]
                    })
                    project_found = True
                elif skill == "Data Analyst" or skill in ["Excel", "Tableau", "Power BI", "SQL"]:
                    projects.append({
                        "title": "Business Intelligence Dashboard",
                        "details": [
                            "Built interactive business intelligence dashboards that transformed raw data into actionable insights, enabling data-driven decisions and improved performance tracking.",
                            "Technologies: MS Excel, Tableau, Power BI, SQL"
                        ]
                    })
                    project_found = True
                elif skill == "DevOps Engineer" or skill in ["Docker", "Kubernetes", "Jenkins", "CI/CD"]:
                    projects.append({
                        "title": "CI/CD Pipeline Implementation",
                        "details": [
                            "Implemented a complete CI/CD pipeline to automate build, testing, and deployment processes, significantly accelerating software delivery and improving release efficiency.",
                            "Technologies: Jenkins, Docker, Kubernetes, Git"
                        ]
                    })
                    project_found = True

        # Add 2 base projects always
        base_projects = [
            {"title": "Student Management System",
             "details": ["Built a full-stack Student Management System using React, Node.js, Express, and MongoDB with secure JWT authentication and real-time CRUD functionality.",
                         "Implemented JWT authentication and real-time CRUD operations.\n\n"]},
                         
            {"title": "Automated LinkedIn Job Application Bot",
             "details": ["Developed an AI-powered automation bot using Python, Selenium, and Gen AI to streamline multi-step LinkedIn job applications, cutting manual effort by 40%.",
                         "Reduced manual application time by 40%."]}
        ]
        projects.extend(base_projects)

        add_bold_heading(doc, "Projects")
        for project in projects:
            p = doc.add_paragraph()
            run = p.add_run(project["title"])
            run.bold = True
            run.font.size = Pt(11)
            run.font.name = "Calibri"
            for detail in project["details"]:
                detail_p = doc.add_paragraph()
                detail_p.style = 'List Bullet'
                detail_p.add_run(detail)
            doc.add_paragraph()  # blank paragraph for spacing

        add_horizontal_line(doc)

        # Certifications
        add_bold_heading(doc, "Certifications")
        certifications = [
            " Python",
            " C++",
            " Networking",
            " NPTEL Cloud Computing"
        ]
        for cert in certifications:
            p = doc.add_paragraph()
            p.style = 'List Bullet'
            p.add_run(cert)

        add_horizontal_line(doc)

        # Education
        add_bold_heading(doc, "Education")
        doc.add_paragraph("B.Tech in Computer Science and Engineering | MVGR College of Engineering | 2020–2024 | CGPA: 6.89")

        # Apply consistent font and spacing
        for para in doc.paragraphs:
            para.paragraph_format.space_after = Pt(3)
            for run in para.runs:
                run.font.name = "Calibri"
                run.font.size = Pt(11)

        filename = "Shyam_Killadi_Resume.docx"
        filepath = os.path.join(os.getcwd(), filename)
        doc.save(filepath)

        return send_file(filepath, as_attachment=True)

    return render_template("index.html")


if __name__ == "__main__":
    app.run(debug=True)
