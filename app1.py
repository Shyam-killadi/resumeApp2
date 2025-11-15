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
        "Certifications & Others": [],
        "Tools": ["VS Code" , "Git", "GitHub", "eclipse"]
    }

    jd_text = jd_text.lower()

    # Programming Languages - with plural/singular matching
    if "python" in jd_text: skills["Programming Languages"].append("Python")
    if "java" in jd_text and "javascript" not in jd_text: skills["Programming Languages"].append("Java")
    if "c++" in jd_text: skills["Programming Languages"].append("C++")
    if "c " in jd_text or jd_text.startswith("c,") or " c," in jd_text: skills["Programming Languages"].append("C")
    if "c#" in jd_text: skills["Programming Languages"].append("C#")
    if "javascript" in jd_text or "java script" in jd_text: skills["Programming Languages"].append("JavaScript")
    if "typescript" in jd_text: skills["Programming Languages"].append("TypeScript")
    if "kotlin" in jd_text: skills["Programming Languages"].append("Kotlin")
    if "go " in jd_text or "golang" in jd_text: skills["Programming Languages"].append("Go")
    if "ruby" in jd_text: skills["Programming Languages"].append("Ruby")
    if "swift" in jd_text: skills["Programming Languages"].append("Swift")
    if "php" in jd_text: skills["Programming Languages"].append("PHP")
    if "scala" in jd_text: skills["Programming Languages"].append("Scala")
    if "r language" in jd_text or "r programming" in jd_text: skills["Programming Languages"].append("R")
    if "sql" in jd_text: skills["Programming Languages"].append("SQL")

    # Web & Scripting - improved matching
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
    if "spring boot" in jd_text or "springboot" in jd_text: skills["Web & Scripting"].append("Spring Boot")
    if "bootstrap" in jd_text: skills["Web & Scripting"].append("Bootstrap")
    if "jquery" in jd_text: skills["Web & Scripting"].append("jQuery")
    if "bash" in jd_text or "shell" in jd_text: skills["Web & Scripting"].append("Shell Scripting")
    if "powershell" in jd_text: skills["Web & Scripting"].append("PowerShell")
    if "rest" in jd_text or "rest api" in jd_text or "restful" in jd_text or "rest apis" in jd_text: skills["Web & Scripting"].append("REST APIs")
    if "graphql" in jd_text: skills["Web & Scripting"].append("GraphQL")
    if "xml" in jd_text: skills["Web & Scripting"].append("XML")
    if "json" in jd_text: skills["Web & Scripting"].append("JSON")

    # Databases - plural/singular
    if "mongodb" in jd_text or "mongo db" in jd_text: skills["Databases"].append("MongoDB")
    if "mysql" in jd_text: skills["Databases"].append("MySQL")
    if "postgresql" in jd_text or "postgres" in jd_text: skills["Databases"].append("PostgreSQL")
    if "oracle" in jd_text: skills["Databases"].append("Oracle")
    if "firebase" in jd_text: skills["Databases"].append("Firebase")
    if "sql server" in jd_text or "microsoft sql" in jd_text: skills["Databases"].append("Microsoft SQL Server")
    if "redis" in jd_text: skills["Databases"].append("Redis")
    if "cassandra" in jd_text: skills["Databases"].append("Cassandra")
    if "elasticsearch" in jd_text or "elastic search" in jd_text: skills["Databases"].append("Elasticsearch")

    # Cloud Platforms
    if "aws" in jd_text or "amazon web services" in jd_text: skills["Cloud Platforms"].append("AWS")
    if "azure" in jd_text or "microsoft azure" in jd_text: skills["Cloud Platforms"].append("Azure")
    if "gcp" in jd_text or "google cloud" in jd_text: skills["Cloud Platforms"].append("Google Cloud")
    if "firebase" in jd_text: skills["Cloud Platforms"].append("Firebase")
    if "ibm cloud" in jd_text: skills["Cloud Platforms"].append("IBM Cloud")
    if "oracle cloud" in jd_text: skills["Cloud Platforms"].append("Oracle Cloud")
    if "heroku" in jd_text: skills["Cloud Platforms"].append("Heroku")
    if "kubernetes" in jd_text or "k8s" in jd_text: skills["Cloud Platforms"].append("Kubernetes")

    # Tools
    if "docker" in jd_text: skills["Tools"].append("Docker")
    #if "git" in jd_text and "github" not in jd_text: skills["Tools"].append("Git")
    #if "github" in jd_text: skills["Tools"].append("GitHub")
    if "gitlab" in jd_text: skills["Tools"].append("GitLab")
    if "bitbucket" in jd_text: skills["Tools"].append("Bitbucket")
    if "jenkins" in jd_text: skills["Tools"].append("Jenkins")
    if "travis ci" in jd_text: skills["Tools"].append("Travis CI")
    if "postman" in jd_text: skills["Tools"].append("Postman")
    if "jira" in jd_text: skills["Tools"].append("JIRA")
    if "selenium" in jd_text: skills["Tools"].append("Selenium")
    if "pytest" in jd_text: skills["Tools"].append("PyTest")
    if "junit" in jd_text: skills["Tools"].append("JUnit")
    if "testing" in jd_text: skills["Tools"].append("TestNG")
    if "android studio" in jd_text: skills["Tools"].append("Android Studio")
    #if "vscode" in jd_text or "visual studio code" in jd_text or "vs code" in jd_text: skills["Tools"].append("VS Code")
    #if "eclipse" in jd_text: skills["Tools"].append("Eclipse")
    if "intellij" in jd_text: skills["Tools"].append("IntelliJ IDEA")
    if "maven" in jd_text: skills["Tools"].append("Maven")
    if "gradle" in jd_text: skills["Tools"].append("Gradle")
    if "terraform" in jd_text: skills["Tools"].append("Terraform")
    if "ansible" in jd_text: skills["Tools"].append("Ansible")
    if "puppet" in jd_text: skills["Tools"].append("Puppet")
    if "chef" in jd_text: skills["Tools"].append("Chef")
    if "soapui" in jd_text: skills["Tools"].append("SoapUI")

    # Analytics Tools
    if "excel" in jd_text or "ms-excel" in jd_text or "ms excel" in jd_text: skills["Analytics Tools"].append("MS Excel")
    if "power bi" in jd_text or "powerbi" in jd_text: skills["Analytics Tools"].append("Power BI")
    if "tableau" in jd_text: skills["Analytics Tools"].append("Tableau")
    if "pandas" in jd_text: skills["Analytics Tools"].append("Pandas")
    if "numpy" in jd_text: skills["Analytics Tools"].append("NumPy")
    if "matplotlib" in jd_text: skills["Analytics Tools"].append("Matplotlib")
    if "d3.js" in jd_text or "d3js" in jd_text: skills["Analytics Tools"].append("D3.js")
    if "sas" in jd_text: skills["Analytics Tools"].append("SAS")
    if "spss" in jd_text: skills["Analytics Tools"].append("SPSS")

    # Operating Systems
    if "windows" in jd_text: skills["Operating Systems"].append("Windows")
    if "linux" in jd_text or "ubuntu" in jd_text or "debian" in jd_text: skills["Operating Systems"].append("Linux")
    if "macos" in jd_text or "mac os" in jd_text: skills["Operating Systems"].append("MacOS")
    if "unix" in jd_text: skills["Operating Systems"].append("Unix")

    # Concepts - improved with plural/singular
    if "agile" in jd_text: skills["Concepts"].append("Agile")
    if "scrum" in jd_text: skills["Concepts"].append("Scrum")
    if "kanban" in jd_text: skills["Concepts"].append("Kanban")
    if "sdlc" in jd_text: skills["Concepts"].append("SDLC")
    if "ci/cd" in jd_text or "pipeline" in jd_text or "cicd" in jd_text: skills["Concepts"].append("CI/CD")
    if "devops" in jd_text: skills["Concepts"].append("DevOps")
    if "microservice" in jd_text or "microservices" in jd_text: skills["Concepts"].append("Microservices")
    if "restful service" in jd_text or "restful api" in jd_text or "rest api" in jd_text: skills["Concepts"].append("RESTful Services")
    if "object-oriented programming" in jd_text or "oops" in jd_text or "oop" in jd_text: skills["Concepts"].append("OOPs")
    if "data analysis" in jd_text: skills["Concepts"].append("Data Analysis")
    if "data analytics" in jd_text: skills["Concepts"].append("Data Analytics")
    if "statistics" in jd_text or "statistical" in jd_text: skills["Concepts"].append("Statistics")
    if "nlp" in jd_text or "natural language processing" in jd_text: skills["Concepts"].append("Natural Language Processing")
    if "computer vision" in jd_text: skills["Concepts"].append("Computer Vision")
    if "multi-threading" in jd_text or "multithread" in jd_text: skills["Concepts"].append("Multi-threading")
    if "etl" in jd_text or "extract transform load" in jd_text: skills["Concepts"].append("ETL Processes")
    if "pivot table" in jd_text: skills["Concepts"].append("Pivot Table")
    if "data visualization" in jd_text: skills["Concepts"].append("Data Visualization")
    if "machine learning" in jd_text or "ml" in jd_text: skills["Concepts"].append("Machine Learning")
    if "deep learning" in jd_text or "dl" in jd_text: skills["Concepts"].append("Deep Learning")
    if "cloud native" in jd_text: skills["Concepts"].append("Cloud Native")
    if "serverless" in jd_text: skills["Concepts"].append("Serverless Architecture")
    if "api" in jd_text or "apis" in jd_text: skills["Concepts"].append("API Development")

    # Soft Skills - dynamic extraction
    if "communication" in jd_text: skills["Soft Skills"].append("Communication")
    if "teamwork" in jd_text or "team work" in jd_text or "collaboration" in jd_text: skills["Soft Skills"].append("Team Collaboration")
    if "problem solving" in jd_text or "problem-solving" in jd_text: skills["Soft Skills"].append("Problem Solving")
    if "adaptability" in jd_text or "flexible" in jd_text: skills["Soft Skills"].append("Adaptability")
    if "leadership" in jd_text: skills["Soft Skills"].append("Leadership")
    if "critical thinking" in jd_text: skills["Soft Skills"].append("Critical Thinking")
    if "time management" in jd_text: skills["Soft Skills"].append("Time Management")
    if "stakeholder management" in jd_text: skills["Soft Skills"].append("Stakeholder Management")
    if "self motivation" in jd_text or "self-motivation" in jd_text: skills["Soft Skills"].append("Self-motivation")
    if "analytical" in jd_text: skills["Soft Skills"].append("Analytical Thinking")

    # Certifications & Others
    if "sap" in jd_text: skills["Certifications & Others"].append("SAP")
    if "erp" in jd_text: skills["Certifications & Others"].append("ERP Modules")
    if "matlab" in jd_text: skills["Certifications & Others"].append("MATLAB")
    if "labview" in jd_text: skills["Certifications & Others"].append("LabVIEW")

    # Remove duplicates from categories
    for category in skills:
        skills[category] = list(dict.fromkeys(skills[category]))
        

    return skills


def generate_top_3_projects(jd_text, extracted_skills):
    """
    Generate ONLY TOP 3 most relevant projects based on JD keywords
    """
    jd_lower = jd_text.lower()
    all_projects = []
    
    # 1. PYTHON DEVELOPER PROJECT
    python_score = 0
    if "Python" in extracted_skills["Programming Languages"]:
        if "python" in jd_lower: python_score += 10
        if "automation" in jd_lower or "script" in jd_lower: python_score += 5
        if "selenium" in jd_lower: python_score += 3
        if "flask" in jd_lower or "django" in jd_lower: python_score += 3
        
        if python_score > 0:
            all_projects.append({
                "score": python_score,
                "project": {
                    "title": "Advanced Python Automation Framework",
                    "details": [
                        "Developed enterprise-grade Python automation framework reducing manual workflow time by 50%",
                        "Integrated with multiple REST APIs and databases for real-time data processing",
                        "Implemented multi-threading for concurrent task execution improving performance by 40%",
                        "Achieved 95% code coverage with comprehensive unit and integration tests using PyTest",
                        f"Technologies: Python, {'Selenium' if 'Selenium' in extracted_skills['Tools'] else 'Requests'}, {'Flask' if 'Flask' in extracted_skills['Web & Scripting'] else 'FastAPI'}, PyTest, {extracted_skills['Databases'][0] if extracted_skills['Databases'] else 'SQLAlchemy'}"
                    ]
                }
            })
    
    # 2. JAVA DEVELOPER PROJECT
    java_score = 0
    if "Java" in extracted_skills["Programming Languages"]:
        if "java" in jd_lower and "javascript" not in jd_lower: java_score += 10
        if "spring" in jd_lower or "spring boot" in jd_lower: java_score += 5
        if "microservice" in jd_lower: java_score += 4
        if "hibernate" in jd_lower or "jpa" in jd_lower: java_score += 3
        
        if java_score > 0:
            db = extracted_skills["Databases"][0] if extracted_skills["Databases"] else "MySQL"
            all_projects.append({
                "score": java_score,
                "project": {
                    "title": "Enterprise Java Microservices Application",
                    "details": [
                        "Built scalable Spring Boot microservices architecture handling 10,000+ concurrent users",
                        "Implemented RESTful APIs with JWT authentication and role-based access control",
                        "Reduced API response time by 35% through Redis caching and database query optimization",
                        "Deployed on AWS with auto-scaling, achieving 99.9% uptime",
                        f"Technologies: Java, Spring Boot, {db}, Redis, {'Docker' if 'Docker' in extracted_skills['Tools'] else 'Maven'}, JWT"
                    ]
                }
            })
    
    # 3. FULL STACK / WEB DEVELOPMENT PROJECT
    fullstack_score = 0
    has_frontend = any(tech in extracted_skills["Web & Scripting"] for tech in ["React.js", "Angular", "Vue.js"])
    has_backend = any(tech in extracted_skills["Web & Scripting"] for tech in ["Node.js", "Express.js"])
    
    if has_frontend or has_backend:
        if "react" in jd_lower: fullstack_score += 8
        if "node" in jd_lower or "nodejs" in jd_lower: fullstack_score += 7
        if "full stack" in jd_lower or "fullstack" in jd_lower: fullstack_score += 10
        if "angular" in jd_lower: fullstack_score += 8
        if "vue" in jd_lower: fullstack_score += 8
        if "mongodb" in jd_lower or "database" in jd_lower: fullstack_score += 4
        
        if fullstack_score > 0:
            frontend = [t for t in ["React.js", "Angular", "Vue.js"] if t in extracted_skills["Web & Scripting"]]
            backend = [t for t in ["Node.js", "Express.js"] if t in extracted_skills["Web & Scripting"]]
            db = extracted_skills["Databases"][0] if extracted_skills["Databases"] else "MongoDB"
            
            all_projects.append({
                "score": fullstack_score,
                "project": {
                    "title": "Full Stack E-Commerce Platform",
                    "details": [
                        f"Built responsive full-stack e-commerce application using {frontend[0] if frontend else 'React.js'} and {backend[0] if backend else 'Node.js'}",
                        "Implemented JWT-based authentication system securing 1000+ user accounts",
                        "Integrated payment gateway (Stripe/PayPal) with 99.9% transaction success rate",
                        "Achieved 2-second average page load time through code splitting and lazy loading",
                        f"Deployed on {'AWS' if 'AWS' in extracted_skills['Cloud Platforms'] else 'Heroku'} with CI/CD pipeline",
                        f"Technologies: {frontend[0] if frontend else 'React.js'}, {backend[0] if backend else 'Node.js'}, {db}, JWT, REST APIs"
                    ]
                }
            })
    
    # 4. MACHINE LEARNING / AI PROJECT
    ml_score = 0
    has_ml = any(skill in extracted_skills["Concepts"] for skill in ["Machine Learning", "Deep Learning"])
    
    if has_ml or "Python" in extracted_skills["Programming Languages"]:
        if "machine learning" in jd_lower or "ml" in jd_lower: ml_score += 10
        if "deep learning" in jd_lower or "dl" in jd_lower: ml_score += 9
        if "tensorflow" in jd_lower or "pytorch" in jd_lower: ml_score += 8
        if "computer vision" in jd_lower or "image" in jd_lower: ml_score += 6
        if "nlp" in jd_lower or "natural language" in jd_lower: ml_score += 6
        if "model" in jd_lower or "algorithm" in jd_lower: ml_score += 4
        
        if ml_score > 0:
            all_projects.append({
                "score": ml_score,
                "project": {
                    "title": "Deep Learning Crack Detection System Using Thermal Imaging",
                    "details": [
                        "Developed CNN-based deep learning model achieving 92% accuracy in concrete crack detection",
                        "Processed 10,000+ thermal images in low-light conditions using PyTorch",
                        "Implemented transfer learning with ResNet-50 reducing training time by 60%",
                        "Reduced manual inspection time by 70% with real-time inference pipeline (30 FPS)",
                        "Deployed model on cloud with REST API for remote monitoring",
                        "Technologies: Python, TensorFlow, PyTorch, OpenCV, NumPy, Pandas, Matplotlib"
                    ]
                }
            })
    
    # 5. DEVOPS / CLOUD ENGINEER PROJECT
    devops_score = 0
    has_devops = "DevOps" in extracted_skills["Concepts"] or extracted_skills["Cloud Platforms"]
    
    if has_devops:
        if "devops" in jd_lower: devops_score += 10
        if "ci/cd" in jd_lower or "pipeline" in jd_lower: devops_score += 8
        if "docker" in jd_lower: devops_score += 7
        if "kubernetes" in jd_lower or "k8s" in jd_lower: devops_score += 7
        if "jenkins" in jd_lower: devops_score += 5
        if "terraform" in jd_lower or "ansible" in jd_lower: devops_score += 5
        
        if devops_score > 0:
            cloud = extracted_skills["Cloud Platforms"][0] if extracted_skills["Cloud Platforms"] else "AWS"
            all_projects.append({
                "score": devops_score,
                "project": {
                    "title": "Enterprise CI/CD Pipeline with Kubernetes Deployment",
                    "details": [
                        "Implemented complete CI/CD pipeline reducing deployment time from 2 hours to 12 minutes",
                        "Automated testing, building, and deployment using Jenkins and Docker containerization",
                        f"Orchestrated microservices deployment on {cloud} Kubernetes cluster with auto-scaling",
                        "Achieved 99.7% uptime through monitoring (Prometheus/Grafana) and alerting",
                        "Reduced infrastructure costs by 35% through resource optimization",
                        f"Technologies: Jenkins, Docker, Kubernetes, {cloud}, Terraform, Git, Prometheus"
                    ]
                }
            })
    
    # 6. DATA ANALYST / DATA SCIENCE PROJECT
    data_score = 0
    has_data_tools = any(tool in extracted_skills["Analytics Tools"] for tool in ["Tableau", "Power BI", "Pandas"])
    
    if has_data_tools or "Data Analysis" in extracted_skills["Concepts"]:
        if "data analyst" in jd_lower or "data analytics" in jd_lower: data_score += 10
        if "tableau" in jd_lower: data_score += 8
        if "power bi" in jd_lower or "powerbi" in jd_lower: data_score += 8
        if "dashboard" in jd_lower or "visualization" in jd_lower: data_score += 6
        if "excel" in jd_lower: data_score += 4
        if "sql" in jd_lower: data_score += 5
        
        if data_score > 0:
            viz_tool = "Tableau" if "Tableau" in extracted_skills["Analytics Tools"] else ("Power BI" if "Power BI" in extracted_skills["Analytics Tools"] else "Tableau")
            all_projects.append({
                "score": data_score,
                "project": {
                    "title": f"Business Intelligence Dashboard Using {viz_tool}",
                    "details": [
                        f"Built interactive BI dashboard using {viz_tool} analyzing 150K+ sales records",
                        "Identified revenue optimization opportunities increasing quarterly sales by 22%",
                        "Automated ETL processes reducing data preparation time by 60%",
                        "Implemented real-time data refresh and predictive analytics for forecasting",
                        "Created 15+ dynamic reports improving data-driven decision making by 45%",
                        f"Technologies: {viz_tool}, Python, Pandas, NumPy, SQL, {extracted_skills['Databases'][0] if extracted_skills['Databases'] else 'MySQL'}"
                    ]
                }
            })
    
    # 7. QA / TEST AUTOMATION PROJECT
    qa_score = 0
    has_qa_tools = any(tool in extracted_skills["Tools"] for tool in ["Selenium", "JUnit", "TestNG", "PyTest"])
    
    if has_qa_tools or "qa" in jd_lower or "test" in jd_lower:
        if "qa" in jd_lower or "quality assurance" in jd_lower: qa_score += 10
        if "test" in jd_lower or "testing" in jd_lower: qa_score += 8
        if "automation" in jd_lower: qa_score += 7
        if "selenium" in jd_lower: qa_score += 6
        if "junit" in jd_lower or "testng" in jd_lower: qa_score += 5
        
        if qa_score > 0:
            test_tool = "Selenium" if "Selenium" in extracted_skills["Tools"] else "Selenium WebDriver"
            all_projects.append({
                "score": qa_score,
                "project": {
                    "title": "Automated End-to-End Testing Framework",
                    "details": [
                        f"Developed comprehensive test automation framework using {test_tool} and TestNG",
                        "Automated 500+ test cases reducing manual testing effort by 70%",
                        "Integrated with Jenkins CI/CD pipeline for continuous testing",
                        "Achieved 95% test coverage with parallel execution reducing time by 60%",
                        "Generated detailed HTML reports with screenshots for failed test cases",
                        f"Technologies: {test_tool}, TestNG, {'Maven' if 'Maven' in extracted_skills['Tools'] else 'JUnit'}, Jenkins, {'Java' if 'Java' in extracted_skills['Programming Languages'] else 'Python'}"
                    ]
                }
            })
    
    # 8. DATABASE / SQL DEVELOPER PROJECT
    db_score = 0
    has_database = extracted_skills["Databases"] or "SQL" in extracted_skills["Programming Languages"]
    
    if has_database:
        if "database" in jd_lower or "sql" in jd_lower: db_score += 10
        if "dba" in jd_lower or "database admin" in jd_lower: db_score += 8
        if "query" in jd_lower or "optimization" in jd_lower: db_score += 6
        if "stored procedure" in jd_lower or "trigger" in jd_lower: db_score += 5
        if "etl" in jd_lower: db_score += 6
        
        if db_score > 0:
            primary_db = extracted_skills["Databases"][0] if extracted_skills["Databases"] else "MySQL"
            all_projects.append({
                "score": db_score,
                "project": {
                    "title": f"High-Performance {primary_db} Database Optimization System",
                    "details": [
                        f"Designed and optimized {primary_db} database schema managing 2M+ records",
                        "Reduced complex query execution time by 65% through indexing and optimization",
                        "Implemented stored procedures and triggers for automated data processing",
                        "Created backup strategy and disaster recovery plan ensuring zero data loss",
                        "Built ETL pipelines for data migration from legacy systems",
                        f"Technologies: {primary_db}, SQL, {'Python' if 'Python' in extracted_skills['Programming Languages'] else 'PL/SQL'}, Database Design"
                    ]
                }
            })
    
    # 9. MOBILE DEVELOPMENT PROJECT
    mobile_score = 0
    has_mobile = any(lang in extracted_skills["Programming Languages"] for lang in ["Kotlin", "Swift"]) or "Android Studio" in extracted_skills["Tools"]
    
    if has_mobile:
        if "android" in jd_lower or "mobile" in jd_lower: mobile_score += 10
        if "kotlin" in jd_lower: mobile_score += 8
        if "ios" in jd_lower or "swift" in jd_lower: mobile_score += 8
        if "app" in jd_lower: mobile_score += 5
        
        if mobile_score > 0:
            platform = "Kotlin" if "Kotlin" in extracted_skills["Programming Languages"] else ("Swift" if "Swift" in extracted_skills["Programming Languages"] else "Java")
            all_projects.append({
                "score": mobile_score,
                "project": {
                    "title": "Feature-Rich E-Commerce Mobile Application",
                    "details": [
                        f"Developed native Android application using {platform} with 50K+ downloads",
                        "Implemented secure payment gateway with 99.99% transaction success rate",
                        "Reduced app load time by 45% through code optimization and lazy loading",
                        "Integrated push notifications increasing user engagement by 40%",
                        "Implemented offline mode with local caching for seamless experience",
                        f"Technologies: {platform}, Android Studio, Firebase, REST APIs, Room Database"
                    ]
                }
            })
    
    # 10. FRONTEND DEVELOPER PROJECT
    frontend_score = 0
    has_pure_frontend = any(tech in extracted_skills["Web & Scripting"] for tech in ["React.js", "Angular", "Vue.js"])
    
    if has_pure_frontend and ("frontend" in jd_lower or "front-end" in jd_lower or "ui" in jd_lower):
        if "react" in jd_lower: frontend_score += 10
        if "angular" in jd_lower: frontend_score += 10
        if "vue" in jd_lower: frontend_score += 10
        if "responsive" in jd_lower or "ui" in jd_lower: frontend_score += 6
        if "css" in jd_lower or "sass" in jd_lower: frontend_score += 4
        
        if frontend_score > 0:
            framework = [t for t in ["React.js", "Angular", "Vue.js"] if t in extracted_skills["Web & Scripting"]]
            all_projects.append({
                "score": frontend_score,
                "project": {
                    "title": f"Responsive {framework[0] if framework else 'React.js'} Dashboard Application",
                    "details": [
                        f"Built responsive SPA using {framework[0] if framework else 'React.js'} and Redux",
                        "Implemented reusable component library reducing development time by 40%",
                        "Achieved 95+ Lighthouse performance score through optimization",
                        "Integrated real-time data updates using WebSockets for live metrics",
                        "Ensured cross-browser compatibility and mobile responsiveness",
                        f"Technologies: {framework[0] if framework else 'React.js'}, Redux, HTML5, CSS3, {'TypeScript' if 'TypeScript' in extracted_skills['Programming Languages'] else 'JavaScript'}"
                    ]
                }
            })
    
    # 11. BACKEND DEVELOPER PROJECT
    backend_score = 0
    has_backend_skills = any(tech in extracted_skills["Web & Scripting"] for tech in ["Node.js", "Express.js", "Django", "Flask", "Spring Boot"])
    
    if has_backend_skills and ("backend" in jd_lower or "back-end" in jd_lower or "api" in jd_lower):
        if "backend" in jd_lower or "back-end" in jd_lower: backend_score += 10
        if "api" in jd_lower or "rest" in jd_lower: backend_score += 8
        if "node" in jd_lower: backend_score += 7
        if "django" in jd_lower or "flask" in jd_lower: backend_score += 7
        
        if backend_score > 0:
            backend_tech = [t for t in ["Node.js", "Express.js", "Django", "Flask", "Spring Boot"] if t in extracted_skills["Web & Scripting"]]
            db = extracted_skills["Databases"][0] if extracted_skills["Databases"] else "PostgreSQL"
            
            all_projects.append({
                "score": backend_score,
                "project": {
                    "title": f"Scalable RESTful API Service with {backend_tech[0] if backend_tech else 'Node.js'}",
                    "details": [
                        f"Developed RESTful API service using {backend_tech[0] if backend_tech else 'Node.js'} handling 5000+ requests/minute",
                        "Implemented JWT-based authentication and role-based authorization",
                        "Reduced API response time by 50% through Redis caching and optimization",
                        "Built comprehensive API documentation using Swagger/OpenAPI",
                        "Implemented rate limiting and request validation for security",
                        f"Technologies: {backend_tech[0] if backend_tech else 'Node.js'}, {db}, Redis, JWT, Docker"
                    ]
                }
            })
    
    # 12. CLOUD ENGINEER PROJECT
    cloud_score = 0
    has_cloud = extracted_skills["Cloud Platforms"]
    
    if has_cloud and ("cloud" in jd_lower or "aws" in jd_lower or "azure" in jd_lower):
        if "cloud" in jd_lower: cloud_score += 10
        if "aws" in jd_lower: cloud_score += 8
        if "azure" in jd_lower: cloud_score += 8
        if "serverless" in jd_lower or "lambda" in jd_lower: cloud_score += 6
        
        if cloud_score > 0:
            cloud_platform = extracted_skills["Cloud Platforms"][0]
            all_projects.append({
                "score": cloud_score,
                "project": {
                    "title": f"Serverless Application Deployment on {cloud_platform}",
                    "details": [
                        f"Architected serverless application on {cloud_platform} reducing costs by 40%",
                        "Implemented auto-scaling handling variable loads (100-10K requests/min)",
                        "Set up monitoring and logging using CloudWatch/Application Insights",
                        "Configured VPC, security groups, and IAM roles for security",
                        "Achieved 99.9% uptime with multi-region deployment",
                        f"Technologies: {cloud_platform}, Lambda, API Gateway, S3, DynamoDB, CloudFormation"
                    ]
                }
            })
    
    # Sort all projects by score and select TOP 3
    all_projects.sort(key=lambda x: x["score"], reverse=True)
    
    # Return ONLY top 3 projects
    top_3_projects = [proj["project"] for proj in all_projects[:3]]
    
    return top_3_projects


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


def detect_role(jd_text):
    """Detect the primary role from job description"""
    jd_lower = jd_text.lower()
    
    if "python developer" in jd_lower or ("python" in jd_lower and "developer" in jd_lower):
        return "Python Developer"
    elif "full stack" in jd_lower or "fullstack" in jd_lower:
        return "Full Stack Developer"
    elif "frontend" in jd_lower or "front-end" in jd_lower or "front end" in jd_lower:
        return "Frontend Developer"
    elif "backend" in jd_lower or "back-end" in jd_lower or "back end" in jd_lower:
        return "Backend Developer"
    elif "data analyst" in jd_lower or "business analyst" in jd_lower:
        return "Data Analyst"
    elif "data scientist" in jd_lower:
        return "Data Scientist"
    elif "devops" in jd_lower:
        return "DevOps Engineer"
    elif "machine learning" in jd_lower or "ml engineer" in jd_lower or "ai engineer" in jd_lower:
        return "AI/ML Engineer"
    elif "qa" in jd_lower or "quality assurance" in jd_lower or "test engineer" in jd_lower:
        return "QA Engineer"
    elif "java developer" in jd_lower or ("java" in jd_lower and "developer" in jd_lower):
        return "Java Developer"
    elif "cloud" in jd_lower and "engineer" in jd_lower:
        return "Cloud Engineer"
    elif "database" in jd_lower or "dba" in jd_lower:
        return "Database Developer"
    elif "mobile" in jd_lower or "android" in jd_lower or "ios" in jd_lower:
        return "Mobile Developer"
    else:
        return "Software Developer"


@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        jd_text = request.form["jd"]
        extracted_skills = extract_skills(jd_text)
        role = detect_role(jd_text)

        doc = Document()
        font_name = "Calibri"
        body_font_size = Pt(11)

        # Header
        header = doc.add_paragraph()
        header.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = header.add_run("Shyam Killadi")
        run.bold = True
        run.font.size = Pt(18)
        run.font.name = font_name

        # Contact Info
        p_contact = doc.add_paragraph()
        p_contact.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_contact.add_run("Hyderabad, India | Phone: +91 9347794400 | Email: shyamkiladi56@gmail.com\n")
        p_contact.add_run("LinkedIn: linkedin.com/in/shyam-killadi-411a48242 | GitHub: github.com/shyam9347")

        add_horizontal_line(doc)

        # Dynamic Professional Summary
        add_bold_heading(doc, "Professional Summary")
        
        # Build dynamic summary
        top_langs = ", ".join(extracted_skills["Programming Languages"][:3]) if extracted_skills["Programming Languages"] else "Java, Python"
        top_web = ", ".join(extracted_skills["Web & Scripting"][:2]) if extracted_skills["Web & Scripting"] else "React, Node.js"
        
        summary_text = f"{role} with hands-on experience in {top_langs}, {top_web}, and modern frameworks. "
        summary_text += "Proven ability to build scalable applications with strong problem-solving, analytical, and collaborative skills. "
        summary_text += "Passionate about delivering high-quality software solutions and continuous learning."
        
        doc.add_paragraph(summary_text)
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

        # Soft Skills - Dynamic
        add_bold_heading(doc, "Soft Skills")
        
        # Use extracted soft skills if available, otherwise use defaults
        if extracted_skills["Soft Skills"]:
            soft_skills_list = extracted_skills["Soft Skills"]
        else:
            soft_skills_list = ["Analytical Thinking", "Problem Solving", "Team Collaboration", "Adaptability"]
        
        for skill in soft_skills_list:
            doc.add_paragraph(f"• {skill}")

        add_horizontal_line(doc)

        # Generate TOP 3 most relevant projects ONLY
        projects = generate_top_3_projects(jd_text, extracted_skills)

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

        # Certifications with details
        add_bold_heading(doc, "Certifications")
        certifications = [
            "Python Programming - Cisco (2023)",
            "C++ Fundamentals - cisco (2022)",
            "Computer Networking Essentials - Cisco (2023)",
            "Cloud Computing - NPTEL (2024)"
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
                if not run.font.size:
                    run.font.size = Pt(11)

        filename = "Shyam_Killadi_Resume.docx"
        filepath = os.path.join(os.getcwd(), filename)
        doc.save(filepath)

        return send_file(filepath, as_attachment=True)

    return render_template("index.html")


if __name__ == "__main__":
    app.run(debug=True)
