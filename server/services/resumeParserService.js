const fs = require('fs');
const path = require('path');
const mammoth = require('mammoth');
const pdf = require('pdf-parse');

/**
 * Common technical skills dictionary for fuzzy & exact extraction
 */
const KNOWN_SKILLS = [
  // Programming Languages
  'JavaScript', 'TypeScript', 'Python', 'Java', 'C++', 'C#', 'C', 'Ruby', 'PHP',
  'Swift', 'Kotlin', 'Go', 'Golang', 'Rust', 'Dart', 'R', 'Scala', 'Perl', 'Bash', 'Shell',
  
  // Web Frontend
  'React', 'React.js', 'Next.js', 'Vue', 'Vue.js', 'Angular', 'Svelte',
  'HTML', 'HTML5', 'CSS', 'CSS3', 'Tailwind CSS', 'Bootstrap', 'Redux', 'jQuery', 'Sass',
  
  // Web Backend & Full Stack
  'Node.js', 'Nodejs', 'Express', 'Express.js', 'Django', 'Flask', 'FastAPI',
  'Spring', 'Spring Boot', 'NestJS', 'Laravel', 'Full Stack Development', 'Full Stack',
  
  // Databases & Storage
  'MongoDB', 'MySQL', 'PostgreSQL', 'Postgres', 'SQLite', 'Redis', 'SQL', 'NoSQL',
  'Oracle', 'Cassandra', 'DynamoDB', 'Firebase', 'MariaDB',
  
  // APIs & Networking
  'REST APIs', 'REST API', 'REST', 'RESTful', 'GraphQL', 'gRPC', 'WebSockets', 'JSON', 'Networking',
  
  // DevOps & Cloud
  'Docker', 'Kubernetes', 'AWS', 'Amazon Web Services', 'Azure', 'GCP', 'Google Cloud',
  'CI/CD', 'Linux', 'Git', 'GitHub', 'GitLab', 'Nginx', 'Apache', 'Terraform',
  
  // AI, Data Science & Machine Learning
  'Machine Learning', 'Deep Learning', 'PyTorch', 'TensorFlow', 'NLP', 'Scikit-Learn',
  'Pandas', 'NumPy', 'OpenCV', 'Transformers', 'Hugging Face', 'Data Analysis',
  
  // Concepts & Methodologies
  'Data Structures & Algorithms', 'Data Structures', 'Algorithms', 'OOP',
  'Object Oriented Programming', 'Microservices', 'Agile', 'Scrum', 'Cybersecurity'
];

/**
 * Extract raw text from a PDF or DOCX file
 * @param {string} filePath - Absolute or relative path to resume file
 * @returns {Promise<string>}
 */
const extractRawTextFromFile = async (filePath) => {
  const fullPath = path.isAbsolute(filePath)
    ? filePath
    : path.join(__dirname, '..', filePath);

  if (!fs.existsSync(fullPath)) {
    throw new Error(`Resume file not found at path: ${fullPath}`);
  }

  const ext = path.extname(fullPath).toLowerCase();

  if (ext === '.docx' || ext === '.doc') {
    const result = await mammoth.extractRawText({ path: fullPath });
    return result.value || '';
  }

  if (ext === '.pdf') {
    const dataBuffer = fs.readFileSync(fullPath);
    const pdfData = await pdf(dataBuffer);
    return pdfData.text || '';
  }

  // Fallback for plain text
  return fs.readFileSync(fullPath, 'utf8');
};

/**
 * Parse text to extract skills, certifications, education, and projects
 * @param {string} rawText 
 * @param {Array<string>} targetJobSkills - Optional skills from specific job to prioritize
 * @returns {Object} Extracted data
 */
const parseResumeText = (rawText, targetJobSkills = []) => {
  if (!rawText || typeof rawText !== 'string') {
    return {
      skills: [],
      education: '',
      certifications: [],
      projects: [],
      experience: 0,
      rawText: '',
    };
  }

  const textLower = rawText.toLowerCase();
  const extractedSkillsSet = new Set();

  // 1. Match against target job skills first (so anything required by the job is prioritized if mentioned)
  if (Array.isArray(targetJobSkills)) {
    targetJobSkills.forEach((jobSkill) => {
      if (!jobSkill) return;
      const clean = jobSkill.trim();
      const escaped = clean.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      // Word boundary match
      const regex = new RegExp(`(^|[^a-zA-Z0-9])${escaped}([^a-zA-Z0-9]|$)`, 'i');
      if (regex.test(rawText)) {
        extractedSkillsSet.add(clean);
      }
    });
  }

  // 2. Match against KNOWN_SKILLS bank
  KNOWN_SKILLS.forEach((skill) => {
    const escaped = skill.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    // Handle special cases like C, C++, C#
    let regex;
    if (skill === 'C') {
      regex = /(^|[^a-zA-Z0-9])C([^a-zA-Z0-9+#]|$)/;
    } else if (skill === 'C++') {
      regex = /(^|[^a-zA-Z0-9])C\+\+([^a-zA-Z0-9]|$)/i;
    } else if (skill === 'C#') {
      regex = /(^|[^a-zA-Z0-9])C#([^a-zA-Z0-9]|$)/i;
    } else {
      regex = new RegExp(`(^|[^a-zA-Z0-9])${escaped}([^a-zA-Z0-9]|$)`, 'i');
    }

    if (regex.test(rawText)) {
      extractedSkillsSet.add(skill);
    }
  });

  // 3. Section-based extraction (look for "Technical Skills", "Skills", etc.)
  const lines = rawText.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
  let inSkillsSection = false;
  let inCertSection = false;
  let inProjectSection = false;

  const extractedCertifications = [];
  const extractedProjects = [];
  let extractedEducation = '';
  let detectedExperience = 0;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const lineLower = line.toLowerCase();

    // Check Section Headers
    if (/^(technical\s+)?skills\s*[:\-]?$/i.test(lineLower) || lineLower.startsWith('technical skills:')) {
      inSkillsSection = true;
      inCertSection = false;
      inProjectSection = false;
    } else if (/^certifications?\s*[:\-]?$/i.test(lineLower) || lineLower.startsWith('certifications:')) {
      inCertSection = true;
      inSkillsSection = false;
      inProjectSection = false;
    } else if (/^projects?\s*[:\-]?$/i.test(lineLower) || lineLower.startsWith('projects:')) {
      inProjectSection = true;
      inSkillsSection = false;
      inCertSection = false;
    } else if (/^(academics?|education|experience|career\s+objective|work\s+history)\s*[:\-]?$/i.test(lineLower)) {
      inSkillsSection = false;
      inCertSection = false;
      inProjectSection = false;
    }

    // Process Skills Section lines (e.g., "web technologies : HTML, CSS, JavaScript")
    if (inSkillsSection) {
      if (line.includes(':')) {
        const parts = line.split(':');
        const candidateItems = parts.slice(1).join(':').split(/[,;•|]/);
        candidateItems.forEach((item) => {
          const trimmed = item.trim().replace(/^[\-•*]\s*/, '');
          if (trimmed.length >= 2 && trimmed.length <= 35 && !/^(currently learning|concepts|tools|languages|web technologies)$/i.test(trimmed)) {
            extractedSkillsSet.add(trimmed);
          }
        });
      } else {
        const candidateItems = line.split(/[,;•|]/);
        candidateItems.forEach((item) => {
          const trimmed = item.trim().replace(/^[\-•*]\s*/, '');
          if (trimmed.length >= 2 && trimmed.length <= 35 && !trimmed.toLowerCase().includes('technical skills')) {
            extractedSkillsSet.add(trimmed);
          }
        });
      }
    }

    // Process Certifications Section lines
    if (inCertSection && !lineLower.startsWith('certifications:')) {
      const cleanCert = line.replace(/^[\-•*]\s*/, '').trim();
      if (cleanCert.length > 3 && !cleanCert.toLowerCase().includes('certifications')) {
        extractedCertifications.push(cleanCert);
      }
    }

    // Process Projects Section lines
    if (inProjectSection && !lineLower.startsWith('projects:')) {
      if (line.length > 15 && !lineLower.startsWith('live demo') && !lineLower.startsWith('http')) {
        extractedProjects.push({
          title: line.substring(0, 80),
          description: line,
        });
      }
    }

    // Detect Education (check Academics section or degree keywords)
    if (!extractedEducation) {
      if (
        (lineLower.includes('computer science') ||
          lineLower.includes('b.tech') ||
          lineLower.includes('bachelor') ||
          lineLower.includes('master') ||
          lineLower.includes('engineering') ||
          lineLower.includes('degree')) &&
        !lineLower.includes('career objective') &&
        !lineLower.includes('seeking') &&
        line.length <= 100
      ) {
        extractedEducation = line.replace(/^[\-•*]\s*/, '').trim();
      }
    }

    // Detect Experience (e.g., "3 years of experience", "2+ yrs")
    const expMatch = lineLower.match(/(\d+(?:\.\d+)?)\s*\+?\s*(?:years?|yrs?)(?:\s+of)?\s+experience/i);
    if (expMatch && expMatch[1]) {
      detectedExperience = Math.max(detectedExperience, parseFloat(expMatch[1]));
    }
  }

  // Format skills as neat array
  const skillsArray = Array.from(extractedSkillsSet).filter(Boolean);

  return {
    skills: skillsArray,
    education: extractedEducation || "Bachelor's Degree in Computer Science",
    certifications: extractedCertifications,
    projects: extractedProjects,
    experience: detectedExperience,
    rawText,
  };
};

/**
 * Extract and parse resume file directly
 * @param {string} filePath 
 * @param {Array<string>} targetJobSkills 
 * @returns {Promise<Object>}
 */
const parseResumeFile = async (filePath, targetJobSkills = []) => {
  const rawText = await extractRawTextFromFile(filePath);
  return parseResumeText(rawText, targetJobSkills);
};

module.exports = {
  extractRawTextFromFile,
  parseResumeText,
  parseResumeFile,
  KNOWN_SKILLS,
};
