const Job = require('../models/Job');
const Candidate = require('../models/Candidate');
const ScreeningResult = require('../models/ScreeningResult');
const User = require('../models/User');
const { calculateScreeningScore } = require('../services/scoringService');
const { parseResumeFile } = require('../services/resumeParserService');

/**
 * Helper to sync candidate profile extracted data to their existing job applications
 */
const syncExtractedDataToApplications = async (user, extractedData) => {
  if (!user || !extractedData) return;

  const existingApplications = await Candidate.find({
    $or: [{ userId: user._id }, { email: user.email }],
  });

  for (const app of existingApplications) {
    const candidateUpdate = {};
    if (user.resumeFile) candidateUpdate.resumeFile = user.resumeFile;
    if (extractedData.skills?.length) candidateUpdate.skills = extractedData.skills;
    if (extractedData.education) candidateUpdate.education = extractedData.education;
    if (extractedData.certifications?.length) candidateUpdate.certifications = extractedData.certifications;
    if (extractedData.projects?.length) candidateUpdate.projects = extractedData.projects;
    if (extractedData.experience) candidateUpdate.experience = extractedData.experience;

    const refreshedCandidate = await Candidate.findByIdAndUpdate(
      app._id,
      candidateUpdate,
      { new: true }
    );

    const job = await Job.findById(app.jobId);
    if (job) {
      const scoreData = calculateScreeningScore(refreshedCandidate, job);
      await ScreeningResult.findOneAndUpdate(
        { jobId: job._id, candidateId: app._id },
        {
          matchScore: scoreData.matchScore,
          matchedSkills: scoreData.matchedSkills,
          missingSkills: scoreData.missingSkills,
          skillsScore: scoreData.skillsScore,
          experienceScore: scoreData.experienceScore,
          educationScore: scoreData.educationScore,
          certificationScore: scoreData.certificationScore,
          projectScore: scoreData.projectScore,
          explanation: scoreData.explanation,
          strengths: scoreData.strengths,
          skillGaps: scoreData.skillGaps,
          recommendation: scoreData.recommendation,
        }
      );
    }
  }
};

/**
 * @desc    Get candidate profile
 * @route   GET /api/candidate/profile
 * @access  Private (Candidate)
 */
const getCandidateProfile = async (req, res, next) => {
  try {
    const user = await User.findById(req.user._id).select('-passwordHash');
    res.status(200).json({
      success: true,
      data: user,
    });
  } catch (error) {
    next(error);
  }
};

/**
 * @desc    Update candidate profile
 * @route   PUT /api/candidate/profile
 * @access  Private (Candidate)
 */
const updateCandidateProfile = async (req, res, next) => {
  try {
    const { name, phone, education, experience, skills, certifications, projects } = req.body;

    const formattedSkills = Array.isArray(skills)
      ? skills.map((s) => s.trim()).filter(Boolean)
      : skills
      ? String(skills).split(',').map((s) => s.trim()).filter(Boolean)
      : undefined;

    const formattedCerts = Array.isArray(certifications)
      ? certifications.map((c) => c.trim()).filter(Boolean)
      : certifications
      ? String(certifications).split(',').map((c) => c.trim()).filter(Boolean)
      : undefined;

    const updateFields = {};
    if (name) updateFields.name = name;
    if (phone !== undefined) updateFields.phone = phone;
    if (education !== undefined) updateFields.education = education;
    if (experience !== undefined) updateFields.experience = Number(experience) || 0;
    if (formattedSkills !== undefined) updateFields.skills = formattedSkills;
    if (formattedCerts !== undefined) updateFields.certifications = formattedCerts;
    if (projects !== undefined) updateFields.projects = projects;

    const updatedUser = await User.findByIdAndUpdate(req.user._id, updateFields, {
      new: true,
      runValidators: true,
    }).select('-passwordHash');

    // Re-sync existing applications with updated profile
    await syncExtractedDataToApplications(updatedUser, {
      skills: updatedUser.skills,
      education: updatedUser.education,
      certifications: updatedUser.certifications,
      projects: updatedUser.projects,
      experience: updatedUser.experience,
    });

    res.status(200).json({
      success: true,
      message: 'Candidate profile updated successfully',
      data: updatedUser,
    });
  } catch (error) {
    next(error);
  }
};

/**
 * @desc    Upload candidate resume and attach to profile (with automatic skill & data extraction)
 * @route   POST /api/candidate/upload-resume
 * @access  Private (Candidate)
 */
const uploadCandidateResume = async (req, res, next) => {
  try {
    if (!req.file) {
      return res.status(400).json({
        success: false,
        message: 'No resume document provided. Please select a valid PDF or DOCX file.',
      });
    }

    const resumeMetadata = {
      originalName: req.file.originalname,
      filename: req.file.filename,
      mimetype: req.file.mimetype,
      size: req.file.size,
      path: `uploads/${req.file.filename}`,
      uploadDate: new Date(),
    };

    // Automatically parse resume text and extract skills, education, certifications, and projects
    let extractedData = null;
    try {
      extractedData = await parseResumeFile(req.file.path);
    } catch (parseError) {
      console.warn('[ResumeParser] Error during automated extraction:', parseError.message);
    }

    const updateFields = {
      resumeFile: resumeMetadata,
    };

    if (extractedData) {
      const existingUser = await User.findById(req.user._id);
      const currentSkills = Array.isArray(existingUser?.skills) ? existingUser.skills : [];
      const newSkills = Array.isArray(extractedData.skills) ? extractedData.skills : [];
      // Combine existing skills and newly extracted skills uniquely
      const mergedSkills = Array.from(new Set([...currentSkills, ...newSkills]));

      if (mergedSkills.length > 0) {
        updateFields.skills = mergedSkills;
      }
      if (extractedData.education && (!existingUser.education || existingUser.education === "Bachelor's Degree")) {
        updateFields.education = extractedData.education;
      }
      if (Array.isArray(extractedData.certifications) && extractedData.certifications.length > 0) {
        updateFields.certifications = extractedData.certifications;
      }
      if (Array.isArray(extractedData.projects) && extractedData.projects.length > 0) {
        updateFields.projects = extractedData.projects;
      }
      if (extractedData.experience && !existingUser.experience) {
        updateFields.experience = extractedData.experience;
      }
    }

    const user = await User.findByIdAndUpdate(
      req.user._id,
      updateFields,
      { new: true }
    ).select('-passwordHash');

    // Update any already-submitted applications with the newly extracted profile data
    if (extractedData) {
      await syncExtractedDataToApplications(user, {
        skills: user.skills,
        education: user.education,
        certifications: user.certifications,
        projects: user.projects,
        experience: user.experience,
      });
    }

    res.status(200).json({
      success: true,
      message: `Resume uploaded and processed successfully! Extracted ${extractedData?.skills?.length || 0} skills.`,
      file: resumeMetadata,
      resumeFile: resumeMetadata,
      parsedSkills: extractedData?.skills || [],
      extractedData,
      user,
    });
  } catch (error) {
    next(error);
  }
};

/**
 * @desc    Get published jobs for candidate view with application status
 * @route   GET /api/candidate/jobs
 * @access  Private (Candidate)
 */
const getAvailableJobs = async (req, res, next) => {
  try {
    const jobs = await Job.find({ status: 'Active' }).sort({ createdAt: -1 }).lean();

    // Check which jobs candidate has already applied to
    const candidateApplications = await Candidate.find({
      $or: [{ userId: req.user._id }, { email: req.user.email }],
    }).lean();

    const appliedJobIds = new Set(
      candidateApplications.map((app) => app.jobId.toString())
    );

    const jobsWithAppliedStatus = jobs.map((job) => ({
      ...job,
      hasApplied: appliedJobIds.has(job._id.toString()),
    }));

    res.status(200).json({
      success: true,
      count: jobsWithAppliedStatus.length,
      data: jobsWithAppliedStatus,
    });
  } catch (error) {
    next(error);
  }
};

/**
 * @desc    Apply to a specific job using candidate profile & resume
 * @route   POST /api/candidate/apply/:jobId
 * @access  Private (Candidate)
 */
const applyForJob = async (req, res, next) => {
  try {
    const { jobId } = req.params;

    const job = await Job.findById(jobId);
    if (!job) {
      return res.status(404).json({
        success: false,
        message: 'Job position not found.',
      });
    }

    if (job.status !== 'Active') {
      return res.status(400).json({
        success: false,
        message: 'This job posting is no longer active for applications.',
      });
    }

    // Check for duplicate application
    const existingApplication = await Candidate.findOne({
      jobId: job._id,
      $or: [{ userId: req.user._id }, { email: req.user.email }],
    });

    if (existingApplication) {
      return res.status(400).json({
        success: false,
        message: 'You have already applied for this job position.',
      });
    }

    // Get candidate profile
    let user = await User.findById(req.user._id);

    // If candidate has resume file on disk but no skills in DB, auto-parse right now!
    if ((!user.skills || user.skills.length === 0) && user.resumeFile?.path) {
      try {
        const extracted = await parseResumeFile(user.resumeFile.path, job.requiredSkills);
        if (extracted && extracted.skills?.length > 0) {
          user.skills = extracted.skills;
          if (extracted.education) user.education = extracted.education;
          if (extracted.certifications?.length) user.certifications = extracted.certifications;
          if (extracted.projects?.length) user.projects = extracted.projects;
          await user.save();
        }
      } catch (parseErr) {
        console.warn('[Apply] Auto-parse fallback error:', parseErr.message);
      }
    }

    // Create Candidate application record with actual parsed skills
    const application = await Candidate.create({
      name: user.name,
      email: user.email,
      phone: user.phone || '',
      education: user.education || "Bachelor's Degree",
      experience: user.experience || 0,
      skills: user.skills && user.skills.length > 0 ? user.skills : ['General'],
      certifications: user.certifications || [],
      projects: user.projects || [],
      resumeFile: user.resumeFile || null,
      userId: user._id,
      jobId: job._id,
      status: 'Applied',
    });

    // Automatically evaluate resume match score using rule-based scoring engine
    const scoreData = calculateScreeningScore(application, job);

    const screeningResult = await ScreeningResult.findOneAndUpdate(
      { jobId: job._id, candidateId: application._id },
      {
        jobId: job._id,
        candidateId: application._id,
        matchScore: scoreData.matchScore,
        matchedSkills: scoreData.matchedSkills,
        missingSkills: scoreData.missingSkills,
        skillsScore: scoreData.skillsScore,
        experienceScore: scoreData.experienceScore,
        educationScore: scoreData.educationScore,
        certificationScore: scoreData.certificationScore,
        projectScore: scoreData.projectScore,
        explanation: scoreData.explanation,
        strengths: scoreData.strengths,
        skillGaps: scoreData.skillGaps,
        recommendation: scoreData.recommendation,
        status: 'Applied',
      },
      { upsert: true, new: true, setDefaultsOnInsert: true }
    );

    res.status(201).json({
      success: true,
      message: `Successfully submitted your application for "${job.title}"!`,
      application,
      candidate: application,
      data: application,
      screeningResult,
    });
  } catch (error) {
    next(error);
  }
};

/**
 * @desc    Get candidate's submitted applications with personal scores & ranks
 * @route   GET /api/candidate/my-applications
 * @access  Private (Candidate)
 */
const getMyApplications = async (req, res, next) => {
  try {
    const user = await User.findById(req.user._id);

    // If candidate has a resume file on disk but user has no skills or applications have 'General', auto-parse!
    if (user?.resumeFile?.path) {
      const needsSync = !user.skills || user.skills.length === 0;
      if (needsSync) {
        try {
          const extracted = await parseResumeFile(user.resumeFile.path);
          if (extracted && extracted.skills?.length > 0) {
            user.skills = extracted.skills;
            if (extracted.education) user.education = extracted.education;
            if (extracted.certifications?.length) user.certifications = extracted.certifications;
            if (extracted.projects?.length) user.projects = extracted.projects;
            await user.save();
            await syncExtractedDataToApplications(user, extracted);
          }
        } catch (syncErr) {
          console.warn('[getMyApplications] Auto-sync warning:', syncErr.message);
        }
      }
    }

    const applications = await Candidate.find({
      $or: [{ userId: req.user._id }, { email: req.user.email }],
    })
      .populate('jobId')
      .sort({ createdAt: -1 })
      .lean();

    const applicationDetails = await Promise.all(
      applications.map(async (app) => {
        // Fetch personal screening result
        let screeningResult = await ScreeningResult.findOne({
          candidateId: app._id,
          jobId: app.jobId?._id,
        }).lean();

        // If screening result has 0 skills score but candidate has skills, recalculate now
        if (app.jobId && user?.skills?.length > 0 && (!app.skills || app.skills.includes('General') || app.skills.length <= 1)) {
          const candidateDoc = await Candidate.findByIdAndUpdate(
            app._id,
            {
              skills: user.skills,
              education: user.education || app.education,
              certifications: user.certifications?.length ? user.certifications : app.certifications,
              projects: user.projects?.length ? user.projects : app.projects,
              resumeFile: user.resumeFile || app.resumeFile,
            },
            { new: true }
          );

          if (candidateDoc) {
            const scoreData = calculateScreeningScore(candidateDoc, app.jobId);
            screeningResult = await ScreeningResult.findOneAndUpdate(
              { jobId: app.jobId._id, candidateId: app._id },
              {
                matchScore: scoreData.matchScore,
                matchedSkills: scoreData.matchedSkills,
                missingSkills: scoreData.missingSkills,
                skillsScore: scoreData.skillsScore,
                experienceScore: scoreData.experienceScore,
                educationScore: scoreData.educationScore,
                certificationScore: scoreData.certificationScore,
                projectScore: scoreData.projectScore,
                explanation: scoreData.explanation,
                strengths: scoreData.strengths,
                skillGaps: scoreData.skillGaps,
                recommendation: scoreData.recommendation,
              },
              { new: true, upsert: true }
            ).lean();
          }
        }

        // Calculate candidate's rank among all applicants for this job
        let rank = null;
        let totalApplicants = 0;
        if (app.jobId?._id) {
          const allJobResults = await ScreeningResult.find({
            jobId: app.jobId._id,
          })
            .sort({ matchScore: -1 })
            .lean();

          totalApplicants = allJobResults.length;
          const userResultIndex = allJobResults.findIndex(
            (r) => r.candidateId?.toString() === app._id.toString()
          );
          if (userResultIndex !== -1) {
            rank = userResultIndex + 1;
          }
        }

        return {
          ...app,
          screeningResult: screeningResult || null,
          matchScore: screeningResult?.matchScore ?? null,
          matchedSkills: screeningResult?.matchedSkills || [],
          missingSkills: screeningResult?.missingSkills || [],
          strengths: screeningResult?.strengths || [],
          skillGaps: screeningResult?.skillGaps || [],
          explanation: screeningResult?.explanation || 'Pending recruiter review.',
          recommendation: screeningResult?.recommendation || 'Pending Review',
          rank,
          totalApplicants,
        };
      })
    );

    res.status(200).json({
      success: true,
      count: applicationDetails.length,
      data: applicationDetails,
    });
  } catch (error) {
    next(error);
  }
};

module.exports = {
  getCandidateProfile,
  updateCandidateProfile,
  uploadCandidateResume,
  getAvailableJobs,
  applyForJob,
  getMyApplications,
};
