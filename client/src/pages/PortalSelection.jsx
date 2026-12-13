import React from 'react';
import { useNavigate } from 'react-router-dom';
import { useAuth } from '../context/AuthContext';
import {
  UserCheck,
  Briefcase,
  CheckCircle2,
  ArrowRight,
} from 'lucide-react';

export const PortalSelection = () => {
  const navigate = useNavigate();
  const { isAuthenticated, isCandidate, isRecruiter, user } = useAuth();

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col justify-between">
      {/* Top Banner Navigation */}
      <header className="border-b border-slate-200 bg-white/95 sticky top-0 z-20 backdrop-blur">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-indigo-600 text-white font-black text-sm shadow-md shadow-indigo-100">

            </div>
            <div>
              <h1 className="text-base sm:text-lg font-bold text-slate-900 tracking-tight leading-none">
                Resume Screening and Ranking System Using AI
              </h1>
              <p className="text-[11px] text-slate-500 font-medium">
                Dual-Portal Recruitment Platform
              </p>
            </div>
          </div>

          {/* User state indicator */}
          {isAuthenticated && (
            <div className="flex items-center gap-3">
              <span className="hidden sm:inline-block text-xs font-medium text-slate-600">
                Logged in as <strong className="text-slate-800">{user?.name}</strong> ({user?.role})
              </span>
              <button
                onClick={() =>
                  navigate(isCandidate ? '/candidate/dashboard' : '/recruiter/dashboard')
                }
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-indigo-600 text-white text-xs font-semibold shadow hover:bg-indigo-700 transition"
              >
                Go to My Portal
                <ArrowRight className="w-3.5 h-3.5" />
              </button>
            </div>
          )}
        </div>
      </header>

      {/* Main Hero & Portal Options */}
      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-10 sm:py-16 flex-1 flex flex-col justify-center">


        {/* Portals Cards Grid */}
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-8 max-w-4xl mx-auto w-full">
          {/* Card 1: Candidate Portal */}
          <div className="relative group bg-white rounded-3xl border-2 border-slate-200 hover:border-blue-400 p-8 shadow-lg hover:shadow-2xl transition-all flex flex-col justify-between">
            <div>
              <div className="flex items-center justify-between mb-6">
                <div className="flex h-14 w-14 items-center justify-center rounded-2xl bg-blue-50 text-blue-600 border border-blue-200 group-hover:bg-blue-600 group-hover:text-white transition-colors">
                  <UserCheck className="w-7 h-7" />
                </div>
                <span className="px-3 py-1 rounded-full bg-blue-100 text-blue-800 text-xs font-bold uppercase tracking-wider">
                  For Job Seekers
                </span>
              </div>

              <h3 className="text-2xl font-bold text-slate-900 group-hover:text-blue-700 transition-colors">
                Candidate Portal
              </h3>
              <p className="mt-2 text-sm text-slate-600 leading-relaxed">
                Upload your resume, apply for jobs, and view your AI match score and ranking.
              </p>

              {/* Feature Highlights */}
              <div className="mt-6 space-y-2.5">
                {[
                  'Upload PDF or DOCX resumes',
                  '1-Click job applications',
                  'AI match score & skill breakdown',
                  'Application tracking & ranking',
                ].map((feat, idx) => (
                  <div key={idx} className="flex items-center gap-2.5 text-xs text-slate-700 font-medium">
                    <CheckCircle2 className="w-4 h-4 text-blue-600 flex-shrink-0" />
                    <span>{feat}</span>
                  </div>
                ))}
              </div>
            </div>

            {/* Action Buttons */}
            <div className="mt-8 pt-6 border-t border-slate-100 space-y-3">
              <button
                onClick={() => navigate('/candidate/login')}
                className="w-full flex items-center justify-center gap-2 py-3.5 px-4 rounded-xl bg-blue-600 text-white font-semibold text-sm hover:bg-blue-700 shadow-md shadow-blue-100 transition"
              >
                <span>Candidate Sign In</span>
                <ArrowRight className="w-4 h-4" />
              </button>
              <button
                onClick={() => navigate('/candidate/register')}
                className="w-full flex items-center justify-center gap-2 py-3 px-4 rounded-xl border border-blue-200 bg-blue-50/60 text-blue-700 font-semibold text-sm hover:bg-blue-100/70 transition"
              >
                <span>Create Account</span>
              </button>
            </div>
          </div>

          {/* Card 2: Recruiter Portal */}
          <div className="relative group bg-white rounded-3xl border-2 border-slate-200 hover:border-indigo-500 p-8 shadow-lg hover:shadow-2xl transition-all flex flex-col justify-between">
            <div>
              <div className="flex items-center justify-between mb-6">
                <div className="flex h-14 w-14 items-center justify-center rounded-2xl bg-indigo-50 text-indigo-600 border border-indigo-200 group-hover:bg-indigo-600 group-hover:text-white transition-colors">
                  <Briefcase className="w-7 h-7" />
                </div>
                <span className="px-3 py-1 rounded-full bg-indigo-100 text-indigo-800 text-xs font-bold uppercase tracking-wider">
                  For Hiring Teams
                </span>
              </div>

              <h3 className="text-2xl font-bold text-slate-900 group-hover:text-indigo-700 transition-colors">
                Recruiter Portal
              </h3>
              <p className="mt-2 text-sm text-slate-600 leading-relaxed">
                Post jobs, screen applicant resumes with AI, and review rankings.
              </p>

              {/* Feature Highlights */}
              <div className="mt-6 space-y-2.5">
                {[
                  'Post & manage job openings',
                  'Automated AI resume screening',
                  'Candidate leaderboards & ranking',
                  'Hiring pipeline management',
                ].map((feat, idx) => (
                  <div key={idx} className="flex items-center gap-2.5 text-xs text-slate-700 font-medium">
                    <CheckCircle2 className="w-4 h-4 text-indigo-600 flex-shrink-0" />
                    <span>{feat}</span>
                  </div>
                ))}
              </div>
            </div>

            {/* Action Buttons */}
            <div className="mt-8 pt-6 border-t border-slate-100 space-y-3">
              <button
                onClick={() => navigate('/recruiter/login')}
                className="w-full flex items-center justify-center gap-2 py-3.5 px-4 rounded-xl bg-indigo-600 text-white font-semibold text-sm hover:bg-indigo-700 shadow-md shadow-indigo-100 transition"
              >
                <span>Recruiter Sign In</span>
                <ArrowRight className="w-4 h-4" />
              </button>
              <button
                onClick={() => navigate('/recruiter/register')}
                className="w-full flex items-center justify-center gap-2 py-3 px-4 rounded-xl border border-indigo-200 bg-indigo-50/60 text-indigo-700 font-semibold text-sm hover:bg-indigo-100/70 transition"
              >
                <span>Register Account</span>
              </button>
            </div>
          </div>
        </div>
      </main>

      {/* Footer */}
      <footer className="border-t border-slate-200 bg-white py-4">
        <div className="max-w-7xl mx-auto px-4 text-center text-xs text-slate-500">
          <p className="font-medium text-slate-600">
            Resume Screening and Ranking System Using AI
          </p>
        </div>
      </footer>
    </div>
  );
};

export default PortalSelection;
