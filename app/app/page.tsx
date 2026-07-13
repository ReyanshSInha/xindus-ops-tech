'use client';

import { useState } from 'react';
import ACASFiling from '@/components/ACASFiling';
import LHRPreAlert from '@/components/LHRPreAlert';

export default function Home() {
  const [activeTab, setActiveTab] = useState('acas');

  return (
    <div className="min-h-screen bg-orange-50">
      <nav className="bg-white border-b border-orange-200">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8">
          <div className="flex space-x-8">
            <button
              onClick={() => setActiveTab('acas')}
              className={`py-4 px-1 border-b-2 font-medium text-sm ${
                activeTab === 'acas'
                  ? 'border-orange-500 text-orange-600'
                  : 'border-transparent text-gray-500 hover:text-gray-700 hover:border-gray-300'
              }`}
            >
              ACAS Filing
            </button>
            <button
              onClick={() => setActiveTab('lhr')}
              className={`py-4 px-1 border-b-2 font-medium text-sm ${
                activeTab === 'lhr'
                  ? 'border-orange-500 text-orange-600'
                  : 'border-transparent text-gray-500 hover:text-gray-700 hover:border-gray-300'
              }`}
            >
              LHR Pre-Alert
            </button>
          </div>
        </div>
      </nav>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
        {activeTab === 'acas' && <ACASFiling />}
        {activeTab === 'lhr' && <LHRPreAlert />}
      </main>
    </div>
  );
}
