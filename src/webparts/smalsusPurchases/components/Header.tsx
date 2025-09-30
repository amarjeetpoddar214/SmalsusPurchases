
import React from 'react';
import Button from './ui/Button';

interface HeaderProps {
  selectedMonth: string;
  onPreviousMonth: () => void;
  onNextMonth: () => void;
  onAddPurchase: () => void;
  onAddTransaction: () => void;
  onImportTransactions: () => void;
  onExportData: () => void;
}

const Header: React.FC<HeaderProps> = ({ 
  selectedMonth,
  onPreviousMonth,
  onNextMonth,
  onAddPurchase, 
  onAddTransaction, 
  onImportTransactions,
  onExportData,
}) => {
  const formattedMonth = new Date(selectedMonth + '-02').toLocaleString('default', { month: 'long', year: 'numeric' });

  return (
    <header className="bg-slate-900/70 backdrop-blur-md sticky top-0 z-50 border-b border-slate-700">
      <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8">
        <div className="flex items-center justify-between h-20 flex-wrap">
          <div className="flex items-center space-x-2">
            <svg xmlns="http://www.w3.org/2000/svg" className="h-8 w-8 text-indigo-400" fill="none" viewBox="0 0 24 24" stroke="currentColor">
              <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 8c-1.657 0-3 .895-3 2s1.343 2 3 2 3 .895 3 2-1.343 2-3 2m0-8c1.11 0 2.08.402 2.599 1M12 8V7m0 1v.01" />
              <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M17.618 17.618A10 10 0 115.636 5.636m11.982 11.982A10 10 0 015.636 5.636m11.982 11.982L19 19m-1.382-1.382a10 10 0 01-11.982-11.982" />
            </svg>
            <h1 className="text-2xl font-bold text-white">Gemini Purchase Pilot</h1>
          </div>
          <div className="flex items-center gap-2">
            <Button onClick={onImportTransactions} variant="secondary" className="hidden sm:inline-flex">
              <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 mr-2" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
                <path strokeLinecap="round" strokeLinejoin="round" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-8l-4-4m0 0L8 8m4-4v12" />
              </svg>
              Import
            </Button>
            <Button onClick={onExportData} variant="secondary" className="hidden sm:inline-flex">
               <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 mr-2" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
                <path strokeLinecap="round" strokeLinejoin="round" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4" />
              </svg>
              Export
            </Button>
            <Button onClick={onAddTransaction} variant="secondary">
              Add Transaction
            </Button>
            <Button onClick={onAddPurchase} variant="primary">
              Add Purchase
            </Button>
          </div>
        </div>
        <div className="flex items-center justify-center py-2">
            <Button onClick={onPreviousMonth} size="icon" variant="ghost" aria-label="Previous month">
              <svg xmlns="http://www.w3.org/2000/svg" className="h-5 w-5" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
                <path strokeLinecap="round" strokeLinejoin="round" d="M15 19l-7-7 7-7" />
              </svg>
            </Button>
            <span className="font-semibold text-lg text-white mx-4 w-40 text-center">{formattedMonth}</span>
            <Button onClick={onNextMonth} size="icon" variant="ghost" aria-label="Next month">
              <svg xmlns="http://www.w3.org/2000/svg" className="h-5 w-5" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
                <path strokeLinecap="round" strokeLinejoin="round" d="M9 5l7 7-7 7" />
              </svg>
            </Button>
        </div>
      </div>
    </header>
  );
};

export default Header;
