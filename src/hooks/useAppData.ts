import { useState, useEffect, useCallback } from 'react';
import { Purchase, BankTransaction } from '../webparts/smalsusPurchases/components/types';
import { Web } from 'sp-pnp-js';

export interface MonthlyData {
    purchases: Purchase[];
    transactions: BankTransaction[];
}

export interface AppData {
    [key: string]: MonthlyData; // YYYY-MM
}


const APP_DATA_KEY = 'gemini-purchase-pilot-data';

const uuidv4 = () => {
    return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function (c) {
        const r = Math.random() * 16 | 0, v = c === 'x' ? r : (r & 0x3 | 0x8);
        return v.toString(16);
    });
}



// Helper to ensure amounts are numbers when loading from storage, which fixes downstream bugs.
const sanitizePurchases = (purchases: Purchase[]): Purchase[] => {
    if (!purchases) return [];
    return purchases.map(p => ({
        ...p,
        amount: Number(p.amount)
    }));
};

const sanitizeTransactions = (transactions: BankTransaction[]): BankTransaction[] => {
    if (!transactions) return [];
    return transactions.map(t => ({
        ...t,
        amount: Number(t.amount)
    }));
};

export const useAppData = () => {
    const [appData, setAppData] = useState<AppData>({});
    const [isLoaded, setIsLoaded] = useState(false);



    const fetchAppDataFromSP = async () => {
        try {
            const web = new Web('https://smalsusinfolabs.sharepoint.com/team');

            // Fetch Purchases
            const purchasesRes = await web.lists.getById('7d715f3f-07d9-49db-8096-d91353f74ff0')
                .items
                .select('Id', 'Title', 'amount', 'date', 'category', 'matchTransaction/Id', 'matchTransaction/Title')
                .expand('matchTransaction')
                .getAll();
            console.log('Purchase List', purchasesRes);

            const mappedPurchases: Purchase[] = purchasesRes.map(item => ({
                id: `p-${item.Id}`,
                name: item.Title,
                amount: Number(item.amount),
                date: new Date(item.date).toISOString().slice(0, 10),
                category: item.category || 'Other',
                matchedBankTransactionId: item.matchTransaction?.Id || null,
                matchedBankTransactionTitle: item.matchTransaction?.Title || ''
            }));

            // Fetch Transactions
            const transactionsRes = await web.lists.getById('7e3c5763-d0f0-4991-9173-d2caae90709f').items.getAll();
            console.log('Transaction List', transactionsRes);

            const mappedTransactions: BankTransaction[] = transactionsRes.map(item => ({
                id: `t-${item.Id}`,
                description: item.Title,
                amount: Number(item.amount),
                date: new Date(item.date).toISOString().slice(0, 10),
                type: (item.typeChoice || 'debit').toLowerCase() === 'credit' ? 'credit' : 'debit'
            }));

            // Convert to AppData grouped by month
            const newAppData: AppData = {};

            mappedPurchases.forEach(p => {
                const monthKey = p.date.slice(0, 7);
                if (!newAppData[monthKey]) newAppData[monthKey] = { purchases: [], transactions: [] };
                newAppData[monthKey].purchases.push(p);
            });

            mappedTransactions.forEach(t => {
                const monthKey = t.date.slice(0, 7);
                if (!newAppData[monthKey]) newAppData[monthKey] = { purchases: [], transactions: [] };
                newAppData[monthKey].transactions.push(t);
            });

            // Sort each month's purchases and transactions by date
            Object.keys(newAppData).forEach(month => {
                newAppData[month].purchases.sort((a, b) => new Date(b.date).getTime() - new Date(a.date).getTime());
                newAppData[month].transactions.sort((a, b) => new Date(b.date).getTime() - new Date(a.date).getTime());
            });

            // Set state
            setAppData(newAppData);
            localStorage.setItem(APP_DATA_KEY, JSON.stringify(newAppData));

        } catch (error) {
            console.error('Error fetching data from SharePoint', error);
        }
    };


    useEffect(() => {
        const loadData = async () => {
            try {
                await fetchAppDataFromSP(); // primary: fetch fresh data from SharePoint
            } catch (err) {
                // fallback: load from localStorage if SharePoint fails
                const storedData = localStorage.getItem(APP_DATA_KEY);
                if (storedData) {
                    const parsedData: AppData = JSON.parse(storedData);
                    const sanitizedData: AppData = {};
                    for (const month in parsedData) {
                        sanitizedData[month] = {
                            purchases: sanitizePurchases(parsedData[month].purchases),
                            transactions: sanitizeTransactions(parsedData[month].transactions)
                        };
                    }
                    setAppData(sanitizedData);
                }
            } finally {
                setIsLoaded(true); // mark data as loaded in any case
            }
        };

        loadData();
    }, []);


    useEffect(() => {
        if (isLoaded) {
            localStorage.setItem(APP_DATA_KEY, JSON.stringify(appData));
        }
    }, [appData, isLoaded]);

    const getMonthKey = (date: string) => date.slice(0, 7); // YYYY-MM

    const addPurchase = useCallback(
        async (purchaseData: Omit<Purchase, 'id'>) => {
            setIsLoaded(false); // show loading while saving

            try {
                // 1. Connect to SharePoint
                const web = new Web('https://smalsusinfolabs.sharepoint.com/team');

                // 2. Save to SharePoint (replace GUID with your Purchases list ID)
                const spItem = await web.lists
                    .getById('7d715f3f-07d9-49db-8096-d91353f74ff0')
                    .items.add({
                        Title: purchaseData.name,   // SharePoint "Title" column
                        amount: purchaseData.amount,
                        date: purchaseData.date,
                        category: purchaseData.category,
                        matchTransactionId: purchaseData.matchedBankTransactionId || null // lookup field (if exists)
                    });

                // 3. Map SP item to Purchase type
                const newPurchase: Purchase = {
                    id: `p-${spItem.data.Id}`, // use real SharePoint Id
                    name: purchaseData.name,
                    amount: purchaseData.amount,
                    date: purchaseData.date,
                    category: purchaseData.category,
                    matchedBankTransactionId: purchaseData.matchedBankTransactionId || null,
                    matchedBankTransactionTitle: purchaseData.matchedBankTransactionTitle || ''
                };

                // 4. Add into state grouped by month
                const monthKey = getMonthKey(newPurchase.date);
                setAppData(prev => {
                    const newAppData = { ...prev };
                    const monthData = newAppData[monthKey] || { purchases: [], transactions: [] };
                    monthData.purchases = [...monthData.purchases, newPurchase].sort(
                        (a, b) => new Date(b.date).getTime() - new Date(a.date).getTime()
                    );
                    newAppData[monthKey] = monthData;
                    return newAppData;
                });
            } catch (error) {
                console.error("Error adding purchase:", error);
                alert("Failed to add purchase. Please try again.");
            } finally {
                setIsLoaded(true); // stop loading
            }
        },
        []
    );


    const updatePurchase = useCallback(
        async (updatedPurchase: Purchase) => {
            setIsLoaded(false); // show loading

            try {
                // 1. Update SharePoint first
                const web = new Web('https://smalsusinfolabs.sharepoint.com/team');
                await web.lists
                    .getById('7d715f3f-07d9-49db-8096-d91353f74ff0') // Purchases list ID
                    .items.getById(Number(updatedPurchase.id.replace('p-', '')))
                    .update({
                        Title: updatedPurchase.name,
                        amount: updatedPurchase.amount,
                        date: updatedPurchase.date,
                        category: updatedPurchase.category,
                        matchTransactionId: updatedPurchase.matchedBankTransactionId || null
                    });

                // 2. Update local state
                setAppData(prev => {
                    const newAppData = { ...prev };

                    // Remove purchase from all months (handles date change)
                    for (const month in newAppData) {
                        if (Object.prototype.hasOwnProperty.call(newAppData, month)) {
                            newAppData[month].purchases = newAppData[month].purchases.filter(
                                p => p.id !== updatedPurchase.id
                            );
                        }
                    }

                    // Add updated purchase to the correct month
                    const monthKey = getMonthKey(updatedPurchase.date);
                    const monthData = newAppData[monthKey] || { purchases: [], transactions: [] };
                    monthData.purchases = [...monthData.purchases, updatedPurchase].sort(
                        (a, b) => new Date(b.date).getTime() - new Date(a.date).getTime()
                    );
                    newAppData[monthKey] = monthData;

                    return newAppData;
                });

            } catch (error) {
                console.error('Error updating purchase:', error);
                alert('Failed to update purchase. Please try again.');
            } finally {
                setIsLoaded(true); // stop loading
            }
        },
        []
    );


    const deletePurchase = useCallback(
        async (purchaseToDelete: Purchase) => {
            setIsLoaded(false); // show loading while deleting

            try {
                const web = new Web('https://smalsusinfolabs.sharepoint.com/team');

                // 1. Delete from SharePoint
                await web.lists
                    .getById('7d715f3f-07d9-49db-8096-d91353f74ff0') // Purchases list ID
                    .items.getById(Number(purchaseToDelete.id.replace('p-', '')))
                    .delete();

                // 2. Update local state only after successful deletion
                setAppData(prev => {
                    const newAppData = { ...prev };
                    const monthKey = getMonthKey(purchaseToDelete.date);
                    const monthData = newAppData[monthKey];
                    if (monthData) {
                        monthData.purchases = monthData.purchases.filter(
                            p => p.id !== purchaseToDelete.id
                        );
                        newAppData[monthKey] = { ...monthData };
                    }
                    return newAppData;
                });

            } catch (error) {
                console.error('Error deleting purchase:', error);
                alert('Failed to delete purchase. Please try again.');
            } finally {
                setIsLoaded(true); // stop loading
            }
        },
        []
    );


    const addTransaction = useCallback(
        async (transactionData: Omit<BankTransaction, 'id' | 'matchedPurchaseId'>) => {
            setIsLoaded(false); // show loading until transaction is saved

            try {
                const newTransaction: BankTransaction = {
                    ...transactionData,
                    id: uuidv4(), // temporary ID until SharePoint gives one
                    matchedPurchaseId: null
                };

                const web = new Web('https://smalsusinfolabs.sharepoint.com/team');
                const spItem = await web.lists.getById('7e3c5763-d0f0-4991-9173-d2caae90709f').items.add({
                    Title: newTransaction.description,
                    amount: newTransaction.amount,
                    date: newTransaction.date,
                    typeChoice: newTransaction.type
                });

                newTransaction.id = spItem.data.Id.toString();

                const monthKey = getMonthKey(newTransaction.date);
                setAppData(prev => {
                    const newAppData = { ...prev };
                    const monthData = newAppData[monthKey] || { purchases: [], transactions: [] };
                    monthData.transactions = [...monthData.transactions, newTransaction].sort(
                        (a, b) => new Date(b.date).getTime() - new Date(a.date).getTime()
                    );
                    newAppData[monthKey] = monthData;
                    return newAppData;
                });
            } catch (error) {
                console.error("Error adding transaction:", error);
                alert("Failed to add transaction. Please try again.");
            } finally {
                setIsLoaded(true); // stop loading
            }
        },
        []
    );



    const addMultipleTransactions = useCallback(
        async (transactionsData: Omit<BankTransaction, 'id' | 'matchedPurchaseId'>[]) => {
            setIsLoaded(false);

            try {
                const web = new Web('https://smalsusinfolabs.sharepoint.com/team');

                const newTransactions: BankTransaction[] = [];

                // 1️⃣ Add each transaction to SharePoint
                for (const transactionData of transactionsData) {
                    const spItem = await web.lists
                        .getById('7e3c5763-d0f0-4991-9173-d2caae90709f')
                        .items.add({
                            Title: transactionData.description,
                            amount: transactionData.amount,
                            date: transactionData.date,
                            typeChoice: transactionData.type
                        });

                    const newTransaction: BankTransaction = {
                        ...transactionData,
                        id: `t-${spItem.data.Id}`, // Use SharePoint ID
                        matchedPurchaseId: null
                    };

                    newTransactions.push(newTransaction);
                }

                // 2️⃣ Add all new transactions into state grouped by month
                setAppData(prev => {
                    const newAppData = { ...prev };

                    newTransactions.forEach(t => {
                        const monthKey = getMonthKey(t.date);
                        const monthData = newAppData[monthKey] || { purchases: [], transactions: [] };
                        monthData.transactions.push(t);
                        // sort newest first
                        monthData.transactions.sort((a, b) => new Date(b.date).getTime() - new Date(a.date).getTime());
                        newAppData[monthKey] = monthData;
                    });

                    return newAppData;
                });
            } catch (error) {
                console.error('Error adding multiple transactions:', error);
                alert('Failed to add multiple transactions. Please try again.');
            } finally {
                setIsLoaded(true);
            }
        },
        []
    );


    const updateTransaction = useCallback(
        async (updatedTransaction: BankTransaction) => {
            setIsLoaded(false); // show loading

            try {
                const web = new Web('https://smalsusinfolabs.sharepoint.com/team');

                // 1️⃣ Update SharePoint
                await web.lists
                    .getById('7e3c5763-d0f0-4991-9173-d2caae90709f') // Transactions list ID
                    .items.getById(Number(updatedTransaction.id.replace('t-', '')))
                    .update({
                        Title: updatedTransaction.description,
                        amount: updatedTransaction.amount,
                        date: updatedTransaction.date,
                        typeChoice: updatedTransaction.type
                    });

                // 2️⃣ Update local state
                setAppData(prev => {
                    const newAppData = { ...prev };

                    // Remove transaction from all months
                    for (const month in newAppData) {
                        if (Object.prototype.hasOwnProperty.call(newAppData, month)) {
                            newAppData[month].transactions = newAppData[month].transactions.filter(
                                t => t.id !== updatedTransaction.id
                            );
                        }
                    }

                    // Add to correct month
                    const monthKey = getMonthKey(updatedTransaction.date);
                    const monthData = newAppData[monthKey] || { purchases: [], transactions: [] };
                    monthData.transactions = [...monthData.transactions, updatedTransaction].sort(
                        (a, b) => new Date(b.date).getTime() - new Date(a.date).getTime()
                    );
                    newAppData[monthKey] = monthData;

                    return newAppData;
                });
            } catch (error) {
                console.error('Error updating transaction:', error);
                alert('Failed to update transaction. Please try again.');
            } finally {
                setIsLoaded(true); // stop loading
            }
        },
        []
    );



    return { appData, isLoaded, addPurchase, updatePurchase, deletePurchase, addTransaction, updateTransaction, addMultipleTransactions };
};