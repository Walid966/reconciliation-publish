// متغيرات عامة لتخزين بيانات الملفات
let providerData = [];
let merchantData = [];
let matchedTransactions = [];
let unmatchedProviderTransactions = [];
let unmatchedMerchantTransactions = [];
let summaryData = {};
let providerHeaders = [];
let merchantHeaders = [];

// عند تحميل الصفحة
document.addEventListener('DOMContentLoaded', function() {
    // تحديث اسم الملف عند اختياره
    document.getElementById('provider-file').addEventListener('change', function() {
        const fileName = this.files[0] ? this.files[0].name : 'لم يتم اختيار ملف';
        document.getElementById('provider-file-name').textContent = fileName;
        checkFiles();
    });
    
    document.getElementById('merchant-file').addEventListener('change', function() {
        const fileName = this.files[0] ? this.files[0].name : 'لم يتم اختيار ملف';
        document.getElementById('merchant-file-name').textContent = fileName;
        checkFiles();
    });
    
    // التحقق من وجود الملفات لتفعيل زر المطابقة
    function checkFiles() {
        const providerFile = document.getElementById('provider-file').files[0];
        const merchantFile = document.getElementById('merchant-file').files[0];
        
        document.getElementById('reconcile-btn').disabled = !(providerFile && merchantFile);
    }
    
    // التبديل بين علامات التبويب
    const tabs = document.querySelectorAll('.tab');
    tabs.forEach(tab => {
        tab.addEventListener('click', function() {
            // إزالة الفئة النشطة من جميع علامات التبويب
            tabs.forEach(t => t.classList.remove('active'));
            document.querySelectorAll('.tab-content').forEach(content => {
                content.classList.remove('active');
            });
            
            // إضافة الفئة النشطة للعلامة المحددة
            this.classList.add('active');
            document.getElementById(`${this.dataset.tab}-tab`).classList.add('active');
        });
    });
    
    // إضافة حدث النقر لزر المطابقة
    document.getElementById('reconcile-btn').addEventListener('click', startReconciliation);
    
    // إضافة أحداث النقر لأزرار التصدير
    document.getElementById('export-matched').addEventListener('click', function() {
        exportToExcel(matchedTransactions, 'matched_transactions');
    });
    
    document.getElementById('export-unmatched-provider').addEventListener('click', function() {
        exportToExcel(unmatchedProviderTransactions, 'unmatched_provider_transactions');
    });
    
    document.getElementById('export-unmatched-merchant').addEventListener('click', function() {
        exportToExcel(unmatchedMerchantTransactions, 'unmatched_merchant_transactions');
    });
    
    document.getElementById('export-summary').addEventListener('click', function() {
        exportSummaryToExcel();
    });
});

// وظيفة بدء المطابقة
async function startReconciliation() {
    // إظهار حالة التحميل
    const statusElement = document.getElementById('status');
    statusElement.textContent = 'جاري معالجة الملفات...';
    statusElement.className = 'status success';
    
    try {
        // قراءة ملفات Excel
        const providerFile = document.getElementById('provider-file').files[0];
        const merchantFile = document.getElementById('merchant-file').files[0];
        
        // قراءة بيانات الملفات
        providerData = await readExcelFile(providerFile);
        merchantData = await readExcelFile(merchantFile);
        
        // التحقق من وجود بيانات
        if (!providerData.length || !merchantData.length) {
            throw new Error('أحد الملفات فارغ أو لا يحتوي على بيانات صالحة');
        }
        
        // إظهار قسم معلومات المطابقة للسماح للمستخدم باختيار الأعمدة
        document.getElementById('matching-info').style.display = 'block';
        
        // إضافة زر جديد للمتابعة بعد اختيار الأعمدة
        const continueBtn = document.createElement('button');
        continueBtn.id = 'continue-btn';
        continueBtn.textContent = 'متابعة المطابقة';
        continueBtn.className = 'continue-btn';
        
        // إضافة الزر إلى قسم معلومات المطابقة
        const matchingInfoSection = document.getElementById('matching-info');
        if (!document.getElementById('continue-btn')) {
            matchingInfoSection.appendChild(continueBtn);
        }
        
        // إضافة حدث النقر لزر المتابعة
        continueBtn.addEventListener('click', function() {
            // تنفيذ المطابقة
            performReconciliation();
            
            // عرض النتائج
            displayResults();
            
            // تحديث حالة النجاح
            statusElement.textContent = 'تمت المطابقة بنجاح!';
            statusElement.className = 'status success';
            
            // إظهار قسم النتائج
            document.getElementById('results-section').style.display = 'block';
        });
        
        // تحديث حالة النجاح
        statusElement.textContent = 'تم تحميل البيانات بنجاح. يرجى اختيار الأعمدة للمطابقة ثم الضغط على زر "متابعة المطابقة"';
        
    } catch (error) {
        console.error('خطأ في المطابقة:', error);
        statusElement.textContent = `حدث خطأ: ${error.message}`;
        statusElement.className = 'status error';
    }
}

// وظيفة قراءة ملف Excel
async function readExcelFile(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        
        reader.onload = function(e) {
            try {
                const data = e.target.result;
                const workbook = XLSX.read(data, { type: 'array' });
                
                // افتراض أن البيانات موجودة في الورقة الأولى
                const firstSheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[firstSheetName];
                
                // تحويل البيانات إلى مصفوفة من الكائنات
                const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
                
                // التحقق من وجود عناوين للأعمدة
                if (jsonData.length < 2) {
                    reject(new Error('الملف لا يحتوي على بيانات كافية'));
                    return;
                }
                
                // استخراج عناوين الأعمدة (الصف الأول)
                const headers = jsonData[0];
                
                // تحويل البيانات إلى مصفوفة من الكائنات
                const rows = [];
                for (let i = 1; i < jsonData.length; i++) {
                    const row = {};
                    const currentRow = jsonData[i];
                    
                    // تجاهل الصفوف الفارغة
                    if (currentRow.length === 0) continue;
                    
                    // ربط قيم الصف بعناوين الأعمدة
                    for (let j = 0; j < headers.length; j++) {
                        row[headers[j]] = currentRow[j];
                    }
                    
                    rows.push(row);
                }
                
                // تحديث القوائم المنسدلة إذا كان هذا ملف المزود أو التاجر
                const providerFileInput = document.getElementById('provider-file');
                const merchantFileInput = document.getElementById('merchant-file');
                
                if (file === providerFileInput.files[0]) {
                    providerHeaders = headers;
                    updateColumnDropdown('provider-column', headers);
                    updateColumnDropdown('provider-amount-column', headers);
                } else if (file === merchantFileInput.files[0]) {
                    merchantHeaders = headers;
                    updateColumnDropdown('merchant-column', headers);
                    updateColumnDropdown('merchant-amount-column', headers);
                }
                
                resolve(rows);
                
            } catch (error) {
                reject(error);
            }
        };
        
        reader.onerror = function() {
            reject(new Error('فشل في قراءة الملف'));
        };
        
        reader.readAsArrayBuffer(file);
    });
}

// وظيفة تحديث القائمة المنسدلة بعناوين الأعمدة
function updateColumnDropdown(dropdownId, headers) {
    const dropdown = document.getElementById(dropdownId);
    dropdown.innerHTML = '<option value="">-- اختر العمود --</option>';
    
    // إضافة خيارات من عناوين الأعمدة
    headers.forEach(header => {
        const option = document.createElement('option');
        option.value = header;
        option.textContent = header;
        dropdown.appendChild(option);
    });
    
    // تفعيل القائمة المنسدلة
    dropdown.disabled = false;
}

// وظيفة تنفيذ المطابقة
function performReconciliation() {
    // إعادة تعيين مصفوفات النتائج
    matchedTransactions = [];
    unmatchedProviderTransactions = [];
    unmatchedMerchantTransactions = [];
    
    // الحصول على الأعمدة المختارة من قبل المستخدم
    const providerColumnSelect = document.getElementById('provider-column');
    const merchantColumnSelect = document.getElementById('merchant-column');
    const providerAmountColumnSelect = document.getElementById('provider-amount-column');
    const merchantAmountColumnSelect = document.getElementById('merchant-amount-column');
    
    let providerTransactionIdField, merchantTransactionIdField;
    let providerAmountField, merchantAmountField;
    
    // التحقق من اختيار المستخدم للأعمدة المعرف
    if (providerColumnSelect.value && merchantColumnSelect.value) {
        // استخدام الأعمدة المختارة من قبل المستخدم
        providerTransactionIdField = providerColumnSelect.value;
        merchantTransactionIdField = merchantColumnSelect.value;
    } else {
        // البحث عن العمود المشترك بين الملفين تلقائيًا
        const commonField = findCommonField(providerData[0], merchantData[0]);
        
        // إذا لم يتم العثور على عمود مشترك، استخدم الطريقة القديمة
        providerTransactionIdField = commonField.provider || findTransactionIdField(providerData[0]);
        merchantTransactionIdField = commonField.merchant || findTransactionIdField(merchantData[0]);
        
        // تحديث القوائم المنسدلة بالقيم المكتشفة تلقائيًا
        if (providerTransactionIdField && providerHeaders.includes(providerTransactionIdField)) {
            providerColumnSelect.value = providerTransactionIdField;
        }
        
        if (merchantTransactionIdField && merchantHeaders.includes(merchantTransactionIdField)) {
            merchantColumnSelect.value = merchantTransactionIdField;
        }
    }
    
    // التحقق من اختيار المستخدم لأعمدة القيمة
    if (providerAmountColumnSelect.value && merchantAmountColumnSelect.value) {
        // استخدام أعمدة القيمة المختارة من قبل المستخدم
        providerAmountField = providerAmountColumnSelect.value;
        merchantAmountField = merchantAmountColumnSelect.value;
    } else {
        // تحديد عمود المبلغ في كل ملف تلقائيًا
        providerAmountField = findAmountField(providerData[0]);
        merchantAmountField = findAmountField(merchantData[0]);
        
        // تحديث القوائم المنسدلة بالقيم المكتشفة تلقائيًا
        if (providerAmountField && providerHeaders.includes(providerAmountField)) {
            providerAmountColumnSelect.value = providerAmountField;
        }
        
        if (merchantAmountField && merchantHeaders.includes(merchantAmountField)) {
            merchantAmountColumnSelect.value = merchantAmountField;
        }
    }
    
    // تحديث قسم معلومات المطابقة بالأعمدة المستخدمة
    const matchingInfoElement = document.querySelector('#matching-info p');
    matchingInfoElement.innerHTML = `تتم المطابقة باستخدام: <br>
        <strong>المعرف:</strong> ${providerTransactionIdField} (المزود) و ${merchantTransactionIdField} (التاجر)<br>
        <strong>القيمة:</strong> ${providerAmountField} (المزود) و ${merchantAmountField} (التاجر)`;
    
    // تحديث حالة المطابقة
    document.getElementById('status').textContent = `جاري المطابقة باستخدام الأعمدة المحددة...`;
    
    // تحديد عمود التاريخ في كل ملف
    const providerDateField = findDateField(providerData[0]);
    const merchantDateField = findDateField(merchantData[0]);
    
    // إنشاء خريطة للعمليات من ملف المزود
    const providerTransactionsMap = new Map();
    providerData.forEach(transaction => {
        const transactionId = transaction[providerTransactionIdField];
        if (transactionId) {
            providerTransactionsMap.set(transactionId.toString(), transaction);
        }
    });
    
    // مطابقة عمليات التجار مع عمليات المزود
    const matchedMerchantIds = new Set();
    merchantData.forEach(merchantTransaction => {
        const transactionId = merchantTransaction[merchantTransactionIdField];
        
        if (transactionId && providerTransactionsMap.has(transactionId.toString())) {
            const providerTransaction = providerTransactionsMap.get(transactionId.toString());
            
            // حساب الفرق في المبلغ باستخدام الأعمدة المحددة من قبل المستخدم
            const providerAmount = parseFloat(providerTransaction[providerAmountField] || 0);
            const merchantAmount = parseFloat(merchantTransaction[merchantAmountField] || 0);
            const difference = merchantAmount - providerAmount;
            
            // إضافة إلى العمليات المتطابقة
            matchedTransactions.push({
                transactionId: transactionId,
                providerDate: providerTransaction[providerDateField],
                providerAmount: providerAmount,
                merchantDate: merchantTransaction[merchantDateField],
                merchantAmount: merchantAmount,
                difference: difference,
                providerTransaction: providerTransaction,
                merchantTransaction: merchantTransaction
            });
            
            // إضافة معرف العملية إلى مجموعة العمليات المتطابقة
            matchedMerchantIds.add(transactionId.toString());
            
            // إزالة العملية من خريطة المزود
            providerTransactionsMap.delete(transactionId.toString());
        } else {
            // إضافة إلى عمليات التجار غير المتطابقة
            unmatchedMerchantTransactions.push(merchantTransaction);
        }
    });
    
    // إضافة العمليات المتبقية في خريطة المزود إلى العمليات غير المتطابقة
    providerTransactionsMap.forEach(transaction => {
        unmatchedProviderTransactions.push(transaction);
    });
    
    // حساب ملخص المطابقة باستخدام الأعمدة المحددة من قبل المستخدم
    calculateSummary(providerAmountField, merchantAmountField);
}

// وظيفة البحث عن عمود مشترك بين الملفين
function findCommonField(providerTransaction, merchantTransaction) {
    const providerFields = Object.keys(providerTransaction);
    const merchantFields = Object.keys(merchantTransaction);
    
    // البحث عن أسماء الأعمدة المتطابقة تمامًا
    for (const providerField of providerFields) {
        if (merchantFields.includes(providerField)) {
            return {
                provider: providerField,
                merchant: providerField
            };
        }
    }
    
    // البحث عن أسماء الأعمدة المتشابهة (تحتوي على نفس الكلمات المفتاحية)
    const keywordPairs = [
        ['رقم', 'رقم'],
        ['معرف', 'معرف'],
        ['عملية', 'عملية'],
        ['معاملة', 'معاملة'],
        ['id', 'id'],
        ['transaction', 'transaction']
    ];
    
    for (const [providerKeyword, merchantKeyword] of keywordPairs) {
        const matchingProviderFields = providerFields.filter(field => 
            field.toLowerCase().includes(providerKeyword.toLowerCase()));
        
        const matchingMerchantFields = merchantFields.filter(field => 
            field.toLowerCase().includes(merchantKeyword.toLowerCase()));
        
        if (matchingProviderFields.length > 0 && matchingMerchantFields.length > 0) {
            return {
                provider: matchingProviderFields[0],
                merchant: matchingMerchantFields[0]
            };
        }
    }
    
    // إذا لم يتم العثور على عمود مشترك، إرجاع كائن فارغ
    return {};
}

// وظيفة البحث عن عمود رقم العملية
function findTransactionIdField(transaction) {
    // البحث عن عمود يحتوي على كلمة "رقم" و "عملية" أو "معرف"
    const possibleFields = ['رقم العملية', 'معرف العملية', 'رقم المعاملة', 'Transaction ID', 'ID', 'رقم'];
    
    for (const field of possibleFields) {
        if (transaction[field] !== undefined) {
            return field;
        }
    }
    
    // إذا لم يتم العثور على عمود مناسب، استخدم المفتاح الأول
    return Object.keys(transaction)[0];
}

// وظيفة البحث عن عمود المبلغ
function findAmountField(transaction) {
    // البحث عن عمود يحتوي على كلمة "مبلغ" أو "قيمة"
    const possibleFields = ['المبلغ', 'القيمة', 'مبلغ العملية', 'قيمة العملية', 'Amount', 'Value'];
    
    for (const field of possibleFields) {
        if (transaction[field] !== undefined) {
            return field;
        }
    }
    
    // إذا لم يتم العثور على عمود مناسب، ابحث عن عمود يحتوي على أرقام
    for (const key in transaction) {
        const value = transaction[key];
        if (typeof value === 'number' || (typeof value === 'string' && !isNaN(parseFloat(value)))) {
            return key;
        }
    }
    
    // إذا لم يتم العثور على عمود مناسب، استخدم المفتاح الثاني
    const keys = Object.keys(transaction);
    return keys.length > 1 ? keys[1] : keys[0];
}

// وظيفة البحث عن عمود التاريخ
function findDateField(transaction) {
    // البحث عن عمود يحتوي على كلمة "تاريخ"
    const possibleFields = ['التاريخ', 'تاريخ العملية', 'Date', 'Transaction Date'];
    
    for (const field of possibleFields) {
        if (transaction[field] !== undefined) {
            return field;
        }
    }
    
    // إذا لم يتم العثور على عمود مناسب، ابحث عن عمود يحتوي على تاريخ
    for (const key in transaction) {
        const value = transaction[key];
        if (typeof value === 'string' && (value.includes('/') || value.includes('-'))) {
            return key;
        }
    }
    
    // إذا لم يتم العثور على عمود مناسب، استخدم المفتاح الثالث
    const keys = Object.keys(transaction);
    return keys.length > 2 ? keys[2] : (keys.length > 1 ? keys[1] : keys[0]);
}

// وظيفة حساب ملخص المطابقة
function calculateSummary(providerAmountField, merchantAmountField) {
    // حساب إجمالي عمليات المزود
    let totalProviderAmount = 0;
    providerData.forEach(transaction => {
        totalProviderAmount += parseFloat(transaction[providerAmountField]) || 0;
    });
    
    // حساب إجمالي عمليات التجار
    let totalMerchantAmount = 0;
    merchantData.forEach(transaction => {
        totalMerchantAmount += parseFloat(transaction[merchantAmountField]) || 0;
    });
    
    // حساب إجمالي العمليات المتطابقة
    let totalMatchedAmount = 0;
    matchedTransactions.forEach(transaction => {
        totalMatchedAmount += transaction.providerAmount;
    });
    
    // حساب إجمالي عمليات المزود غير المتطابقة
    let totalUnmatchedProviderAmount = 0;
    unmatchedProviderTransactions.forEach(transaction => {
        totalUnmatchedProviderAmount += parseFloat(transaction[providerAmountField]) || 0;
    });
    
    // حساب إجمالي عمليات التجار غير المتطابقة
    let totalUnmatchedMerchantAmount = 0;
    unmatchedMerchantTransactions.forEach(transaction => {
        totalUnmatchedMerchantAmount += parseFloat(transaction[merchantAmountField]) || 0;
    });
    
    // حساب إجمالي الفروقات
    let totalDifference = 0;
    matchedTransactions.forEach(transaction => {
        totalDifference += transaction.difference;
    });
    
    // تخزين البيانات في كائن الملخص
    summaryData = {
        totalProviderCount: providerData.length,
        totalProviderAmount: totalProviderAmount,
        totalMerchantCount: merchantData.length,
        totalMerchantAmount: totalMerchantAmount,
        matchedCount: matchedTransactions.length,
        matchedAmount: totalMatchedAmount,
        unmatchedProviderCount: unmatchedProviderTransactions.length,
        unmatchedProviderAmount: totalUnmatchedProviderAmount,
        unmatchedMerchantCount: unmatchedMerchantTransactions.length,
        unmatchedMerchantAmount: totalUnmatchedMerchantAmount,
        totalDifference: totalDifference
    };
}

// وظيفة عرض النتائج
function displayResults() {
    // عرض العمليات المتطابقة
    displayMatchedTransactions();
    
    // عرض عمليات المزود غير المتطابقة
    displayUnmatchedProviderTransactions();
    
    // عرض عمليات التجار غير المتطابقة
    displayUnmatchedMerchantTransactions();
    
    // عرض ملخص المطابقة
    displaySummary();
}

// وظيفة عرض العمليات المتطابقة
function displayMatchedTransactions() {
    const tableBody = document.querySelector('#matched-table tbody');
    tableBody.innerHTML = '';
    
    // تحديث عناوين الجدول بأسماء الأعمدة المستخدمة
    const providerColumnSelect = document.getElementById('provider-column');
    const merchantColumnSelect = document.getElementById('merchant-column');
    const providerAmountColumnSelect = document.getElementById('provider-amount-column');
    const merchantAmountColumnSelect = document.getElementById('merchant-amount-column');
    
    // تحديث عناوين الجدول
    const tableHeaders = document.querySelector('#matched-table thead tr');
    tableHeaders.innerHTML = `
        <th>${providerColumnSelect.value || 'رقم العملية'}</th>
        <th>تاريخ عملية المزود</th>
        <th>${providerAmountColumnSelect.value || 'قيمة عملية المزود'}</th>
        <th>تاريخ عملية التاجر</th>
        <th>${merchantAmountColumnSelect.value || 'قيمة عملية التاجر'}</th>
        <th>الفرق</th>
    `;
    
    matchedTransactions.forEach(transaction => {
        const row = document.createElement('tr');
        
        // إضافة خلايا الصف
        row.innerHTML = `
            <td>${transaction.transactionId}</td>
            <td>${transaction.providerDate}</td>
            <td>${transaction.providerAmount.toFixed(2)}</td>
            <td>${transaction.merchantDate}</td>
            <td>${transaction.merchantAmount.toFixed(2)}</td>
            <td>${transaction.difference.toFixed(2)}</td>
        `;
        
        // إضافة لون للفرق
        const differenceCell = row.querySelector('td:last-child');
        if (transaction.difference > 0) {
            differenceCell.style.color = 'green';
        } else if (transaction.difference < 0) {
            differenceCell.style.color = 'red';
        }
        
        tableBody.appendChild(row);
    });
}

// وظيفة عرض عمليات المزود غير المتطابقة
function displayUnmatchedProviderTransactions() {
    const tableBody = document.querySelector('#unmatched-provider-table tbody');
    tableBody.innerHTML = '';
    
    // الحصول على الأعمدة المختارة من قبل المستخدم
    const providerColumnSelect = document.getElementById('provider-column');
    const providerAmountColumnSelect = document.getElementById('provider-amount-column');
    
    // تحديد عمود رقم العملية والتاريخ والمبلغ
    const transactionIdField = providerColumnSelect.value || findTransactionIdField(providerData[0]);
    const dateField = findDateField(providerData[0]);
    const amountField = providerAmountColumnSelect.value || findAmountField(providerData[0]);
    
    // تحديث عناوين الجدول
    const tableHeaders = document.querySelector('#unmatched-provider-table thead tr');
    tableHeaders.innerHTML = `
        <th>${transactionIdField}</th>
        <th>التاريخ</th>
        <th>${amountField}</th>
        <th>تفاصيل إضافية</th>
    `;
    
    unmatchedProviderTransactions.forEach(transaction => {
        const row = document.createElement('tr');
        
        // إنشاء تفاصيل إضافية
        let additionalDetails = '';
        for (const key in transaction) {
            if (key !== transactionIdField && key !== dateField && key !== amountField) {
                additionalDetails += `${key}: ${transaction[key]}<br>`;
            }
        }
        
        // إضافة خلايا الصف
        row.innerHTML = `
            <td>${transaction[transactionIdField]}</td>
            <td>${transaction[dateField]}</td>
            <td>${parseFloat(transaction[amountField] || 0).toFixed(2)}</td>
            <td>${additionalDetails}</td>
        `;
        
        tableBody.appendChild(row);
    });
}

// وظيفة عرض عمليات التجار غير المتطابقة
function displayUnmatchedMerchantTransactions() {
    const tableBody = document.querySelector('#unmatched-merchant-table tbody');
    tableBody.innerHTML = '';
    
    // الحصول على الأعمدة المختارة من قبل المستخدم
    const merchantColumnSelect = document.getElementById('merchant-column');
    const merchantAmountColumnSelect = document.getElementById('merchant-amount-column');
    
    // تحديد عمود رقم العملية والتاريخ والمبلغ
    const transactionIdField = merchantColumnSelect.value || findTransactionIdField(merchantData[0]);
    const dateField = findDateField(merchantData[0]);
    const amountField = merchantAmountColumnSelect.value || findAmountField(merchantData[0]);
    
    // تحديث عناوين الجدول
    const tableHeaders = document.querySelector('#unmatched-merchant-table thead tr');
    tableHeaders.innerHTML = `
        <th>${transactionIdField}</th>
        <th>التاريخ</th>
        <th>${amountField}</th>
        <th>تفاصيل إضافية</th>
    `;
    
    unmatchedMerchantTransactions.forEach(transaction => {
        const row = document.createElement('tr');
        
        // إنشاء تفاصيل إضافية
        let additionalDetails = '';
        for (const key in transaction) {
            if (key !== transactionIdField && key !== dateField && key !== amountField) {
                additionalDetails += `${key}: ${transaction[key]}<br>`;
            }
        }
        
        // إضافة خلايا الصف
        row.innerHTML = `
            <td>${transaction[transactionIdField]}</td>
            <td>${transaction[dateField]}</td>
            <td>${parseFloat(transaction[amountField] || 0).toFixed(2)}</td>
            <td>${additionalDetails}</td>
        `;
        
        tableBody.appendChild(row);
    });
}

// وظيفة عرض ملخص المطابقة
function displaySummary() {
    // تحديث قيم الملخص
    document.getElementById('total-provider-count').textContent = summaryData.totalProviderCount;
    document.getElementById('total-provider-amount').textContent = summaryData.totalProviderAmount.toFixed(2);
    document.getElementById('total-merchant-count').textContent = summaryData.totalMerchantCount;
    document.getElementById('total-merchant-amount').textContent = summaryData.totalMerchantAmount.toFixed(2);
    document.getElementById('matched-count').textContent = summaryData.matchedCount;
    document.getElementById('matched-amount').textContent = summaryData.matchedAmount.toFixed(2);
    document.getElementById('unmatched-provider-count').textContent = summaryData.unmatchedProviderCount;
    document.getElementById('unmatched-provider-amount').textContent = summaryData.unmatchedProviderAmount.toFixed(2);
    document.getElementById('unmatched-merchant-count').textContent = summaryData.unmatchedMerchantCount;
    document.getElementById('unmatched-merchant-amount').textContent = summaryData.unmatchedMerchantAmount.toFixed(2);
    document.getElementById('total-difference').textContent = summaryData.totalDifference.toFixed(2);
    
    // إضافة لون للفرق الإجمالي
    const totalDifferenceElement = document.getElementById('total-difference');
    if (summaryData.totalDifference > 0) {
        totalDifferenceElement.style.color = 'green';
    } else if (summaryData.totalDifference < 0) {
        totalDifferenceElement.style.color = 'red';
    }
}

// وظيفة تصدير البيانات إلى ملف Excel
function exportToExcel(data, fileName) {
    // إنشاء مصفوفة من الكائنات للتصدير
    const exportData = data.map(item => {
        // إذا كان العنصر هو عملية متطابقة
        if (item.transactionId) {
            return {
                'رقم العملية': item.transactionId,
                'تاريخ عملية المزود': item.providerDate,
                'قيمة عملية المزود': item.providerAmount,
                'تاريخ عملية التاجر': item.merchantDate,
                'قيمة عملية التاجر': item.merchantAmount,
                'الفرق': item.difference
            };
        }
        // إذا كان العنصر هو عملية غير متطابقة
        return item;
    });
    
    // إنشاء ورقة عمل
    const worksheet = XLSX.utils.json_to_sheet(exportData);
    
    // إنشاء مصنف عمل
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Sheet1');
    
    // تصدير المصنف
    XLSX.writeFile(workbook, `${fileName}.xlsx`);
}

// وظيفة تصدير ملخص المطابقة إلى ملف Excel
function exportSummaryToExcel() {
    // إنشاء مصفوفة من الكائنات للتصدير
    const exportData = [
        {
            'البيان': 'إجمالي عمليات المزود',
            'العدد': summaryData.totalProviderCount,
            'إجمالي القيمة': summaryData.totalProviderAmount
        },
        {
            'البيان': 'إجمالي عمليات التجار',
            'العدد': summaryData.totalMerchantCount,
            'إجمالي القيمة': summaryData.totalMerchantAmount
        },
        {
            'البيان': 'العمليات المتطابقة',
            'العدد': summaryData.matchedCount,
            'إجمالي القيمة': summaryData.matchedAmount
        },
        {
            'البيان': 'عمليات المزود غير المتطابقة',
            'العدد': summaryData.unmatchedProviderCount,
            'إجمالي القيمة': summaryData.unmatchedProviderAmount
        },
        {
            'البيان': 'عمليات التجار غير المتطابقة',
            'العدد': summaryData.unmatchedMerchantCount,
            'إجمالي القيمة': summaryData.unmatchedMerchantAmount
        },
        {
            'البيان': 'إجمالي الفروقات',
            'العدد': '-',
            'إجمالي القيمة': summaryData.totalDifference
        }
    ];
    
    // إنشاء ورقة عمل
    const worksheet = XLSX.utils.json_to_sheet(exportData);
    
    // إنشاء مصنف عمل
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Summary');
    
    // تصدير المصنف
    XLSX.writeFile(workbook, 'reconciliation_summary.xlsx');
}