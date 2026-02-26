'use client';

import { useState } from 'react';
import './globals.css';

export default function ExcelGenerator() {
    const [activeTab, setActiveTab] = useState('docty');
    const [loading, setLoading] = useState(false);
    const [status, setStatus] = useState('');

    // --- DOCTY STATE ---
    const [doctyBranches, setDoctyBranches] = useState({ initial: 1, totalMonths: 72 });
    const [doctyTaxRate, setDoctyTaxRate] = useState(25.17);
    const [doctyServices, setDoctyServices] = useState([
        { name: "General Consultation", streamName: "Clinical", subStreamName: "Consult", unitType: "per_day", unitsPerDay: 20, workingDays: 30, unitsPerHr: 2, workingHours: 10, unitsPerMonth: 600, price: 1500, active: true },
        { name: "Blood Test", streamName: "Diagnostics", subStreamName: "Pathology", unitType: "per_month", unitsPerDay: 10, workingDays: 30, unitsPerHr: 1, workingHours: 10, unitsPerMonth: 300, price: 800, active: true }
    ]);
    const [doctyExpenses, setDoctyExpenses] = useState([
        { name: "Rent", category: "Utilities", amount: 50000, perBranch: true, active: true },
        { name: "Doctors", category: "Salaries", amount: 200000, perBranch: true, active: true }
    ]);

    // --- UNIT ECON STATE ---
    const [ueMarketing, setUeMarketing] = useState({ totalLeads: 1000, totalMonthlySpend: 50000, conversionPct: 10 });
    const [ueRoles, setUeRoles] = useState([
        { id: "r1", name: "Doctor", salary: 150000, standardHours: 160, outputPercentage: 80 }
    ]);
    const [ueProducts, setUeProducts] = useState([
        { id: "p1", name: "Premium Checkup", marginPct: 40, retentionRate: 80, arr: 10000, laborHours: 2 }
    ]);

    const handleGenerate = async () => {
        setLoading(true);
        setStatus('Generating file...');

        try {
            let payload;
            if (activeTab === 'docty') {
                payload = {
                    modelType: 'docty',
                    branches: doctyBranches,
                    taxRate: doctyTaxRate / 100,
                    services: doctyServices,
                    expenses: doctyExpenses
                };
            } else {
                payload = {
                    modelType: 'unit-economics',
                    marketing: {
                        totalLeads: ueMarketing.totalLeads,
                        totalMonthlySpend: ueMarketing.totalMonthlySpend,
                        conversionFunnel: [{ step: "Click", conversionPct: ueMarketing.conversionPct / 100 }]
                    },
                    roles: ueRoles.map(r => ({ ...r, outputPercentage: r.outputPercentage / 100 })),
                    products: ueProducts.map(p => ({
                        ...p,
                        marginPct: p.marginPct / 100,
                        retentionRate: p.retentionRate / 100,
                        laborHours: { [ueRoles[0]?.id || "r1"]: p.laborHours },
                        govtCosts: []
                    }))
                };
            }

            const response = await fetch('/api/generate-excel', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(payload)
            });

            if (!response.ok) {
                const errData = await response.json().catch(() => ({}));
                throw new Error(errData.error || 'Generation failed');
            }

            const blob = await response.blob();
            let filename = 'generated_model.xlsx';
            const disposition = response.headers.get('content-disposition');
            if (disposition && disposition.indexOf('filename=') !== -1) {
                const matches = /filename[^;=\n]*=((['"]).*?\2|[^;\n]*)/.exec(disposition);
                if (matches != null && matches[1]) filename = matches[1].replace(/['"]/g, '');
            }

            const url = window.URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = filename;
            document.body.appendChild(a);
            a.click();
            a.remove();
            window.URL.revokeObjectURL(url);

            setStatus(`✅ Success! Downloaded ${filename}`);
        } catch (error) {
            console.error(error);
            setStatus('❌ Error: ' + error.message);
        } finally {
            setLoading(false);
        }
    };

    return (
        <div style={{ maxWidth: '900px', margin: '40px auto', fontFamily: 'sans-serif', padding: '20px' }}>
            <h1>📊 Excel Financial Generator</h1>
            <p style={{ color: '#666' }}>Fill out the forms below to generate dynamic Excel projections.</p>

            <div style={{ display: 'flex', gap: '10px', marginBottom: '30px', borderBottom: '2px solid #eee', paddingBottom: '10px' }}>
                <button
                    onClick={() => setActiveTab('docty')}
                    style={{ padding: '10px 20px', background: activeTab === 'docty' ? '#0070f3' : 'transparent', color: activeTab === 'docty' ? '#fff' : '#333', border: '1px solid #0070f3', borderRadius: '4px', cursor: 'pointer', fontWeight: 'bold' }}
                >
                    Docty Model
                </button>
                <button
                    onClick={() => setActiveTab('unit-economics')}
                    style={{ padding: '10px 20px', background: activeTab === 'unit-economics' ? '#0070f3' : 'transparent', color: activeTab === 'unit-economics' ? '#fff' : '#333', border: '1px solid #0070f3', borderRadius: '4px', cursor: 'pointer', fontWeight: 'bold' }}
                >
                    Unit Economics Model
                </button>
            </div>

            <div style={{ marginBottom: '30px', background: '#f9f9f9', padding: '20px', borderRadius: '8px', border: '1px solid #ddd' }}>

                {activeTab === 'docty' && (
                    <div>
                        <h3>🏢 General Setup</h3>
                        <div style={{ display: 'flex', gap: '20px', marginBottom: '20px' }}>
                            <div>
                                <label style={{ display: 'block', fontSize: '14px', marginBottom: '5px' }}>Initial Branches</label>
                                <input type="number" value={doctyBranches.initial} onChange={e => setDoctyBranches({ ...doctyBranches, initial: Number(e.target.value) })} style={{ padding: '8px', width: '100px' }} />
                            </div>
                            <div>
                                <label style={{ display: 'block', fontSize: '14px', marginBottom: '5px' }}>Total Months</label>
                                <input type="number" value={doctyBranches.totalMonths} onChange={e => setDoctyBranches({ ...doctyBranches, totalMonths: Number(e.target.value) })} style={{ padding: '8px', width: '100px' }} />
                            </div>
                            <div>
                                <label style={{ display: 'block', fontSize: '14px', marginBottom: '5px' }}>Tax Rate (%)</label>
                                <input type="number" step="0.01" value={doctyTaxRate} onChange={e => setDoctyTaxRate(Number(e.target.value))} style={{ padding: '8px', width: '100px' }} />
                            </div>
                        </div>

                        <h3>💰 Services (Revenue)</h3>
                        {doctyServices.map((svc, idx) => (
                            <div key={idx} style={{ display: 'flex', gap: '10px', marginBottom: '10px', alignItems: 'center', flexWrap: 'wrap', padding: '10px', border: '1px solid #ddd', borderRadius: '4px', background: '#fff' }}>
                                <input placeholder="Service Name" value={svc.name} onChange={e => { const newSvs = [...doctyServices]; newSvs[idx].name = e.target.value; setDoctyServices(newSvs); }} style={{ padding: '8px', flex: '1', minWidth: '150px' }} />
                                <input placeholder="Stream" value={svc.streamName} onChange={e => { const newSvs = [...doctyServices]; newSvs[idx].streamName = e.target.value; setDoctyServices(newSvs); }} style={{ padding: '8px', width: '120px' }} />


                                <div style={{ display: 'flex', alignItems: 'center', gap: '5px', background: '#f0f0f0', padding: '5px', borderRadius: '4px' }}>
                                    <select value={svc.unitType || 'per_month'} onChange={e => { const newSvs = [...doctyServices]; newSvs[idx].unitType = e.target.value; setDoctyServices(newSvs); }} style={{ padding: '6px' }}>
                                        <option value="per_month">Monthly/Fixed</option>
                                        <option value="per_day">Daily Rate</option>
                                        <option value="per_hr">Hourly Rate</option>
                                    </select>

                                    {svc.unitType === 'per_hr' && (
                                        <>
                                            <input type="number" placeholder="Units/Hr" value={svc.unitsPerHr || 2} onChange={e => { const newSvs = [...doctyServices]; newSvs[idx].unitsPerHr = Number(e.target.value); setDoctyServices(newSvs); }} style={{ padding: '6px', width: '60px' }} title="Units per hour" />
                                            <span style={{ fontSize: '12px' }}>×</span>
                                            <input type="number" placeholder="Hrs/Day" value={svc.workingHours || 10} onChange={e => { const newSvs = [...doctyServices]; newSvs[idx].workingHours = Number(e.target.value); setDoctyServices(newSvs); }} style={{ padding: '6px', width: '60px' }} title="Hours per day" />
                                            <span style={{ fontSize: '12px' }}>×</span>
                                            <input type="number" placeholder="Days" value={svc.workingDays || 30} onChange={e => { const newSvs = [...doctyServices]; newSvs[idx].workingDays = Number(e.target.value); setDoctyServices(newSvs); }} style={{ padding: '6px', width: '60px' }} title="Working days per month" />
                                        </>
                                    )}
                                    {svc.unitType === 'per_day' && (
                                        <>
                                            <input type="number" placeholder="Units/Day" value={svc.unitsPerDay || 20} onChange={e => { const newSvs = [...doctyServices]; newSvs[idx].unitsPerDay = Number(e.target.value); setDoctyServices(newSvs); }} style={{ padding: '6px', width: '70px' }} title="Units per day" />
                                            <span style={{ fontSize: '12px' }}>×</span>
                                            <input type="number" placeholder="Days" value={svc.workingDays || 30} onChange={e => { const newSvs = [...doctyServices]; newSvs[idx].workingDays = Number(e.target.value); setDoctyServices(newSvs); }} style={{ padding: '6px', width: '60px' }} title="Working days per month" />
                                        </>
                                    )}
                                    {(svc.unitType === 'per_month' || !svc.unitType) && (
                                        <input type="number" placeholder="Total/Month" value={svc.unitsPerMonth || 300} onChange={e => { const newSvs = [...doctyServices]; newSvs[idx].unitsPerMonth = Number(e.target.value); setDoctyServices(newSvs); }} style={{ padding: '6px', width: '100px' }} title="Total units per month" />
                                    )}
                                </div>

                                <div>
                                    <small style={{ display: 'block', color: '#666' }}>Price (₹): </small>
                                    <input type="number" value={svc.price} onChange={e => { const newSvs = [...doctyServices]; newSvs[idx].price = Number(e.target.value); setDoctyServices(newSvs); }} style={{ padding: '8px', width: '100px' }} />
                                </div>
                                <button onClick={() => setDoctyServices(doctyServices.filter((_, i) => i !== idx))} style={{ padding: '8px', background: '#ff4d4f', color: 'white', border: 'none', borderRadius: '4px', cursor: 'pointer', height: '35px', alignSelf: 'flex-end' }}>X</button>
                            </div>
                        ))}
                        <button onClick={() => setDoctyServices([...doctyServices, { name: "", streamName: "Clinical", subStreamName: "", unitType: "per_month", unitsPerMonth: 100, price: 1000, active: true }])} style={{ padding: '8px 12px', background: '#efefef', border: '1px solid #ccc', borderRadius: '4px', cursor: 'pointer' }}>+ Add Service</button>

                        <h3 style={{ marginTop: '30px' }}>🧾 Expenses (OPEX)</h3>
                        {doctyExpenses.map((exp, idx) => (
                            <div key={idx} style={{ display: 'flex', gap: '10px', marginBottom: '10px', alignItems: 'center' }}>
                                <input placeholder="Expense Name" value={exp.name} onChange={e => { const newExps = [...doctyExpenses]; newExps[idx].name = e.target.value; setDoctyExpenses(newExps); }} style={{ padding: '8px', flex: '1' }} />
                                <select value={exp.category} onChange={e => { const newExps = [...doctyExpenses]; newExps[idx].category = e.target.value; setDoctyExpenses(newExps); }} style={{ padding: '8px', width: '150px' }}>
                                    <option>Utilities</option><option>Salaries</option><option>Vendor Payments</option><option>Supplies</option><option>Payouts</option><option>Marketing & Promotions</option>
                                </select>
                                <div><small>Amount: </small><input type="number" value={exp.amount} onChange={e => { const newExps = [...doctyExpenses]; newExps[idx].amount = Number(e.target.value); setDoctyExpenses(newExps); }} style={{ padding: '8px', width: '100px' }} /></div>
                                <label style={{ fontSize: '13px', display: 'flex', alignItems: 'center', gap: '5px' }}>
                                    <input type="checkbox" checked={exp.perBranch} onChange={e => { const newExps = [...doctyExpenses]; newExps[idx].perBranch = e.target.checked; setDoctyExpenses(newExps); }} /> Per Branch
                                </label>
                                <button onClick={() => setDoctyExpenses(doctyExpenses.filter((_, i) => i !== idx))} style={{ padding: '8px', background: '#ff4d4f', color: 'white', border: 'none', borderRadius: '4px', cursor: 'pointer' }}>X</button>
                            </div>
                        ))}
                        <button onClick={() => setDoctyExpenses([...doctyExpenses, { name: "", category: "Utilities", amount: 10000, perBranch: true, active: true }])} style={{ padding: '8px 12px', background: '#efefef', border: '1px solid #ccc', borderRadius: '4px', cursor: 'pointer' }}>+ Add Expense</button>
                    </div>
                )}

                {activeTab === 'unit-economics' && (
                    <div>
                        <h3>📢 Marketing Metrics</h3>
                        <div style={{ display: 'flex', gap: '20px', marginBottom: '20px' }}>
                            <div>
                                <label style={{ display: 'block', fontSize: '14px', marginBottom: '5px' }}>Total Leads</label>
                                <input type="number" value={ueMarketing.totalLeads} onChange={e => setUeMarketing({ ...ueMarketing, totalLeads: Number(e.target.value) })} style={{ padding: '8px', width: '120px' }} />
                            </div>
                            <div>
                                <label style={{ display: 'block', fontSize: '14px', marginBottom: '5px' }}>Monthly Spend</label>
                                <input type="number" value={ueMarketing.totalMonthlySpend} onChange={e => setUeMarketing({ ...ueMarketing, totalMonthlySpend: Number(e.target.value) })} style={{ padding: '8px', width: '120px' }} />
                            </div>
                            <div>
                                <label style={{ display: 'block', fontSize: '14px', marginBottom: '5px' }}>Conversion (%)</label>
                                <input type="number" step="0.1" value={ueMarketing.conversionPct} onChange={e => setUeMarketing({ ...ueMarketing, conversionPct: Number(e.target.value) })} style={{ padding: '8px', width: '100px' }} />
                            </div>
                        </div>

                        <h3>👩‍⚕️ Primary Role (Labor Cost)</h3>
                        <div style={{ display: 'flex', gap: '20px', marginBottom: '20px' }}>
                            <div><small>Role Name: </small><br /><input type="text" value={ueRoles[0].name} onChange={e => { const newRoles = [...ueRoles]; newRoles[0].name = e.target.value; setUeRoles(newRoles); }} style={{ padding: '8px' }} /></div>
                            <div><small>Salary: </small><br /><input type="number" value={ueRoles[0].salary} onChange={e => { const newRoles = [...ueRoles]; newRoles[0].salary = Number(e.target.value); setUeRoles(newRoles); }} style={{ padding: '8px' }} /></div>
                            <div><small>Std Hours: </small><br /><input type="number" value={ueRoles[0].standardHours} onChange={e => { const newRoles = [...ueRoles]; newRoles[0].standardHours = Number(e.target.value); setUeRoles(newRoles); }} style={{ padding: '8px', width: '80px' }} /></div>
                        </div>

                        <h3>📦 Products</h3>
                        {ueProducts.map((prod, idx) => (
                            <div key={idx} style={{ display: 'flex', gap: '10px', marginBottom: '10px', alignItems: 'flex-end', flexWrap: 'wrap', padding: '15px', background: '#fff', border: '1px solid #ddd', borderRadius: '4px' }}>
                                <div style={{ flex: '1', minWidth: '150px' }}><small>Product Name</small><input value={prod.name} onChange={e => { const newProds = [...ueProducts]; newProds[idx].name = e.target.value; setUeProducts(newProds); }} style={{ padding: '8px', width: '100%', marginTop: '5px' }} /></div>
                                <div><small>Margin (%)</small><br /><input type="number" value={prod.marginPct} onChange={e => { const newProds = [...ueProducts]; newProds[idx].marginPct = Number(e.target.value); setUeProducts(newProds); }} style={{ padding: '8px', width: '80px', marginTop: '5px' }} /></div>
                                <div><small>Recurr. ARR</small><br /><input type="number" value={prod.arr} onChange={e => { const newProds = [...ueProducts]; newProds[idx].arr = Number(e.target.value); setUeProducts(newProds); }} style={{ padding: '8px', width: '100px', marginTop: '5px' }} /></div>
                                <div><small>Retention (%)</small><br /><input type="number" value={prod.retentionRate} onChange={e => { const newProds = [...ueProducts]; newProds[idx].retentionRate = Number(e.target.value); setUeProducts(newProds); }} style={{ padding: '8px', width: '80px', marginTop: '5px' }} /></div>
                                <div><small>Labor Hrs</small><br /><input type="number" value={prod.laborHours} onChange={e => { const newProds = [...ueProducts]; newProds[idx].laborHours = Number(e.target.value); setUeProducts(newProds); }} style={{ padding: '8px', width: '80px', marginTop: '5px' }} /></div>
                                <button onClick={() => setUeProducts(ueProducts.filter((_, i) => i !== idx))} style={{ padding: '8px', background: '#ff4d4f', color: 'white', border: 'none', borderRadius: '4px', cursor: 'pointer', height: '35px' }}>Remove</button>
                            </div>
                        ))}
                        <button onClick={() => setUeProducts([...ueProducts, { id: "p" + Date.now(), name: "", marginPct: 30, retentionRate: 80, arr: 5000, laborHours: 1 }])} style={{ padding: '8px 12px', background: '#efefef', border: '1px solid #ccc', borderRadius: '4px', cursor: 'pointer', marginTop: '10px' }}>+ Add Product</button>
                    </div>
                )}

            </div>

            <button
                onClick={handleGenerate}
                disabled={loading}
                style={{ padding: '14px 24px', background: loading ? '#999' : '#0070f3', color: '#fff', fontSize: '18px', fontWeight: 'bold', border: 'none', borderRadius: '6px', cursor: loading ? 'not-allowed' : 'pointer', width: '100%', boxShadow: '0 4px 6px rgba(0,112,243,0.3)' }}
            >
                {loading ? 'Processing & Generating Excel...' : 'Generate Valid Excel Output'}
            </button>

            {status && (
                <div style={{ marginTop: '20px', padding: '15px', background: status.includes('Error') ? '#ffeef0' : '#e6f7ff', border: '1px solid', borderColor: status.includes('Error') ? '#ff4d4f' : '#91d5ff', borderRadius: '6px', color: status.includes('Error') ? '#cf1322' : '#096dd9', fontWeight: 'bold', textAlign: 'center' }}>
                    {status}
                </div>
            )}
        </div>
    );
}
