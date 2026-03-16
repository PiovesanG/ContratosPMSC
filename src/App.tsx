/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { useState, useRef, ChangeEvent } from 'react';
import * as XLSX from 'xlsx';
import { FileSpreadsheet, FileCode, Download, Trash2, AlertCircle, CheckCircle2, Info } from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';

interface Contract {
  numero: string;
  dataAssinatura: string;
  empresa: string;
  objeto: string;
  fundamento: string;
  vigencia: string;
  valor: string;
  processo: string;
  anulado: boolean;
}

export default function App() {
  const [contracts, setContracts] = useState<Contract[]>([]);
  const [exercicio, setExercicio] = useState<string>(new Date().getFullYear().toString());
  const [fileName, setFileName] = useState<string>('');
  const [isGenerating, setIsGenerating] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const formatDate = (val: any): string => {
    if (val === undefined || val === null) return '';
    if (val instanceof Date) {
      // Excel dates can sometimes have timezone shifts, so we extract components directly
      const day = String(val.getUTCDate()).padStart(2, '0');
      const month = String(val.getUTCMonth() + 1).padStart(2, '0');
      const year = val.getUTCFullYear();
      
      // If the date is very close to midnight, it might be an Excel date
      // Excel dates are often imported as UTC. Let's check if it's a valid date object.
      if (!isNaN(val.getTime())) {
        return `${day}/${month}/${year}`;
      }
    }
    // If it's a number but not a Date object (serial date), and we didn't use cellDates: true
    // But we will use cellDates: true, so this is a fallback.
    return String(val).trim();
  };

  const handleFileUpload = (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setFileName(file.name);
    const reader = new FileReader();
    reader.onload = (evt) => {
      const bstr = evt.target?.result;
      // Added cellDates: true to handle Excel dates correctly
      const wb = XLSX.read(bstr, { type: 'binary', cellDates: true });
      const wsname = wb.SheetNames[0];
      const ws = wb.Sheets[wsname];
      const data = XLSX.utils.sheet_to_json(ws, { header: 1 }) as any[][];

      // Remove header row if it exists
      const rows = data.slice(1);
      
      const parsedContracts: Contract[] = rows.map((row) => {
        const numeroRaw = String(row[0] || '').trim();
        const nextCol = String(row[1] || '').trim().toUpperCase();
        
        if (nextCol === 'ANULADO') {
          return {
            numero: numeroRaw,
            dataAssinatura: 'ANULADO',
            empresa: '',
            objeto: '',
            fundamento: '',
            vigencia: '',
            valor: '',
            processo: '',
            anulado: true
          };
        }

        return {
          numero: numeroRaw,
          dataAssinatura: formatDate(row[1]),
          empresa: String(row[2] || ''),
          objeto: String(row[3] || ''),
          fundamento: String(row[4] || ''),
          vigencia: formatDate(row[5]),
          valor: String(row[6] || ''),
          processo: String(row[7] || ''),
          anulado: false
        };
      }).filter(c => c.numero !== '');

      setContracts(parsedContracts);
    };
    reader.readAsBinaryString(file);
  };

  const generateHTML = () => {
    if (contracts.length === 0) return;
    setIsGenerating(true);

    const yearSuffix = exercicio.slice(-2);
    
    const tableRows = contracts.map(c => {
      if (c.anulado) {
        return `
          <tr>
            <td style="border: 1px solid #ddd; padding: 8px; text-align: center;">${c.numero}</td>
            <td colspan="7" style="border: 1px solid #ddd; padding: 8px; text-align: center; color: red; font-weight: bold;">ANULADO</td>
          </tr>
        `;
      }

      // Format number to 3 digits
      const paddedNum = c.numero.padStart(3, '0');
      const pdfName = `Contrato ${paddedNum}.${yearSuffix}.pdf`;

      return `
        <tr>
          <td style="border: 1px solid #ddd; padding: 8px; text-align: center;">
            <a href="${pdfName}" target="_blank" style="color: #2563eb; text-decoration: none; font-weight: 500;">${c.numero}</a>
          </td>
          <td style="border: 1px solid #ddd; padding: 8px;">${c.dataAssinatura}</td>
          <td style="border: 1px solid #ddd; padding: 8px;">${c.empresa}</td>
          <td style="border: 1px solid #ddd; padding: 8px;">${c.objeto}</td>
          <td style="border: 1px solid #ddd; padding: 8px;">${c.fundamento}</td>
          <td style="border: 1px solid #ddd; padding: 8px;">${c.vigencia}</td>
          <td style="border: 1px solid #ddd; padding: 8px;">${c.valor}</td>
          <td style="border: 1px solid #ddd; padding: 8px;">${c.processo}</td>
        </tr>
      `;
    }).join('');

    const fullHTML = `
<!DOCTYPE html>
<html lang="pt-br">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Contratos - Exercício ${exercicio}</title>
    <style>
        body { font-family: Arial, sans-serif; margin: 40px; color: #333; }
        h1 { text-align: center; margin-bottom: 5px; text-transform: uppercase; }
        .subtitle { text-align: center; font-size: 0.85em; font-style: italic; margin-bottom: 30px; color: #666; }
        table { width: 100%; border-collapse: collapse; margin-top: 20px; font-size: 0.9em; }
        th { background-color: #f4f4f4; border: 1px solid #ddd; padding: 12px 8px; text-align: left; }
        tr:nth-child(even) { background-color: #fafafa; }
        tr:hover { background-color: #f1f1f1; }
    </style>
</head>
<body>
    <h1>CONTRATOS DA PREFEITURA MUNICIPAL EXERCÍCIO ${exercicio}</h1>
    <p class="subtitle">* Excluídos contratos celebrados pela Administração Indireta</p>
    
    <table>
        <thead>
            <tr>
                <th>CONTRATO</th>
                <th>DATA DA ASSINATURA</th>
                <th>EMPRESA</th>
                <th>OBJETO</th>
                <th>FUNDAMENTO (LICITAÇÃO)</th>
                <th>VIGÊNCIA</th>
                <th>VALOR INICIAL</th>
                <th>PROCESSO</th>
            </tr>
        </thead>
        <tbody>
            ${tableRows}
        </tbody>
    </table>
</body>
</html>
    `.trim();

    const blob = new Blob([fullHTML], { type: 'text/html' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `contratos_${exercicio}.html`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    
    setTimeout(() => setIsGenerating(false), 1000);
  };

  const clearData = () => {
    setContracts([]);
    setFileName('');
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  return (
    <div className="min-h-screen bg-neutral-50 text-neutral-900 font-sans p-4 md:p-8">
      <div className="max-w-5xl mx-auto">
        {/* Header */}
        <header className="mb-12 text-center">
          <motion.div
            initial={{ opacity: 0, y: -20 }}
            animate={{ opacity: 1, y: 0 }}
            className="inline-flex items-center justify-center p-3 bg-blue-600 text-white rounded-2xl mb-4 shadow-lg shadow-blue-200"
          >
            <FileSpreadsheet size={32} />
          </motion.div>
          <motion.h1
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            transition={{ delay: 0.2 }}
            className="text-3xl md:text-4xl font-bold tracking-tight text-neutral-900 mb-2"
          >
            Gestor de Contratos Públicos
          </motion.h1>
          <motion.p
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            transition={{ delay: 0.3 }}
            className="text-neutral-500 max-w-lg mx-auto"
          >
            Importe sua planilha Excel e gere automaticamente o arquivo HTML para publicação institucional.
          </motion.p>
        </header>

        <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
          {/* Controls Panel */}
          <motion.div
            initial={{ opacity: 0, x: -20 }}
            animate={{ opacity: 1, x: 0 }}
            transition={{ delay: 0.4 }}
            className="lg:col-span-1 space-y-6"
          >
            <div className="bg-white p-6 rounded-3xl border border-neutral-200 shadow-sm">
              <h2 className="text-lg font-semibold mb-6 flex items-center gap-2">
                <Info size={20} className="text-blue-600" />
                Configurações
              </h2>

              <div className="space-y-4">
                {/* Exercise Year */}
                <div>
                  <label className="block text-sm font-medium text-neutral-700 mb-1.5">
                    Exercício (Ano)
                  </label>
                  <input
                    type="text"
                    value={exercicio}
                    onChange={(e) => setExercicio(e.target.value)}
                    placeholder="Ex: 2025"
                    className="w-full px-4 py-2.5 bg-neutral-50 border border-neutral-200 rounded-xl focus:ring-2 focus:ring-blue-500 focus:border-blue-500 outline-none transition-all"
                  />
                </div>

                {/* File Upload */}
                <div>
                  <label className="block text-sm font-medium text-neutral-700 mb-1.5">
                    Planilha Excel
                  </label>
                  <input
                    type="file"
                    ref={fileInputRef}
                    onChange={handleFileUpload}
                    accept=".xlsx, .xls"
                    className="hidden"
                  />
                  <button
                    onClick={() => fileInputRef.current?.click()}
                    className={`w-full flex items-center justify-center gap-2 px-4 py-3 rounded-xl border-2 border-dashed transition-all ${
                      fileName 
                        ? 'border-blue-200 bg-blue-50 text-blue-700' 
                        : 'border-neutral-200 hover:border-blue-400 hover:bg-neutral-50 text-neutral-600'
                    }`}
                  >
                    <FileSpreadsheet size={20} />
                    <span className="truncate max-w-[180px]">
                      {fileName || 'Selecionar Planilha'}
                    </span>
                  </button>
                </div>

                {/* Actions */}
                <div className="pt-4 space-y-3">
                  <button
                    onClick={generateHTML}
                    disabled={contracts.length === 0 || isGenerating}
                    className="w-full flex items-center justify-center gap-2 px-6 py-3.5 bg-blue-600 hover:bg-blue-700 disabled:bg-neutral-300 text-white font-semibold rounded-xl shadow-md shadow-blue-100 transition-all active:scale-95"
                  >
                    {isGenerating ? (
                      <motion.div
                        animate={{ rotate: 360 }}
                        transition={{ repeat: Infinity, duration: 1, ease: "linear" }}
                      >
                        <FileCode size={20} />
                      </motion.div>
                    ) : (
                      <FileCode size={20} />
                    )}
                    Gerar HTML
                  </button>

                  {contracts.length > 0 && (
                    <button
                      onClick={clearData}
                      className="w-full flex items-center justify-center gap-2 px-6 py-3 border border-red-200 text-red-600 hover:bg-red-50 font-medium rounded-xl transition-all"
                    >
                      <Trash2 size={18} />
                      Limpar Dados
                    </button>
                  )}
                </div>
              </div>
            </div>

            {/* Help Card */}
            <div className="bg-blue-50 p-5 rounded-3xl border border-blue-100">
              <h3 className="text-blue-800 font-semibold mb-2 flex items-center gap-2 text-sm">
                <AlertCircle size={16} />
                Dicas de Formatação
              </h3>
              <ul className="text-xs text-blue-700 space-y-2 list-disc pl-4">
                <li>A planilha deve ter as colunas na ordem correta.</li>
                <li>Arquivos PDF devem seguir o padrão: <code className="bg-blue-100 px-1 rounded">Contrato 001.25.pdf</code></li>
                <li>Para contratos anulados, escreva <span className="font-bold">ANULADO</span> na segunda coluna.</li>
              </ul>
            </div>
          </motion.div>

          {/* Preview Panel */}
          <motion.div
            initial={{ opacity: 0, x: 20 }}
            animate={{ opacity: 1, x: 0 }}
            transition={{ delay: 0.5 }}
            className="lg:col-span-2"
          >
            <div className="bg-white rounded-3xl border border-neutral-200 shadow-sm overflow-hidden flex flex-col h-[600px]">
              <div className="p-6 border-bottom border-neutral-100 flex items-center justify-between bg-white sticky top-0 z-10">
                <h2 className="text-lg font-semibold flex items-center gap-2">
                  <CheckCircle2 size={20} className="text-emerald-500" />
                  Visualização dos Dados
                </h2>
                <span className="text-xs font-medium px-2.5 py-1 bg-neutral-100 text-neutral-600 rounded-full">
                  {contracts.length} Contratos
                </span>
              </div>

              <div className="flex-1 overflow-auto">
                {contracts.length > 0 ? (
                  <table className="w-full text-sm text-left">
                    <thead className="bg-neutral-50 text-neutral-500 font-medium uppercase text-[10px] tracking-wider sticky top-0">
                      <tr>
                        <th className="px-6 py-3">Nº</th>
                        <th className="px-6 py-3">Empresa</th>
                        <th className="px-6 py-3">Objeto</th>
                        <th className="px-6 py-3">Status</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-neutral-100">
                      <AnimatePresence>
                        {contracts.map((c, idx) => (
                          <motion.tr
                            key={`${c.numero}-${idx}`}
                            initial={{ opacity: 0 }}
                            animate={{ opacity: 1 }}
                            exit={{ opacity: 0 }}
                            className="hover:bg-neutral-50 transition-colors"
                          >
                            <td className="px-6 py-4 font-medium text-blue-600">
                              {c.numero}
                            </td>
                            <td className="px-6 py-4 text-neutral-600 truncate max-w-[150px]">
                              {c.anulado ? '-' : c.empresa}
                            </td>
                            <td className="px-6 py-4 text-neutral-600 truncate max-w-[200px]">
                              {c.anulado ? '-' : c.objeto}
                            </td>
                            <td className="px-6 py-4">
                              {c.anulado ? (
                                <span className="inline-flex items-center px-2 py-0.5 rounded text-xs font-medium bg-red-100 text-red-700">
                                  Anulado
                                </span>
                              ) : (
                                <span className="inline-flex items-center px-2 py-0.5 rounded text-xs font-medium bg-emerald-100 text-emerald-700">
                                  Ativo
                                </span>
                              )}
                            </td>
                          </motion.tr>
                        ))}
                      </AnimatePresence>
                    </tbody>
                  </table>
                ) : (
                  <div className="h-full flex flex-col items-center justify-center text-neutral-400 p-12 text-center">
                    <div className="w-16 h-16 bg-neutral-50 rounded-full flex items-center justify-center mb-4">
                      <FileSpreadsheet size={32} />
                    </div>
                    <p className="text-sm">Nenhum dado importado ainda.</p>
                    <p className="text-xs mt-1">Selecione uma planilha para começar.</p>
                  </div>
                )}
              </div>
              
              {contracts.length > 0 && (
                <div className="p-4 bg-neutral-50 border-t border-neutral-100 text-center">
                  <p className="text-xs text-neutral-500 italic">
                    * Verifique se os dados estão corretos antes de gerar o HTML final.
                  </p>
                </div>
              )}
            </div>
          </motion.div>
        </div>
      </div>
    </div>
  );
}
