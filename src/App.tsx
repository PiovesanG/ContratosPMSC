/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { useState, useRef, ChangeEvent } from 'react';
import * as XLSX from 'xlsx';
import { FileSpreadsheet, FileCode, Download, Trash2, AlertCircle, CheckCircle2, Info, RefreshCw, Image } from 'lucide-react';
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
  const [logo, setLogo] = useState<string | null>(null);
  
  const fileInputRef = useRef<HTMLInputElement>(null);
  const logoInputRef = useRef<HTMLInputElement>(null);

  const normalizeDate = (val: string, invert: boolean = false): string => {
    const trimmed = val.trim();
    if (!trimmed) return '';
    
    // Regex flexível para capturar D/M/YY, D/M/YYYY, D-M-YYYY, D.M.YYYY, etc.
    const dateRegex = /^(\d{1,2})\s*[\/\-\.]\s*(\d{1,2})\s*[\/\-\.]\s*(\d{2,4})$/;
    const match = trimmed.match(dateRegex);
    
    if (match) {
      let d = match[1];
      let m = match[2];
      
      // Se invert for true, assume que a entrada está em MM/DD/YYYY
      if (invert) {
        d = match[2];
        m = match[1];
      }

      const day = d.padStart(2, '0');
      const month = m.padStart(2, '0');
      let year = match[3];
      
      if (year.length === 2) {
        year = `20${year}`;
      }
      
      return `${day}/${month}/${year}`;
    }
    
    return trimmed;
  };

  const formatBrazilianCurrency = (val: string): string => {
    const trimmed = val.trim();
    if (!trimmed) return '';
    
    // Se contém "/" ou palavras como "mês", "dia", etc (qualquer letra além de R$), 
    // mantém exatamente como está na célula
    const textOnly = trimmed.replace(/R\$/g, '').replace(/[\d\s.,]/g, '');
    if (textOnly.length > 0 || trimmed.includes('/')) {
      return trimmed;
    }

    // Limpeza para extrair o número, removendo R$ e espaços
    let clean = trimmed.replace(/R\$/g, '').replace(/\s/g, '');
    
    // Identifica se o formato é US (1,250.50) ou BR (1.250,50)
    // Se houver vírgula e ponto, verificamos qual vem por último
    const lastComma = clean.lastIndexOf(',');
    const lastDot = clean.lastIndexOf('.');
    
    let numericVal: number;
    
    if (lastComma !== -1 && lastDot !== -1) {
      if (lastComma > lastDot) {
        // Formato BR: 1.250,50 -> remove pontos, troca vírgula por ponto
        numericVal = parseFloat(clean.replace(/\./g, '').replace(',', '.'));
      } else {
        // Formato US: 1,250.50 -> remove vírgulas
        numericVal = parseFloat(clean.replace(/,/g, ''));
      }
    } else if (lastComma !== -1) {
      // Apenas vírgula: 1250,50 (BR)
      numericVal = parseFloat(clean.replace(',', '.'));
    } else if (lastDot !== -1) {
      // Apenas ponto: Pode ser 1.250 (BR milhar) ou 1250.50 (US decimal)
      const parts = clean.split('.');
      // Se a última parte tem 3 dígitos, tratamos como milhar (comum em Excel BR)
      if (parts[parts.length - 1].length === 3 && parts.length > 1) {
        numericVal = parseFloat(clean.replace(/\./g, ''));
      } else {
        numericVal = parseFloat(clean);
      }
    } else {
      numericVal = parseFloat(clean);
    }

    if (!isNaN(numericVal)) {
      // Formatação manual para garantir o padrão brasileiro (Ponto para milhar, Vírgula para decimal)
      // Usamos toFixed(2) para evitar erros de precisão de ponto flutuante (ex: 0.79999998 -> 0.80)
      // e atender à solicitação de no máximo duas casas após a vírgula.
      let [intPart, decPart] = numericVal.toFixed(2).split('.');
      
      // Adiciona separador de milhar (ponto)
      intPart = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ".");
      
      return `R$ ${intPart},${decPart}`;
    }
    
    return trimmed;
  };

  const handleFileUpload = (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setFileName(file.name);
    const reader = new FileReader();
    reader.onload = (evt) => {
      const arrayBuffer = evt.target?.result as ArrayBuffer;
      const data = new Uint8Array(arrayBuffer);
      
      const wb = XLSX.read(data, { 
        type: 'array',
        cellNF: true,
        cellText: true,
        cellDates: false 
      });
      
      const wsname = wb.SheetNames[0];
      const ws = wb.Sheets[wsname];
      
      const jsonData = XLSX.utils.sheet_to_json(ws, { 
        header: 1, 
        raw: false,
        defval: ''
      }) as any[][];

      const rows = jsonData.slice(1);
      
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
          dataAssinatura: normalizeDate(String(row[1] || ''), true),
          empresa: String(row[2] || '').trim(),
          objeto: String(row[3] || '').trim(),
          fundamento: String(row[4] || '').trim(),
          vigencia: normalizeDate(String(row[5] || ''), true),
          valor: formatBrazilianCurrency(String(row[6] || '')),
          processo: String(row[7] || '').trim(),
          anulado: false
        };
      }).filter(c => c.numero !== '');

      setContracts(parsedContracts);
    };
    reader.readAsArrayBuffer(file);
  };

  const updateContract = (index: number, field: keyof Contract, value: any) => {
    const updated = [...contracts];
    let finalValue = value;
    
    // Se for um campo de data, tenta normalizar
    if (field === 'dataAssinatura' || field === 'vigencia') {
      finalValue = normalizeDate(String(value));
    }
    
    // Se for o campo de valor, tenta formatar
    if (field === 'valor') {
      finalValue = formatBrazilianCurrency(String(value));
    }
    
    updated[index] = { ...updated[index], [field]: finalValue };
    setContracts(updated);
  };

  const invertAllDates = () => {
    const updated = contracts.map(c => {
      const invert = (dateStr: string) => {
        const parts = dateStr.split('/');
        if (parts.length === 3) {
          // Inverte o primeiro (dia/mês) com o segundo (mês/dia)
          return `${parts[1]}/${parts[0]}/${parts[2]}`;
        }
        return dateStr;
      };

      return {
        ...c,
        dataAssinatura: c.anulado ? c.dataAssinatura : invert(c.dataAssinatura),
        vigencia: invert(c.vigencia)
      };
    });
    setContracts(updated);
  };

  const handleLogoUpload = (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (event) => {
      setLogo(event.target?.result as string);
    };
    reader.readAsDataURL(file);
  };

  const generateHTML = () => {
    if (contracts.length === 0) return;
    setIsGenerating(true);

    const yearSuffix = exercicio.slice(-2);
    
    const tableRows = contracts.map(c => {
      if (c.anulado) {
        return `
          <tr>
            <td class="text-center">${c.numero}</td>
            <td colspan="7" class="anulado">ANULADO</td>
          </tr>
        `;
      }

      // Format number to 3 digits
      const paddedNum = c.numero.padStart(3, '0');
      const pdfName = `Contrato ${paddedNum}.${yearSuffix}.pdf`;

      return `
        <tr>
          <td class="text-center">
            <a href="${pdfName}" target="_blank">${c.numero}</a>
          </td>
          <td>${c.dataAssinatura}</td>
          <td>${c.empresa}</td>
          <td>${c.objeto}</td>
          <td>${c.fundamento}</td>
          <td>${c.vigencia}</td>
          <td>${c.valor}</td>
          <td>${c.processo}</td>
        </tr>
      `;
    }).join('');

    const fullHTML = `
<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <meta http-equiv="content-language" content="pt-br">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Contratos - Exercício ${exercicio}</title>
    <style>
        body { font-family: Arial, sans-serif; margin: 40px; color: #333; line-height: 1.5; }
        .header-container { 
            position: relative; 
            display: flex; 
            align-items: center; 
            justify-content: center; 
            margin-bottom: 30px; 
            min-height: 80px;
        }
        .logo { 
            position: absolute; 
            left: 0; 
            max-height: 80px; 
            max-width: 150px; 
            object-fit: contain; 
        }
        .title-group { text-align: center; }
        @media (max-width: 768px) {
            .header-container { flex-direction: column; position: static; }
            .logo { position: static; margin-bottom: 15px; }
        }
        h1 { margin: 0; text-transform: uppercase; color: #000; font-size: 1.5em; }
        .subtitle { margin: 5px 0 0 0; font-size: 0.85em; font-style: italic; color: #666; }
        table { width: 100%; border-collapse: collapse; margin-top: 20px; font-size: 0.9em; }
        th { background-color: #f4f4f4; border: 1px solid #ddd; padding: 12px 8px; text-align: left; font-weight: bold; }
        td { border: 1px solid #ddd; padding: 8px; }
        tr:nth-child(even) { background-color: #fafafa; }
        tr:hover { background-color: #f1f1f1; }
        .text-center { text-align: center; }
        .anulado { color: red; font-weight: bold; text-align: center; }
        a { color: #2563eb; text-decoration: none; font-weight: 500; }
        a:hover { text-decoration: underline; }
    </style>
</head>
<body>
    <div class="header-container">
        ${logo ? `<img src="${logo}" alt="Logo" class="logo">` : ''}
        <div class="title-group">
            <h1>CONTRATOS DA PREFEITURA MUNICIPAL EXERCÍCIO ${exercicio}</h1>
            <p class="subtitle">* Excluídos contratos celebrados pela Administração Indireta</p>
        </div>
    </div>
    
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

    const blob = new Blob([fullHTML], { type: 'text/html;charset=utf-8' });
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
    setLogo(null);
    if (fileInputRef.current) fileInputRef.current.value = '';
    if (logoInputRef.current) logoInputRef.current.value = '';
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

                {/* Logo Upload */}
                <div>
                  <label className="block text-sm font-medium text-neutral-700 mb-1.5">
                    Logomarca (Opcional)
                  </label>
                  <input
                    type="file"
                    ref={logoInputRef}
                    onChange={handleLogoUpload}
                    accept="image/*"
                    className="hidden"
                  />
                  <div className="flex gap-2">
                    <button
                      onClick={() => logoInputRef.current?.click()}
                      className={`flex-1 flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl border-2 border-dashed transition-all ${
                        logo 
                          ? 'border-emerald-200 bg-emerald-50 text-emerald-700' 
                          : 'border-neutral-200 hover:border-blue-400 hover:bg-neutral-50 text-neutral-600'
                      }`}
                    >
                      <Image size={18} />
                      <span className="truncate text-sm">
                        {logo ? 'Logo Alterar' : 'Importar Logo'}
                      </span>
                    </button>
                    {logo && (
                      <button
                        onClick={() => setLogo(null)}
                        className="p-2.5 text-red-500 hover:bg-red-50 rounded-xl border border-red-100 transition-all"
                        title="Remover Logo"
                      >
                        <Trash2 size={18} />
                      </button>
                    )}
                  </div>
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
                <div className="flex items-center gap-3">
                  <h2 className="text-lg font-semibold flex items-center gap-2">
                    <CheckCircle2 size={20} className="text-emerald-500" />
                    Visualização dos Dados
                  </h2>
                  <span className="text-xs font-medium px-2.5 py-1 bg-neutral-100 text-neutral-600 rounded-full">
                    {contracts.length} Contratos
                  </span>
                </div>
                
                {contracts.length > 0 && (
                  <button
                    onClick={invertAllDates}
                    className="flex items-center gap-2 px-3 py-1.5 text-xs font-medium text-blue-600 bg-blue-50 hover:bg-blue-100 rounded-lg transition-colors border border-blue-200"
                    title="Inverter Dia e Mês de todas as datas"
                  >
                    <RefreshCw size={14} />
                    Inverter Dia/Mês
                  </button>
                )}
              </div>

              <div className="flex-1 overflow-auto">
                {contracts.length > 0 ? (
                  <div className="min-w-[1200px]">
                    <table className="w-full text-sm text-left border-collapse">
                      <thead className="bg-neutral-50 text-neutral-500 font-medium uppercase text-[10px] tracking-wider sticky top-0 z-20">
                        <tr>
                          <th className="px-4 py-3 border-b border-neutral-200">Nº</th>
                          <th className="px-4 py-3 border-b border-neutral-200">Assinatura</th>
                          <th className="px-4 py-3 border-b border-neutral-200">Empresa</th>
                          <th className="px-4 py-3 border-b border-neutral-200">Objeto</th>
                          <th className="px-4 py-3 border-b border-neutral-200">Fundamento</th>
                          <th className="px-4 py-3 border-b border-neutral-200">Vigência</th>
                          <th className="px-4 py-3 border-b border-neutral-200">Valor</th>
                          <th className="px-4 py-3 border-b border-neutral-200">Processo</th>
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
                              className={`hover:bg-neutral-50 transition-colors ${c.anulado ? 'bg-red-50/30' : ''}`}
                            >
                              <td className="px-2 py-2">
                                <input
                                  type="text"
                                  value={c.numero}
                                  onChange={(e) => updateContract(idx, 'numero', e.target.value)}
                                  className="w-full px-2 py-1 bg-transparent border border-transparent hover:border-neutral-200 focus:border-blue-500 focus:bg-white outline-none rounded transition-all font-medium text-blue-600"
                                />
                              </td>
                              <td className="px-2 py-2">
                                <input
                                  type="text"
                                  value={c.dataAssinatura}
                                  onChange={(e) => updateContract(idx, 'dataAssinatura', e.target.value)}
                                  className="w-full px-2 py-1 bg-transparent border border-transparent hover:border-neutral-200 focus:border-blue-500 focus:bg-white outline-none rounded transition-all text-neutral-600"
                                />
                              </td>
                              <td className="px-2 py-2">
                                <input
                                  type="text"
                                  value={c.empresa}
                                  onChange={(e) => updateContract(idx, 'empresa', e.target.value)}
                                  className="w-full px-2 py-1 bg-transparent border border-transparent hover:border-neutral-200 focus:border-blue-500 focus:bg-white outline-none rounded transition-all text-neutral-600"
                                />
                              </td>
                              <td className="px-2 py-2">
                                <input
                                  type="text"
                                  value={c.objeto}
                                  onChange={(e) => updateContract(idx, 'objeto', e.target.value)}
                                  className="w-full px-2 py-1 bg-transparent border border-transparent hover:border-neutral-200 focus:border-blue-500 focus:bg-white outline-none rounded transition-all text-neutral-600"
                                />
                              </td>
                              <td className="px-2 py-2">
                                <input
                                  type="text"
                                  value={c.fundamento}
                                  onChange={(e) => updateContract(idx, 'fundamento', e.target.value)}
                                  className="w-full px-2 py-1 bg-transparent border border-transparent hover:border-neutral-200 focus:border-blue-500 focus:bg-white outline-none rounded transition-all text-neutral-600"
                                />
                              </td>
                              <td className="px-2 py-2">
                                <input
                                  type="text"
                                  value={c.vigencia}
                                  onChange={(e) => updateContract(idx, 'vigencia', e.target.value)}
                                  className="w-full px-2 py-1 bg-transparent border border-transparent hover:border-neutral-200 focus:border-blue-500 focus:bg-white outline-none rounded transition-all text-neutral-600"
                                />
                              </td>
                              <td className="px-2 py-2">
                                <input
                                  type="text"
                                  value={c.valor}
                                  onChange={(e) => updateContract(idx, 'valor', e.target.value)}
                                  className="w-full px-2 py-1 bg-transparent border border-transparent hover:border-neutral-200 focus:border-blue-500 focus:bg-white outline-none rounded transition-all text-neutral-600"
                                />
                              </td>
                              <td className="px-2 py-2">
                                <input
                                  type="text"
                                  value={c.processo}
                                  onChange={(e) => updateContract(idx, 'processo', e.target.value)}
                                  className="w-full px-2 py-1 bg-transparent border border-transparent hover:border-neutral-200 focus:border-blue-500 focus:bg-white outline-none rounded transition-all text-neutral-600"
                                />
                              </td>
                            </motion.tr>
                          ))}
                        </AnimatePresence>
                      </tbody>
                    </table>
                  </div>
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
