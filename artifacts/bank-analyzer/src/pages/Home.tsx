import React, { useState, useRef, useMemo } from "react";
import * as XLSX from "xlsx";
import { UploadCloud, FileSpreadsheet, Plus, X, Search, IndianRupee, PieChart, CalendarRange } from "lucide-react";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from "@/components/ui/select";
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from "@/components/ui/card";
import { Badge } from "@/components/ui/badge";

export default function Home() {
  const [file, setFile] = useState<File | null>(null);
  const [columns, setColumns] = useState<string[]>([]);
  const [data, setData] = useState<any[]>([]);
  const [payedToColumn, setPayedToColumn] = useState<string>("");
  const [amountColumn, setAmountColumn] = useState<string>("");
  const [dateColumn, setDateColumn] = useState<string>("");
  const [dateFrom, setDateFrom] = useState<string>("");
  const [dateTo, setDateTo] = useState<string>("");
  const [keywords, setKeywords] = useState<string[]>([]);
  const [keywordInput, setKeywordInput] = useState("");
  const [isDragging, setIsDragging] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleFileUpload = (uploadedFile: File) => {
    setFile(uploadedFile);
    const reader = new FileReader();
    reader.onload = (e) => {
      const arrayBuffer = e.target?.result;
      if (arrayBuffer) {
        const workbook = XLSX.read(arrayBuffer, { type: "array", cellDates: true });
        const sheetName = workbook.SheetNames[0];
        const sheet = workbook.Sheets[sheetName];
        const jsonData = XLSX.utils.sheet_to_json(sheet, { raw: false, dateNF: "yyyy-mm-dd" }) as any[];

        if (jsonData.length > 0) {
          const cols = Object.keys(jsonData[0]);
          setColumns(cols);
          setData(jsonData);

          const likelyPayedTo = cols.find(c =>
            /narration|particulars|description|payee|remark|merchant|paid.?to/i.test(c)
          );
          const likelyAmount = cols.find(c =>
            /amount|withdrawal|debit|credit/i.test(c)
          );
          const likelyDate = cols.find(c =>
            /date|txn.?date|transaction.?date|value.?date|posting.?date/i.test(c)
          );

          if (likelyPayedTo) setPayedToColumn(likelyPayedTo);
          if (likelyAmount) setAmountColumn(likelyAmount);
          if (likelyDate) setDateColumn(likelyDate);

          setDateFrom("");
          setDateTo("");
          setKeywords([]);
        }
      }
    };
    reader.readAsArrayBuffer(uploadedFile);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      const droppedFile = e.dataTransfer.files[0];
      if (/\.(xlsx|xls|csv)$/i.test(droppedFile.name)) {
        handleFileUpload(droppedFile);
      }
    }
  };

  const addKeyword = () => {
    const trimmed = keywordInput.trim();
    if (trimmed && !keywords.includes(trimmed)) {
      setKeywords([...keywords, trimmed]);
      setKeywordInput("");
    }
  };

  const removeKeyword = (kw: string) => {
    setKeywords(keywords.filter(k => k !== kw));
  };

  const parseAmount = (val: any): number => {
    if (typeof val === "number") return val;
    if (typeof val === "string") {
      const parsed = parseFloat(val.replace(/,/g, "").trim());
      return isNaN(parsed) ? 0 : parsed;
    }
    return 0;
  };

  const parseRowDate = (val: any): Date | null => {
    if (!val) return null;
    if (val instanceof Date) return val;
    const d = new Date(val);
    return isNaN(d.getTime()) ? null : d;
  };

  const toInputDate = (d: Date) => d.toISOString().slice(0, 10);

  const { minDate, maxDate } = useMemo(() => {
    if (!dateColumn || data.length === 0) return { minDate: "", maxDate: "" };
    let min: Date | null = null;
    let max: Date | null = null;
    for (const row of data) {
      const d = parseRowDate(row[dateColumn]);
      if (!d) continue;
      if (!min || d < min) min = d;
      if (!max || d > max) max = d;
    }
    return {
      minDate: min ? toInputDate(min) : "",
      maxDate: max ? toInputDate(max) : "",
    };
  }, [dateColumn, data]);

  const filteredData = useMemo(() => {
    if (!dateColumn || (!dateFrom && !dateTo)) return data;
    const from = dateFrom ? new Date(dateFrom) : null;
    const to = dateTo ? new Date(dateTo + "T23:59:59") : null;
    return data.filter(row => {
      const d = parseRowDate(row[dateColumn]);
      if (!d) return true;
      if (from && d < from) return false;
      if (to && d > to) return false;
      return true;
    });
  }, [data, dateColumn, dateFrom, dateTo]);

  const formatCurrency = (amount: number) =>
    amount.toLocaleString("en-IN", { style: "currency", currency: "INR" });

  const results = useMemo(() => {
    if (!payedToColumn || !amountColumn || filteredData.length === 0) return null;

    let totalMatched = 0;
    let totalAll = 0;
    const keywordStats = keywords.map(kw => ({ keyword: kw, total: 0, count: 0 }));
    const matchedIndices = new Set<number>();

    filteredData.forEach((row, index) => {
      const amount = Math.abs(parseAmount(row[amountColumn]));
      if (amount === 0) return;
      totalAll += amount;

      const payee = (row[payedToColumn] ?? "").toString().toLowerCase();

      for (const stat of keywordStats) {
        if (payee.includes(stat.keyword.toLowerCase())) {
          stat.total += amount;
          stat.count += 1;
          totalMatched += amount;
          matchedIndices.add(index);
          break;
        }
      }
    });

    const othersTotal = totalAll - totalMatched;
    const othersCount = filteredData.length - matchedIndices.size;

    return { keywordStats, othersTotal, othersCount, totalAll, totalCount: filteredData.length };
  }, [filteredData, payedToColumn, amountColumn, keywords]);

  const dateRangeLabel = useMemo(() => {
    if (!dateColumn) return null;
    if (!dateFrom && !dateTo) return minDate && maxDate ? `All transactions (${minDate} to ${maxDate})` : null;
    if (dateFrom && dateTo) return `${dateFrom} to ${dateTo}`;
    if (dateFrom) return `From ${dateFrom}`;
    return `Until ${dateTo}`;
  }, [dateColumn, dateFrom, dateTo, minDate, maxDate]);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 pb-20">
      <header className="bg-white border-b border-slate-200 sticky top-0 z-10">
        <div className="max-w-5xl mx-auto px-6 h-16 flex items-center gap-3">
          <div className="w-8 h-8 rounded-lg bg-primary text-primary-foreground flex items-center justify-center">
            <PieChart className="w-5 h-5" />
          </div>
          <h1 className="text-lg font-semibold tracking-tight">Statement Analyzer</h1>
        </div>
      </header>

      <main className="max-w-5xl mx-auto px-6 pt-10 space-y-8 animate-in fade-in slide-in-from-bottom-4 duration-500">

        {/* Step 1: Upload */}
        <div className={`transition-opacity duration-300 ${file ? "opacity-50 hover:opacity-100 focus-within:opacity-100" : "opacity-100"}`}>
          <div className="flex items-center gap-2 mb-4">
            <span className="w-6 h-6 rounded-full bg-slate-200 text-slate-700 text-sm font-medium flex items-center justify-center">1</span>
            <h2 className="text-xl font-medium">Upload Statement</h2>
          </div>

          <div
            data-testid="upload-dropzone"
            className={`border-2 border-dashed rounded-xl p-10 flex flex-col items-center justify-center text-center transition-colors ${
              isDragging ? "border-primary bg-primary/5" : "border-slate-300 bg-white hover:border-slate-400 hover:bg-slate-50"
            }`}
            onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={handleDrop}
          >
            <div className="w-12 h-12 rounded-full bg-slate-100 flex items-center justify-center mb-4">
              <UploadCloud className="w-6 h-6 text-slate-500" />
            </div>
            <h3 className="text-base font-medium mb-1">Drag & drop your bank statement</h3>
            <p className="text-sm text-slate-500 mb-6">Supports .xlsx, .xls, .csv files</p>
            <input
              type="file"
              accept=".xlsx,.xls,.csv"
              className="hidden"
              ref={fileInputRef}
              data-testid="input-file"
              onChange={(e) => e.target.files?.[0] && handleFileUpload(e.target.files[0])}
            />
            <Button data-testid="button-browse" onClick={() => fileInputRef.current?.click()} variant="secondary">
              Browse Files
            </Button>
            {file && (
              <div className="mt-4 inline-flex items-center gap-2 px-3 py-1.5 bg-green-50 text-green-700 rounded-md text-sm font-medium border border-green-200">
                <FileSpreadsheet className="w-4 h-4" />
                {file.name}
              </div>
            )}
          </div>
        </div>

        {/* Step 2: Configure */}
        {file && columns.length > 0 && (
          <div className="animate-in fade-in slide-in-from-bottom-4 duration-500">
            <div className="flex items-center gap-2 mb-4">
              <span className="w-6 h-6 rounded-full bg-slate-200 text-slate-700 text-sm font-medium flex items-center justify-center">2</span>
              <h2 className="text-xl font-medium">Configure Analyzer</h2>
            </div>

            <Card>
              <CardContent className="p-6 space-y-6">
                {/* Column selectors */}
                <div className="grid md:grid-cols-3 gap-6">
                  <div className="space-y-2">
                    <label className="text-sm font-medium text-slate-700">Merchant / Description Column</label>
                    <Select value={payedToColumn} onValueChange={setPayedToColumn}>
                      <SelectTrigger data-testid="select-payed-to">
                        <SelectValue placeholder="Select column" />
                      </SelectTrigger>
                      <SelectContent>
                        {columns.map(col => (
                          <SelectItem key={col} value={col}>{col}</SelectItem>
                        ))}
                      </SelectContent>
                    </Select>
                  </div>
                  <div className="space-y-2">
                    <label className="text-sm font-medium text-slate-700">Amount Column</label>
                    <Select value={amountColumn} onValueChange={setAmountColumn}>
                      <SelectTrigger data-testid="select-amount">
                        <SelectValue placeholder="Select column" />
                      </SelectTrigger>
                      <SelectContent>
                        {columns.map(col => (
                          <SelectItem key={col} value={col}>{col}</SelectItem>
                        ))}
                      </SelectContent>
                    </Select>
                  </div>
                  <div className="space-y-2">
                    <label className="text-sm font-medium text-slate-700">Date Column</label>
                    <Select value={dateColumn} onValueChange={(val) => { setDateColumn(val); setDateFrom(""); setDateTo(""); }}>
                      <SelectTrigger data-testid="select-date">
                        <SelectValue placeholder="Select column" />
                      </SelectTrigger>
                      <SelectContent>
                        {columns.map(col => (
                          <SelectItem key={col} value={col}>{col}</SelectItem>
                        ))}
                      </SelectContent>
                    </Select>
                  </div>
                </div>

                {/* Date range filter */}
                {dateColumn && (
                  <div className="space-y-3 pt-4 border-t border-slate-100">
                    <div className="flex items-center gap-2">
                      <CalendarRange className="w-4 h-4 text-slate-500" />
                      <label className="text-sm font-medium text-slate-700">Date Range Filter</label>
                      {(dateFrom || dateTo) && (
                        <button
                          onClick={() => { setDateFrom(""); setDateTo(""); }}
                          className="ml-auto text-xs text-slate-400 hover:text-slate-700 underline"
                          data-testid="button-clear-dates"
                        >
                          Clear
                        </button>
                      )}
                    </div>
                    <div className="grid sm:grid-cols-2 gap-4">
                      <div className="space-y-1">
                        <label className="text-xs text-slate-500">From</label>
                        <Input
                          type="date"
                          data-testid="input-date-from"
                          value={dateFrom}
                          min={minDate}
                          max={dateTo || maxDate}
                          onChange={(e) => setDateFrom(e.target.value)}
                        />
                      </div>
                      <div className="space-y-1">
                        <label className="text-xs text-slate-500">To</label>
                        <Input
                          type="date"
                          data-testid="input-date-to"
                          value={dateTo}
                          min={dateFrom || minDate}
                          max={maxDate}
                          onChange={(e) => setDateTo(e.target.value)}
                        />
                      </div>
                    </div>
                    {minDate && maxDate && (
                      <p className="text-xs text-slate-400">
                        Data spans {minDate} to {maxDate} ({data.length} transactions)
                      </p>
                    )}
                  </div>
                )}

                {/* Keywords */}
                <div className="space-y-3 pt-4 border-t border-slate-100">
                  <label className="text-sm font-medium text-slate-700">Track Keywords</label>
                  <div className="flex gap-2">
                    <div className="relative flex-1 max-w-sm">
                      <Search className="w-4 h-4 absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" />
                      <Input
                        data-testid="input-keyword"
                        placeholder="e.g. Zomato, Amazon, Uber..."
                        className="pl-9"
                        value={keywordInput}
                        onChange={(e) => setKeywordInput(e.target.value)}
                        onKeyDown={(e) => e.key === "Enter" && addKeyword()}
                      />
                    </div>
                    <Button data-testid="button-add-keyword" onClick={addKeyword} variant="secondary">
                      <Plus className="w-4 h-4 mr-1" /> Add
                    </Button>
                  </div>

                  {keywords.length > 0 ? (
                    <div className="flex flex-wrap gap-2 pt-2">
                      {keywords.map(kw => (
                        <Badge
                          key={kw}
                          variant="secondary"
                          data-testid={`badge-keyword-${kw}`}
                          className="px-3 py-1.5 text-sm bg-slate-100 hover:bg-slate-200 border-none font-normal text-slate-700 flex items-center gap-1.5"
                        >
                          {kw}
                          <button
                            onClick={() => removeKeyword(kw)}
                            data-testid={`button-remove-keyword-${kw}`}
                            className="text-slate-400 hover:text-slate-700 focus:outline-none"
                          >
                            <X className="w-3.5 h-3.5" />
                          </button>
                        </Badge>
                      ))}
                    </div>
                  ) : (
                    <p className="text-sm text-slate-500 pt-2">Add keywords to see how much you spent on them.</p>
                  )}
                </div>
              </CardContent>
            </Card>
          </div>
        )}

        {/* Step 3: Results */}
        {results && keywords.length > 0 && (
          <div className="animate-in fade-in slide-in-from-bottom-4 duration-500">
            <div className="flex items-center gap-2 mb-4">
              <span className="w-6 h-6 rounded-full bg-slate-200 text-slate-700 text-sm font-medium flex items-center justify-center">3</span>
              <h2 className="text-xl font-medium">Your Spending</h2>
              {dateRangeLabel && (
                <span className="ml-auto text-xs text-slate-400 bg-slate-100 px-2 py-1 rounded-md">{dateRangeLabel}</span>
              )}
            </div>

            <div className="grid md:grid-cols-3 gap-6 mb-6">
              <Card className="md:col-span-1 bg-slate-900 text-white border-none shadow-md">
                <CardHeader className="pb-2">
                  <CardDescription className="text-slate-300">Total Analyzed</CardDescription>
                  <CardTitle data-testid="text-total-all" className="text-3xl font-semibold tracking-tight">
                    {formatCurrency(results.totalAll)}
                  </CardTitle>
                </CardHeader>
                <CardContent>
                  <p className="text-sm text-slate-400">{results.totalCount} transactions</p>
                </CardContent>
              </Card>
            </div>

            <div className="grid gap-3">
              {results.keywordStats.map(stat => (
                <div
                  key={stat.keyword}
                  data-testid={`card-keyword-${stat.keyword}`}
                  className="bg-white border border-slate-200 rounded-xl p-4 flex items-center justify-between shadow-sm hover:shadow-md transition-shadow"
                >
                  <div className="flex items-center gap-4">
                    <div className="w-10 h-10 rounded-full bg-primary/10 text-primary flex items-center justify-center font-semibold text-sm">
                      {stat.keyword.charAt(0).toUpperCase()}
                    </div>
                    <div>
                      <h3 className="font-medium text-slate-900">{stat.keyword}</h3>
                      <p className="text-sm text-slate-500">{stat.count} transactions</p>
                    </div>
                  </div>
                  <div className="text-right">
                    <div data-testid={`text-total-${stat.keyword}`} className="text-lg font-semibold text-slate-900">
                      {formatCurrency(stat.total)}
                    </div>
                    <div className="text-xs text-slate-400">
                      {results.totalAll > 0 ? Math.round((stat.total / results.totalAll) * 100) : 0}% of total
                    </div>
                  </div>
                </div>
              ))}

              <div className="bg-slate-50 border border-slate-200 rounded-xl p-4 flex items-center justify-between mt-2">
                <div className="flex items-center gap-4">
                  <div className="w-10 h-10 rounded-full bg-slate-200 text-slate-500 flex items-center justify-center">
                    <IndianRupee className="w-5 h-5" />
                  </div>
                  <div>
                    <h3 className="font-medium text-slate-700">Others / Unmatched</h3>
                    <p className="text-sm text-slate-500">{results.othersCount} transactions</p>
                  </div>
                </div>
                <div className="text-right">
                  <div data-testid="text-total-others" className="text-lg font-medium text-slate-700">
                    {formatCurrency(results.othersTotal)}
                  </div>
                  <div className="text-xs text-slate-400">
                    {results.totalAll > 0 ? Math.round((results.othersTotal / results.totalAll) * 100) : 0}% of total
                  </div>
                </div>
              </div>
            </div>
          </div>
        )}
      </main>
    </div>
  );
}
