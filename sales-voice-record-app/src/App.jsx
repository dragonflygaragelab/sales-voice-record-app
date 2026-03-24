import { useEffect, useMemo, useState } from 'react';
import { utils, writeFileXLSX } from 'xlsx';

const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;

function App() {
  const [recording, setRecording] = useState(false);
  const [sttText, setSttText] = useState('');
  const [history, setHistory] = useState([]);
  const [supported, setSupported] = useState(!!SpeechRecognition);
  const [lang, setLang] = useState('ja-JP');

  const [recognizer, setRecognizer] = useState(null);

  useEffect(() => {
    if (!SpeechRecognition) {
      return;
    }

    const r = new SpeechRecognition();
    r.continuous = true;
    r.interimResults = true;
    r.lang = lang;

    r.onresult = (event) => {
      let final = '';
      for (let i = event.resultIndex; i < event.results.length; i += 1) {
        const transcript = event.results[i][0].transcript;
        if (event.results[i].isFinal) {
          final += transcript;
        }
      }

      if (final) {
        setSttText((prev) => (prev ? `${prev}\n` : '') + final);
      }
    };

    r.onerror = (event) => {
      console.error('Speech recognition error:', event.error);
    };

    setRecognizer(r);

    return () => {
      r.stop();
    };
  }, [lang]);

  const toggleRecording = () => {
    if (!recognizer) return;

    if (!recording) {
      setSttText('');
      try {
        recognizer.start();
        setRecording(true);
      } catch (e) {
        console.error(e);
      }
    } else {
      recognizer.stop();
      setRecording(false);
    }
  };

  const addEntry = () => {
    if (!sttText.trim()) {
      alert('記録が空です。音声を入力してください。');
      return;
    }
    const newEntry = {
      id: Date.now(),
      role: 'sales',
      text: sttText.trim(),
      createdAt: new Date().toLocaleString(),
    };
    setHistory((prev) => [newEntry, ...prev]);
    setSttText('');
  };

  const exportExcel = () => {
    if (!history.length) {
      alert('エントリがありません。');
      return;
    }

    const rows = history
      .slice()
      .reverse()
      .map((entry, index) => ({
        'No.': index + 1,
        '記録内容': entry.text,
        '記録日時': entry.createdAt,
      }));

    const ws = utils.json_to_sheet(rows);

    // 列幅設定
    ws['!cols'] = [
      { wpx: 50 },  // No.
      { wpx: 800 }, // 記録内容
      { wpx: 135 }, // 記録日時
    ];

    // 行の高さ設定（ヘッダー行 + データ行）
    ws['!rows'] = [
      {}, // ヘッダー行はデフォルト
      ...rows.map(() => ({ hpx: 75 })), // データ行は75px
    ];

    // セルのスタイル設定
    const range = utils.decode_range(ws['!ref']);
    for (let row = range.s.r; row <= range.e.r; row++) {
      for (let col = range.s.c; col <= range.e.c; col++) {
        const cellAddress = utils.encode_cell({ r: row, c: col });
        if (!ws[cellAddress]) continue;

        // A列（No.）：中央揃え
        if (col === 0) {
          ws[cellAddress].s = {
            alignment: {
              vertical: 'center',
              horizontal: 'center',
            },
          };
        }
        // B列（記録内容）：上揃え、左揃え、折り返し
        else if (col === 1) {
          ws[cellAddress].s = {
            alignment: {
              vertical: 'top',
              horizontal: 'left',
              wrapText: true,
            },
          };
        }
        // C列（記録日時）：中央揃え
        else if (col === 2) {
          ws[cellAddress].s = {
            alignment: {
              vertical: 'center',
              horizontal: 'center',
            },
          };
        }
      }
    }

    const wb = utils.book_new();
    utils.book_append_sheet(wb, ws, '音声記録');
    writeFileXLSX(wb, 'sales_voice_records.xlsx', { bookType: 'xlsx', cellStyles: true });
  };

  const canSpeech = useMemo(() => (!SpeechRecognition ? false : true), []);

  return (
    <main className="app">
      <h1>Sales Voice Record App</h1>

      <section className="card">
        <h2>Voice Input</h2>
        {canSpeech ? (
          <>
            <label>
              Language: 
              <select value={lang} onChange={(e) => setLang(e.target.value)}>
                <option value="ja-JP">日本語 (ja-JP)</option>
                <option value="en-US">英語 (en-US)</option>
              </select>
            </label>
            <div className="control-buttons">
              <button onClick={toggleRecording} className={recording ? 'stop' : 'start'}>
                {recording ? 'Stop Recording' : 'Start Recording'}
              </button>
              <button className="save" onClick={addEntry}>Save Record</button>
            </div>
            <textarea value={sttText} onChange={(e) => setSttText(e.target.value)} placeholder="Transcription appears here" />
          </>
        ) : (
          <p>このブラウザは Web Speech API に対応していません。Chrome または Edge をお試しください。</p>
        )}
      </section>

      <section className="card">
        <h2>History</h2>
        <button className="export" onClick={exportExcel}>Export to Excel</button>
        <ul className="history-list">
          {history.map((item) => (
            <li key={item.id}>
              <div><strong>User:</strong> Sales Staff</div>
              <div><strong>Date:</strong> {item.createdAt}</div>
              <p>{item.text}</p>
            </li>
          ))}
          {history.length === 0 && <div>No records yet</div>}
        </ul>
      </section>
    </main>
  );
}

export default App;
