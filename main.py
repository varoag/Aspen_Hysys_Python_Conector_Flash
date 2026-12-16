"""Interfaz local de selección de archivos y ejecución en hilo COM dedicado."""
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from threading import Thread
from queue import Queue, Empty
from pathlib import Path
from hysys_universal.engine import run

class App(tk.Tk):
    """Ventana principal; conserva las rutas y una cola de eventos del trabajador."""
    def __init__(self):
        super().__init__(); self.title('HYSYS Universal Connector'); self.geometry('850x430')
        self.paths=[tk.StringVar(),tk.StringVar()]; self.events=Queue(); self.busy=False
        for i,(label,ext) in enumerate([('Simulación HSC','*.hsc'),('Archivo Excel','*.xlsx')]):
            frame=ttk.Frame(self,padding=10); frame.pack(fill='x')
            ttk.Label(frame,text=label,width=20).pack(side='left')
            ttk.Entry(frame,textvariable=self.paths[i]).pack(side='left',fill='x',expand=True)
            ttk.Button(frame,text='Examinar',command=lambda i=i,ext=ext:self.select(i,ext)).pack(side='right')
        self.button=ttk.Button(self,text='Ejecutar simulación',command=self.execute); self.button.pack(pady=12)
        self.log=tk.Text(self,height=12); self.log.pack(fill='both',expand=True,padx=10,pady=10)
        self.protocol('WM_DELETE_WINDOW',self.close); self.after(100,self.poll)
    def select(self,i:int,ext:str)->None:
        """Selecciona archivo para la posición i, filtrado por extensión ext."""
        p=filedialog.askopenfilename(filetypes=[('Archivo',ext)])
        if p:self.paths[i].set(p)
    def execute(self)->None:
        """Captura rutas y lanza trabajador; no bloquea la interfaz."""
        if self.busy:return
        if not all(p.get() for p in self.paths):messagebox.showwarning('Archivos','Seleccione ambos archivos');return
        paths=[Path(p.get()) for p in self.paths]; self.busy=True; self.button.state(['disabled'])
        def worker():
            try:
                rows=run(*paths,notify=lambda m:self.events.put(('log',m)))
                self.events.put(('done',f'{len(rows)} resultados recuperados. Revise Registro.'))
            except Exception as e:self.events.put(('error',str(e)))
        Thread(target=worker,daemon=False).start()
    def poll(self)->None:
        """Consume mensajes en el hilo de Tkinter y actualiza controles."""
        try:
            while True:
                kind,msg=self.events.get_nowait(); self.log.insert('end',msg+'\n'); self.log.see('end')
                if kind!='log':
                    self.busy=False; self.button.state(['!disabled'])
                    (messagebox.showerror if kind=='error' else messagebox.showinfo)('Ejecución',msg)
        except Empty:pass
        self.after(100,self.poll)
    def close(self)->None:
        """Evita cerrar la interfaz durante una ejecución activa."""
        if self.busy:messagebox.showwarning('En curso','Espere a que termine la ejecución')
        else:self.destroy()

if __name__=='__main__':App().mainloop()
