# Control Financiero

App de control de finanzas personales con sincronización en la nube.

## Desplegar en Vercel (Opción más fácil)

1. Descomprimí el ZIP
2. Andá a [vercel.com](https://vercel.com) y logueate (podés usar GitHub)
3. Click en **"Add New..." → "Project"**
4. Click en **"Upload"** y arrastrá la carpeta `control-financiero-app`
5. Click **"Deploy"**
6. ¡Listo! Te da una URL tipo `tu-app.vercel.app`

## Desplegar con GitHub + Vercel (Recomendado)

1. Subí la carpeta a un repositorio de GitHub
2. En Vercel, importá el repositorio
3. Vercel detecta automáticamente que es Vite
4. Click **"Deploy"**

## Configuración de Supabase

Las credenciales de Supabase ya están configuradas en el código.

### Tablas necesarias (ejecutar en SQL Editor de Supabase):

```sql
-- Tabla de transacciones
CREATE TABLE transactions (
  id BIGSERIAL PRIMARY KEY,
  user_id UUID REFERENCES auth.users(id) ON DELETE CASCADE,
  type TEXT NOT NULL,
  date DATE NOT NULL,
  amount DECIMAL NOT NULL,
  category TEXT NOT NULL,
  description TEXT,
  client TEXT,
  created_at TIMESTAMPTZ DEFAULT NOW()
);

-- Tabla de presupuestos
CREATE TABLE budgets (
  id BIGSERIAL PRIMARY KEY,
  user_id UUID REFERENCES auth.users(id) ON DELETE CASCADE,
  month TEXT NOT NULL,
  category TEXT NOT NULL,
  amount DECIMAL NOT NULL,
  UNIQUE(user_id, month, category)
);

-- Tabla de tarjetas de crédito
CREATE TABLE credit_cards (
  id BIGSERIAL PRIMARY KEY,
  user_id UUID REFERENCES auth.users(id) ON DELETE CASCADE,
  name TEXT NOT NULL,
  bank TEXT,
  close_day INTEGER,
  due_day INTEGER,
  color TEXT
);

-- Tabla de compras con tarjeta
CREATE TABLE card_purchases (
  id BIGSERIAL PRIMARY KEY,
  user_id UUID REFERENCES auth.users(id) ON DELETE CASCADE,
  card_id BIGINT REFERENCES credit_cards(id) ON DELETE CASCADE,
  date DATE NOT NULL,
  amount DECIMAL NOT NULL,
  description TEXT,
  installments INTEGER DEFAULT 1,
  paid_installments INTEGER DEFAULT 0,
  paid BOOLEAN DEFAULT FALSE
);

-- Tabla de proveedores
CREATE TABLE suppliers (
  id BIGSERIAL PRIMARY KEY,
  user_id UUID REFERENCES auth.users(id) ON DELETE CASCADE,
  name TEXT NOT NULL,
  phone TEXT,
  notes TEXT
);

-- Tabla de movimientos con proveedores
CREATE TABLE supplier_movements (
  id BIGSERIAL PRIMARY KEY,
  user_id UUID REFERENCES auth.users(id) ON DELETE CASCADE,
  supplier_id BIGINT REFERENCES suppliers(id) ON DELETE CASCADE,
  type TEXT NOT NULL,
  date DATE NOT NULL,
  amount DECIMAL NOT NULL,
  description TEXT
);

-- Tabla de configuración
CREATE TABLE user_settings (
  id BIGSERIAL PRIMARY KEY,
  user_id UUID REFERENCES auth.users(id) ON DELETE CASCADE UNIQUE,
  savings_goal DECIMAL DEFAULT 0
);

-- Habilitar Row Level Security
ALTER TABLE transactions ENABLE ROW LEVEL SECURITY;
ALTER TABLE budgets ENABLE ROW LEVEL SECURITY;
ALTER TABLE credit_cards ENABLE ROW LEVEL SECURITY;
ALTER TABLE card_purchases ENABLE ROW LEVEL SECURITY;
ALTER TABLE suppliers ENABLE ROW LEVEL SECURITY;
ALTER TABLE supplier_movements ENABLE ROW LEVEL SECURITY;
ALTER TABLE user_settings ENABLE ROW LEVEL SECURITY;

-- Políticas de seguridad
CREATE POLICY "Users can manage own transactions" ON transactions FOR ALL USING (auth.uid() = user_id);
CREATE POLICY "Users can manage own budgets" ON budgets FOR ALL USING (auth.uid() = user_id);
CREATE POLICY "Users can manage own cards" ON credit_cards FOR ALL USING (auth.uid() = user_id);
CREATE POLICY "Users can manage own purchases" ON card_purchases FOR ALL USING (auth.uid() = user_id);
CREATE POLICY "Users can manage own suppliers" ON suppliers FOR ALL USING (auth.uid() = user_id);
CREATE POLICY "Users can manage own movements" ON supplier_movements FOR ALL USING (auth.uid() = user_id);
CREATE POLICY "Users can manage own settings" ON user_settings FOR ALL USING (auth.uid() = user_id);
```

## Desarrollo local

```bash
npm install
npm run dev
```

## Funcionalidades

- ✅ Login/Registro con email
- ✅ Dashboard con gráficos
- ✅ Presupuesto por categorías
- ✅ Registro de ingresos/gastos
- ✅ Tarjetas de crédito con cuotas
- ✅ Cuenta corriente proveedores
- ✅ Metas de ahorro
- ✅ Exportación Excel/PDF
- ✅ Sincronización en la nube
- ✅ Responsive (funciona en celular)
