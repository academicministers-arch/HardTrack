create table if not exists shops(id serial primary key,name text not null,address text,phone text,currency text default 'UGX');
create table if not exists users(id serial primary key,shop_id int references shops(id) on delete cascade,owner_name text,login_id text unique not null,password_hash text not null);
create table if not exists products(id serial primary key,shop_id int references shops(id) on delete cascade,name text not null,brand text default '',bar_number text default '',spec text default '',unit text default 'pcs',cost_price numeric(14,2) default 0,selling_price numeric(14,2) default 0,stock_balance numeric(14,2) default 0,reorder_level numeric(14,2) default 5,created_at timestamptz default now());
create table if not exists sales(id serial primary key,shop_id int references shops(id) on delete cascade,receipt_no text,customer text,total numeric(14,2),pdf_url text,created_at timestamptz default now());
create table if not exists sale_items(id serial primary key,sale_id int references sales(id) on delete cascade,product_id int,name text,qty numeric(14,2),price numeric(14,2));
create table if not exists stock_movements(id serial primary key,shop_id int references shops(id) on delete cascade,product_id int references products(id) on delete cascade,change numeric(14,2),balance_after numeric(14,2),reason text,created_at timestamptz default now());
create index if not exists i_prod on products(shop_id);create index if not exists i_sales on sales(shop_id,created_at);create index if not exists i_mv on stock_movements(product_id,created_at);

alter table products add column if not exists batch_no text default '';
alter table stock_movements add column if not exists batch_no text default '';
alter table sales add column if not exists payment_method text;
alter table sales add column if not exists amount_paid numeric(14,2);
alter table sales add column if not exists served_by text default '';
alter table users add column if not exists recovery_hash text;
alter table users add column if not exists recovery_fails int default 0;
alter table users add column if not exists recovery_locked_until timestamptz;

-- ===== v3: tax, roles, archived items, customers & credit, returns =====
alter table shops add column if not exists tax_rate numeric(5,2) default 0;
alter table shops add column if not exists tax_name text default 'VAT';
alter table shops add column if not exists tax_inclusive boolean default true;
alter table shops add column if not exists tin text default '';
alter table users add column if not exists role text default 'owner';
alter table users add column if not exists active boolean default true;
alter table products add column if not exists archived boolean default false;
create table if not exists customers(id serial primary key,shop_id int references shops(id) on delete cascade,name text not null,phone text default '',address text default '',created_at timestamptz default now());
create index if not exists i_cust on customers(shop_id);
alter table sales add column if not exists subtotal numeric(14,2);
alter table sales add column if not exists discount numeric(14,2) default 0;
alter table sales add column if not exists tax numeric(14,2) default 0;
alter table sales add column if not exists tax_rate numeric(5,2) default 0;
alter table sales add column if not exists tax_inclusive boolean default true;
alter table sales add column if not exists customer_id int references customers(id);
create index if not exists i_sales_cust on sales(customer_id);
create table if not exists returns(id serial primary key,shop_id int references shops(id) on delete cascade,sale_id int references sales(id),customer_id int references customers(id),return_no text,refund_total numeric(14,2) default 0,tax_refunded numeric(14,2) default 0,refund_method text,reason text default '',processed_by text default '',created_at timestamptz default now());
create index if not exists i_ret_sale on returns(sale_id);
create table if not exists return_items(id serial primary key,return_id int references returns(id) on delete cascade,sale_item_id int,product_id int,name text,qty numeric(14,2),line_refund numeric(14,2),restock boolean default true);
create table if not exists customer_payments(id serial primary key,shop_id int references shops(id) on delete cascade,customer_id int references customers(id) on delete cascade,pay_no text,amount numeric(14,2),method text,note text default '',balance_after numeric(14,2),received_by text default '',created_at timestamptz default now());
create index if not exists i_pay_cust on customer_payments(customer_id);