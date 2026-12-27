# Backend kiểm kê (tài nguyên mới, tách khỏi trang tra cứu giá)

## Cài đặt
1. Tạo Google Sheet mới và project Apps Script mới, dán `Code.gs`. Thêm Script Properties `SECRET`, `SHEET_ID`. Deploy Web app: Execute as Me, access Anyone.
2. `npx wrangler d1 create kiemke` rồi điền id vào `wrangler.toml`.
3. `npx wrangler queues create kiemke-sync` và `npx wrangler queues create kiemke-dlq`
4. `npx wrangler d1 execute kiemke --remote --file=schema.sql`
5. `npx wrangler secret put GAS_URL` và `npx wrangler secret put GAS_SECRET`
6. `npx wrangler deploy`

## Tạo quản trị viên đầu tiên
Chọn một mã bí mật dài, lấy SHA-256: `printf %s 'MA_BI_MAT' | sha256sum`, rồi:

`npx wrangler d1 execute kiemke --remote --command "INSERT INTO users(id,token_hash,name,role) VALUES('admin','HASH','Quản lý','manager')"`

Gọi API với header `Authorization: Bearer MA_BI_MAT`. Tạo nhân viên: `POST /v1/users {"name":"An","role":"staff"}`.
