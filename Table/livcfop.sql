alter table livcfop add (CIAP VARCHAR2(1) )

UPDATE LIVCFOP SET CIAP = 'X' WHERE CODIGO IN (
'5102', '5202', '5405', '5411', '5910', '6102', '6202', '6405', '6411', '6910')

