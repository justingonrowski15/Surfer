### 42NET Portable Development Environment Setup Guide

This guide describes the setup of a portable (non-installed) 42NET development test environment.

Since the full 42NET system is not installed, our specific goal is to establish the environment necessary for building source code. This guide assists with that process.

**Please perform the following steps:**

1. Create the directory `C:\Program Files (x86)\42NET\` if it does not exist.
2. Copy the contents of `42NET.zip` into this directory.
3. Create a directory named `_Sec` on the `C:\` drive.
4. Create the directory `C:\ProgramData\42NET\`.
5. Copy the contents of `42NET_AppD.zip` into this directory.
6. Create a `42NET` directory on the `C:\` drive (or another drive of your choice).
7. Copy the contents of `NET42.zip` into the `NET42` folder.
8. Open the `C:\ProgramData\42NET\localsettings\42Player.ini` file. Update the value of `CommonPath=C:\NET42\42NET\` to point to the location where you copied the `NET42` directory. (Note: The `42NET` folder is a common folder).
9. Open the `C:\ProgramData\42NET\localsettings\42Player.ini` file. Update the following paths according to the location of your `NET42` directory:
		9.a
		[Songs]
		Path=C:\NET42\99327001\data-songs\
		TrashPath=C:\NET42\99327001\data-songs-trash\


		9.b
		[Signals]
		Path=C:\NET42\99327001\data-jingles\
		TrashPath=C:\NET42\99327001\data-jingles-trash\

		9.c
		[Commertials]
		Path=C:\NET42\99327001\data-commercials\
		
		9.d
		[Voices]
		Path=C:\NET42\99327001\data-voices\
		TrashPath=C:\NET42\99327001\data-voices-trash\

		9.f
		[Mp3]
		Path=C:\NET42\99327001\data-mp3\
		
		9.g
		[Teasers]
		Path=C:\NET42\99327001\data-teasers\


10. The projects will look for the latest `Bass.dll` files in the `C:\Program Files (x86)\42NET\42SYSTEM26\` directory, if needed.
11. Create an MSSQL database named `NET42SQL99327001` with the SA password: `NET42SQL99327001!`
12. In the `C:\NET42\99327001\42NET\data\42SettingsDatabase.ini` configuration file, please update the `Server=` value to match your server configuration.
13. Unzip and restore the contents of `Database.zip`.
14. Remove `d42user` from the databases.
15. Create a new `d42user` user with the password `123456`.
16. The `d42user` must be set as `db_owner` for every 42NET database.
17. **IMPORTANT!** `SchemaOwned` must also be set to `db_owner`.
18. If you have done everything correctly, you are all set! :D

---

Ez egy 42NET -nem telepített-, fejlesztői teszt környezet felállításának leírása.

A 42NET teljes rendszere nem került telepítésre, ezért most kifejezetten a forráskódok Buildelésének megteremtése a célunk. Ez  Leírás ebben segít. 

A következő lépéseket kell megtenned. 

1. A c:\Program Files (x86)\42NET\,  ha nem létezik, hozd létre. 
2. Másold bele a 42NET.zip tartalmát. 
3. Hozd létre a C:\ meghajtón a "_Sec" könnyvtárat
4. Hozd létre a c:\ProgramData\42NET\ könyvtárat. 
5. Másold bele, a 42NET_AppD.zip fájl tartalmát. 
6. Hozz létre a C:\ vagy másik meghajtón egy 42NET könytárat. 
7. A NET42 mappába másikd bele a NET42.zip tartalmát. 
8. Nyisd meg a c:\ProgramData\42NET\localsettings\42Player.ini fájld. Ebben a 'CommonPath=C:\NET42\42NET\' értékét írd át úgy, hogy arra a helyre mutasson, ahova a 'NET42' könyvtárat másoltad. A 42NET mappa közös mappa. 
9. Nyisd meg a c:\ProgramData\42NET\localsettings\42Player.ini fájld. Ebben a következő elérési utakat módosítsd aszerint, ahogyan a 'NET42' könyvtárat elhelyezted. 

		9a 
		[Songs]
		Path=C:\NET42\99327001\data-songs\
		TrashPath=C:\NET42\99327001\data-songs-trash\
		9.b
		[Signals]
		Path=C:\NET42\99327001\data-jingles\
		TrashPath=C:\NET42\99327001\data-jingles-trash\
		9.c
		[Commertials]
		Path=C:\NET42\99327001\data-commercials\
		9.d
		[Voices]
		Path=C:\NET42\99327001\data-voices\
		TrashPath=C:\NET42\99327001\data-voices-trash\
		9.f
		[Mp3]
		Path=C:\NET42\99327001\data-mp3\
		9.g
		[Teasers]
		Path=C:\NET42\99327001\data-teasers\
		
10. A projektek a legfrissebb Bass.dll fájlokat a c:\Program Files (x86)\42NET\42SYSTEM26\ könyvtárban találják, ha kellenek. 
11. Hozz létre egy MSSQL adatbázist 'NET42SQL99327001' néven, melynek SA jelszava legyen: 'NET42SQL99327001!'
12. A c:\NET42\99327001\42NET\data\42SettingsDatabase.ini konfigurációs fájlban kérlek, írd át a szerverednek megfelelően a 'Server=' értékét. 
13. Csomagold ki és állítsd helyre a 'Database.zip' tartalmát.
14. Távolítsd el a 'd42user'-t az adatbázisokból. 
15. Hozd létre az új 'd42user' felhasználót, amelynek jelszava legye '123456'
16. A 'd42user' minden 42NEt adatbázisban db_owner kell legyen. 
17. FONTOS! SchemaOwned is db_owner kelll legyen. 
18. Ha mindent jól csináltál akkor kész is vagy! :D