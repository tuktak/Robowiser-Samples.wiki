## 시작하기 앞서
아래 코드들을 사용하기전에 cs 파일의 최 상단에 아래 namespace들이 포함되어있는 지 확인하세요.
```cs
using Robowiser;
using Robowiser.Extensions;
```

## 샘플
### UniERP 열기
```cs
//열려있는 UniERP를 닫고, 새로운 UniERP를 열어 아래의 정보로 로그인 합니다.
//로그인 버튼을 누른 후 메인창이 뜰때까지 최대 5분여간 대기합니다.
UniERP.Login(userid, password, starting_program, server_ip, company_name, db_name);
```

### UniERP 닫기
```cs
//열려있는 UniERP 앱을 닫습니다.
UniERP.Close();
```