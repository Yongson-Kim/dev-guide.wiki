# 레이아웃 규칙

효율적인 레이아웃에서는 서식을 사용하여 코드 구조를 강조하고 코드를 보다 쉽게 읽을 수 있도록 작성합니다.

* 기본 코드 편집기 설정\(스마트 들여쓰기, 4자 들여쓰기, 탭을 공백으로 저장\)을 사용합니다.
* 문을 한 줄에 하나씩만 작성합니다.
* 선언을 한 줄에 하나씩만 작성합니다.
* 연속 줄이 자동으로 들여쓰기되지 않으면 탭 정지 하나\(공백 4개\)만큼 들여씁니다.
* 메서드 정의와 속성 정의 간에는 빈 줄을 하나 추가합니다.
  * if, loop, switch 등을 사용한 후 빈 줄을 넣어 가독성을 높입니다.
* 논리적으로 로직이 구분되는 곳에 빈 줄을 한 줄 삽입합니다.
* 다음 코드에 나와 있는 것처럼 괄호를 사용하여 식의 절을 명확하게 구분합니다.

```csharp
if ((val1 > val2) && (val1 > val3))
{
    // Take appropriate action.
}
```

## Region 사용

연관있는 메서드 들을 Region으로 적절한 설명과 함께 그룹화하면, 코드를 분석하기 용이합니다. 가급적 모든 메서드는 특정 Region에 속하도록 작성합니다.

```csharp
#region 채권잔액 (-)표시

    // 관련 메서드 작성

#endregion

#region 전표 생성 및 이동

    // 관련 메서드 작성

#endregion
```

## Namespace 작성 및 정리\(using, Import\)

소스를 작성하기 위해 Namespace를 등록하는 경우, 다음 순서에 따라 작성합니다. 다만, IDE에서 namespace를 자동으로 조정하는 경우는 제외합니다.

* .NET Framework Base Class Library에서 제공하는 namespace
* 3rd party 컴포넌트 namespace \(e.g. DevExpress\)
* sisFramework namespace
* SiS.Service namespace
* ERP 공통 Library namespace

```csharp
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Windows.Forms;
using System.Drawing;

using DevExpress.XtraReports.UI;
using Excel = Microsoft.Office.Interop.Excel;

using SiS.Framework;
using SiS.Framework.Win;
using SiS.Framework.Data;
using SiS.Framework.AdvClient;
using SiS.Framework.Extension.Xtra;
using SiS.Framework.Extension.Xtra.XtraControls;

using SiS.Service.API.Excel;

using SiS.Dev.Base;
using SiS.Dev.UXCL;
using SiS.Dev.UXCommon;
using SiS.Dev.UXCL.Attach;
using SiS.Dev.UXCL.ItemExtend.Extends;
using SiS.ERP.UXERCL.SAArea;
```

## 짧은 메서드

가능한 메서드는 짧고 집중된 형태로 작성 및 유지해야 합니다. 때로는 길이가 긴 메소드를 만들 수밖에 없는 경우도 있기 때문에 길이에 대한 엄격한 제한은 두지 않습니다. 코드가 길 경우, 구조가 손상되지 않는 선에서 이를 분할할 수 있는지 고려해야 합니다.

또한, 동일 메서드 내에서 반복적으로 사용하는 코드는 별도의 메서드로 작성하는 것이 바람직하며, 하나의 메서드는 하나의 작업만 수행하도록 작성합니다.

