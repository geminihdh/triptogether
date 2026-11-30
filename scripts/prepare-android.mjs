// 자동 빌드 때 실행돼요. 새로 만들어진 안드로이드 프로젝트에 이 앱에 필요한 설정 2가지를 넣어요.
//  1) 매번 같은 서명으로 앱을 만드는 설정 (설치된 앱 위에 덮어 설치하려면 서명이 같아야 해요)
//  2) 버전 번호 (BUILD_NUMBER, 빌드할 때마다 커져요)
import fs from 'node:fs';
import path from 'node:path';

const root = process.cwd();
const app = path.join(root, 'android', 'app');
const build = String(process.env.BUILD_NUMBER || '1');
if (!/^\d+$/.test(build)) throw new Error('BUILD_NUMBER는 숫자여야 해요: ' + build);

const gradlePath = path.join(app, 'build.gradle');
let gradle = fs.readFileSync(gradlePath, 'utf8');
if (!gradle.includes('signingConfigs')) {
  const anchor = '    compileSdk = rootProject.ext.compileSdkVersion\n';
  if (!gradle.includes(anchor)) throw new Error('app/build.gradle 모양이 예상과 달라요. 이 파일 내용을 알려 주세요.');
  gradle = gradle.replace(anchor, anchor + `    // 업데이트할 때마다 같은 서명으로 만들어서, 이미 설치한 앱 위에 그대로 덮어 설치할 수 있게 해요 (가족용 설치 파일이라 이렇게 해요)
    signingConfigs {
        debug {
            storeFile file('trip.keystore')
            storePassword 'android'
            keyAlias 'androiddebugkey'
            keyPassword 'android'
        }
    }
`);
}
if (!/versionCode \d+/.test(gradle) || !/versionName "[^"]*"/.test(gradle)) throw new Error('버전 정보를 찾지 못했어요. app/build.gradle 내용을 알려 주세요.');
gradle = gradle.replace(/versionCode \d+/, 'versionCode ' + build).replace(/versionName "[^"]*"/, 'versionName "1.' + build + '"');
fs.writeFileSync(gradlePath, gradle);

fs.copyFileSync(path.join(root, 'signing', 'trip.keystore'), path.join(app, 'trip.keystore'));
console.log('안드로이드 설정 완료 (빌드 번호 ' + build + ')');
