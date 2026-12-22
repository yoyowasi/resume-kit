# 지원자(narae-cha)가 분산락을 만들고, 팀원(doyun-on)이 나중에 폴더만 옮긴 저장소
set -e
export GIT_CONFIG_GLOBAL=/dev/null GIT_CONFIG_NOSYSTEM=1
git init -q coupon-service
cd coupon-service
git symbolic-ref HEAD refs/heads/main
git config core.autocrlf false
commit() { # 이름 이메일 날짜 메시지
  git add -A
  GIT_AUTHOR_NAME="$1" GIT_AUTHOR_EMAIL="$2" GIT_AUTHOR_DATE="$3" \
  GIT_COMMITTER_NAME="$1" GIT_COMMITTER_EMAIL="$2" GIT_COMMITTER_DATE="$3" \
  git commit -q -m "$4"
}
printf '# coupon-service\n\n쿠폰 발급 API\n' > README.md
commit doyun-on doyun@example.com '2025-03-02T10:00:00+09:00' 'chore: 프로젝트 시작'

mkdir -p src/lock src/coupon
cat > src/lock/DistributedLock.java <<'JAVA'
import java.time.Duration;
import java.util.List;
import java.util.UUID;
import org.springframework.data.redis.core.StringRedisTemplate;
import org.springframework.data.redis.core.script.DefaultRedisScript;

public class DistributedLock {
    private static final DefaultRedisScript<Long> RELEASE = new DefaultRedisScript<>(
        "if redis.call('get', KEYS[1]) == ARGV[1] then return redis.call('del', KEYS[1]) else return 0 end",
        Long.class);
    private final StringRedisTemplate redis;

    public DistributedLock(StringRedisTemplate redis) { this.redis = redis; }

    public String tryLock(String key, Duration ttl) {
        String token = UUID.randomUUID().toString();
        Boolean ok = redis.opsForValue().setIfAbsent(key, token, ttl);
        return Boolean.TRUE.equals(ok) ? token : null;
    }

    public void unlock(String key, String token) {
        redis.execute(RELEASE, List.of(key), token);
    }
}
JAVA
commit narae-cha narae@example.com '2025-04-07T14:00:00+09:00' 'feat: Redis 분산락 추가'

cat > src/coupon/CouponIssueService.java <<'JAVA'
import java.time.Duration;

public class CouponIssueService {
    private final DistributedLock lock;
    private final CouponIssueRepository repository;

    public CouponIssueService(DistributedLock lock, CouponIssueRepository repository) {
        this.lock = lock;
        this.repository = repository;
    }

    public boolean issue(long couponId, long userId) {
        String key = "coupon:" + couponId + ":" + userId;
        String token = lock.tryLock(key, Duration.ofSeconds(3));
        if (token == null) return false;
        try {
            if (repository.exists(couponId, userId)) return false;
            repository.save(couponId, userId);
            return true;
        } finally {
            lock.unlock(key, token);
        }
    }
}
JAVA
cat > src/coupon/CouponIssueRepository.java <<'JAVA'
public interface CouponIssueRepository {
    boolean exists(long couponId, long userId);
    void save(long couponId, long userId);
}
JAVA
commit narae-cha narae@example.com '2025-04-09T17:00:00+09:00' 'feat: 쿠폰 발급에 분산락 적용해 중복 발급 방지'

printf 'CREATE TABLE coupon_issue (coupon_id BIGINT, user_id BIGINT);\n' > schema.sql
commit doyun-on doyun@example.com '2025-05-12T11:00:00+09:00' 'chore: 스키마 추가'

mkdir -p src/common
git mv src/lock src/common/lock
commit doyun-on doyun@example.com '2025-09-01T09:30:00+09:00' 'refactor: 패키지 폴더 정리'
