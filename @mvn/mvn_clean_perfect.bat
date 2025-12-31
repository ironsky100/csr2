cd..
call mvn clean
call mvn dependency:purge-local-repository
call mvn install -U
pause
